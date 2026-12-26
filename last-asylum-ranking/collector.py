"""사이트 구조/이용 조건 확인 후 실행. 수집 실패를 데이터 부재로 취급하지 않음."""
import json, re, time, random, threading, queue, os, tempfile, copy
from pathlib import Path
from datetime import datetime
from urllib.parse import urlsplit
from excel_generator import create_workbook, parse_threshold

SQUADS_JS = r"""
const section = document.querySelector('#profileSquads');
if (!section) return null;
const text = (root, sel) => { const e = root.querySelector(sel); return e ? e.textContent.trim() : null; };
const note = section.querySelector('.squads-note');
return { refreshed: note ? note.textContent.trim() : null,
 refreshed_title: note ? note.getAttribute('title') : null,
 cards: Array.from(section.querySelectorAll('article.squad-card')).map(card => {
 const seen = card.querySelector('.squad-seen');
 return {number: text(card, '.squad-top .squad-no'), title: text(card, '.squad-top .squad-title'),
 power: text(card, '.squad-top .squad-power b'), total: text(card, '.squad-army .squad-troops .v'),
 tiers: Array.from(card.querySelectorAll('.squad-army .troop-list .troop-chip')).map(chip => ({tier: text(chip, '.troop-tier'), count: text(chip, 'b')})),
 seen: seen ? seen.textContent.trim() : null, seen_title: seen ? seen.getAttribute('title') : null}; })};
"""
# Read the row itself: the player link is also the ranking row.
RANK_JS = r"""
const out = [];
for (const row of document.querySelectorAll('a.member-row[href]')) {
 if (!row.getClientRects().length) continue;
 let u;
 try { u = new URL(row.href, location.href); } catch (e) { continue; }
 if (u.protocol !== 'https:' || u.hostname !== 'www.lastasylumtracker.com' ||
     u.port || !/^\/player\/\d+\/?$/.test(u.pathname) || u.search || u.hash) continue;
 const rankEl = row.querySelector('.rank-pill');
 const nameEl = row.querySelector('.member-copy b');
 const powerEl = row.querySelector('.power');
 if (!rankEl || !nameEl || !powerEl) continue;
 const rankText = (rankEl.innerText || rankEl.textContent || '').trim();
 const name = (nameEl.innerText || nameEl.textContent || '').trim();
 const power = (powerEl.innerText || powerEl.textContent || '').trim();
 if (!/^#\d+$/.test(rankText) || !name || !/^[\d,.]+\s*[KMBkmb]?$/.test(power)) continue;
 out.push({rank:Number(rankText.slice(1)), name:name, power:power, url:u.href, id:u.pathname.split('/')[2]});
}
return out;
"""
FIND_TAB_JS = r"""
const re=/^(hero\s*power|영웅\s*전투력)$/i;
return Array.from(document.querySelectorAll('button,[role=tab],a')).filter(e=>e.getClientRects().length && re.test((e.innerText||'').trim()));
"""
PROFILE_DETAILS_JS = r"""
// Use only the profile's own affiliation card and top-hero component.
const text = e => e ? (e.textContent || '').trim() : '';
const cards = document.querySelectorAll('#profileAlliance');
const heroes = document.querySelectorAll('.top-hero');
let alliance = null, hero = null;
if (cards.length === 1) {
 const card = cards[0];
 const nameEl = card.querySelector('.gov-alliance-name');
 const tagEl = nameEl ? nameEl.querySelector('.gov-alliance-tag') : null;
 const tag = text(tagEl);
 let name = text(nameEl);
 if (tag && name.startsWith(tag)) name = name.slice(tag.length).trim();
 alliance = {tag:tag, name:name, meta:text(card.querySelector('.gov-alliance-meta'))};
}
if (heroes.length === 1) {
 const el = heroes[0];
 const copy = el.querySelector('.top-hero-copy');
 hero = {name: text(copy && copy.querySelector('b')),
         details: text(copy && copy.querySelector('span')),
         title: el.getAttribute('title') || ''};
}
return {allianceCount:cards.length, heroCount:heroes.length, alliance:alliance, hero:hero};
"""

def apply_profile_details(p, data):
 # Missing or ambiguous data must never be interpreted as absence of an alliance/hero.
 data = data if isinstance(data, dict) else {}
 alliance = data.get('alliance') if data.get('allianceCount') == 1 else None
 if isinstance(alliance, dict):
  tag = (alliance.get('tag') or '').strip(); name = (alliance.get('name') or '').strip()
  if tag and name:
   p['연맹'] = f'{tag} {name}'; p['연맹_태그'] = tag; p['연맹_이름'] = name
   p['연맹_멤버_표시'] = (alliance.get('meta') or '').strip()
  else: p['주의'].append('프로필 연맹 태그 또는 이름 미확인')
 else: p['주의'].append('프로필 연맹 요소 없음 또는 중복: 소속 여부 확인 불가')
 hero = data.get('hero') if data.get('heroCount') == 1 else None
 if isinstance(hero, dict) and (hero.get('name') or '').strip():
  p['TOP_HERO'] = hero['name'].strip()
  details = (hero.get('details') or '').strip()
  p['TOP_HERO_상세_원문'] = details
  p['TOP_HERO_제목_원문'] = (hero.get('title') or '').strip()
  if not details: p['주의'].append('TOP HERO 상세 정보 미확인')
 else: p['주의'].append('TOP HERO 요소 없음, 중복 또는 이름 미확인')

class Cancelled(Exception): pass
class Restricted(Exception): pass
class ExtractionError(Exception): pass

def stamp(): return datetime.now().isoformat(timespec='seconds')
def atomic_json(data,path):
 path.parent.mkdir(parents=True,exist_ok=True)
 with tempfile.NamedTemporaryFile(mode='w',encoding='utf-8',dir=path.parent,delete=False,suffix='.tmp') as f:
  temp=Path(f.name)
  try:
   json.dump(data,f,ensure_ascii=False,indent=2);f.flush();os.fsync(f.fileno())
  except BaseException:
   temp.unlink(missing_ok=True);raise
 try: os.replace(temp,path)
 finally: temp.unlink(missing_ok=True)
def atomic_excel(data,path,hero_min=None,squad_min=None):
 wb,_=create_workbook(data,None,hero_min,squad_min); path.parent.mkdir(parents=True,exist_ok=True)
 with tempfile.NamedTemporaryFile(dir=path.parent,delete=False,suffix='.xlsx') as f: tmp=Path(f.name)
 try: wb.save(tmp); os.replace(tmp,path)
 finally: tmp.unlink(missing_ok=True)

def profile_url(uid,url):
 u=urlsplit(url);return bool(re.fullmatch(r'\d+',str(uid)) and u.scheme=='https' and u.netloc=='www.lastasylumtracker.com' and re.fullmatch(r'/player/'+re.escape(str(uid))+r'/?',u.path) and not u.query and not u.fragment)

class Job:
 def __init__(self,server,top,outdir,hero_heat=None,squad_heat=None):
  if type(server)!=int or server<1 or len(str(server))>12: raise ValueError('서버 번호는 1 이상의 정수여야 합니다.')
  if type(top)!=int or top<1 or len(str(top))>9: raise ValueError('수집 인원은 1 이상의 정수여야 합니다.')
  self.hero_min=parse_threshold(hero_heat,'영웅 총전투력 히트맵 기준');self.squad_min=parse_threshold(squad_heat,'소대 전투력 히트맵 기준')
  self.server=server;self.top=top;self.outdir=Path(outdir);self.stop=threading.Event();self.lock=threading.RLock();self.gate=threading.Lock();self.last=0.;self.reason=None;self.diagnostic_started=False
  self.state={'state':'준비','server':server,'target':top,'completed':0,'failed':0,'current':[],'logs':[],'json_ready':False,'excel_ready':False,'folder':str(self.outdir)}
  self.data={'형식버전':1,'시작_로컬시각':stamp(),'설정':{'서버':server,'수집인원':top,'최대_독립_브라우저':3,'페이지_이동_간격초':'1.2~1.7 (허용 기준 아님)','히트맵_기준':{'영웅_총전투력':hero_heat or None,'소대_전투력':squad_heat or None}},'상태':'진행 중','오류':[],'서버결과':[{'서버':server,'랭킹_확보':False,'플레이어':[]}]}
 def log(self,msg):
  with self.lock:
   self.state['logs']=(self.state['logs']+[stamp()+' '+str(msg)[:400]])[-100:]
 def snapshot(self):
  with self.lock: return json.loads(json.dumps(self.state,ensure_ascii=False))
 def phase(self,s):
  with self.lock:self.state['state']=s
  self.log(s)
 def halt(self,reason):
  with self.lock:
   if not self.reason:self.reason=reason
  self.stop.set()
 def check_stop(self):
  if self.stop.is_set(): raise Cancelled(self.reason or '사용자 중지')
 def save(self):
  with self.lock:
   atomic_json(self.data,self.outdir/'분석_결과.json');self.state['json_ready']=True
 def driver(self):
  from selenium import webdriver
  from selenium.webdriver.chrome.options import Options
  o=Options();o.page_load_strategy='eager';o.add_argument('--lang=en-US');o.set_capability('goog:loggingPrefs',{'performance':'ALL'})
  # No --no-sandbox and no CAPTCHA bypass. Chrome is visible for inspection.
  d=webdriver.Chrome(options=o);d.set_page_load_timeout(35);d.set_script_timeout(20);return d
 def diagnostic_restriction(self,d,kind,details,context=None):
  # Capture just once across workers; never alter restriction detection or retry.
  with self.lock:
   if self.diagnostic_started:return
   self.diagnostic_started=True
  folder=self.outdir/'진단'
  try:
   folder.mkdir(parents=True,exist_ok=True)
   try:
    u=urlsplit(d.current_url)
    page=f'{u.scheme}://{u.netloc}{u.path}'  # query/fragment omitted
   except Exception:page='확인 불가'
   try:title=d.title
   except Exception:title='확인 불가'
   report='\n'.join(['접근 제한 진단', '시각: '+stamp(), '감지 유형: '+kind,
      '감지 내용: '+details, '페이지 제목: '+str(title)[:500], '페이지 주소(쿼리 제외): '+page,
      '이 기록만으로 실제 제한 또는 오탐 여부를 확정할 수 없습니다.',
      '민감한 내용 확인 후에만 공유하십시오.'])+'\n'
   if context:
    # Context is taken from the same visible-text snapshot used to detect the marker.
    report += '\n감지 주변 내용 (민감정보 포함 가능)\n' + context + '\n'
   (folder/'감지_정보.txt').write_text(report,encoding='utf-8')
   screenshot=folder/'감지_화면.png'
   try:
    if not d.save_screenshot(str(screenshot)):raise RuntimeError('스크린샷 반환 실패')
    self.log('진단 화면 및 감지 정보 저장: '+str(folder))
   except Exception as e:self.log('진단 화면 저장 실패: '+type(e).__name__+'; 감지 정보는 저장됨: '+str(folder))
  except Exception as e:self.log('진단 저장 실패: '+type(e).__name__+': '+str(e)[:160])
  self.log('확인을 위해 해당 Chrome을 20초 후 종료합니다. 제한 감지는 유지됩니다.')
  time.sleep(20)
 def restriction(self,d):
  from selenium.webdriver.common.by import By
  try:
   for row in d.get_log('performance'):
    try:
     m=json.loads(row['message'])['message']
     if m.get('method')!='Network.responseReceived':continue
     response=m['params']['response'];raw=response.get('url','');u=urlsplit(raw);host=u.hostname;code=int(response.get('status',0))
     if host and (host=='lastasylumtracker.com' or host.endswith('.lastasylumtracker.com')) and (code in (401,403,429) or 500<=code<=599):
      self.halt('접근 제한 또는 서버 오류 HTTP '+str(code))
      self.log('제한 감지: HTTP '+str(code)+' (사이트 응답; 쿼리 제외 주소는 진단 정보 참조)')
      self.diagnostic_restriction(d,'HTTP 응답',f'HTTP {code}; URL: {u.scheme}://{u.netloc}{u.path}; 요청 종류: {m.get("params",{}).get("type","확인 불가")}')
      raise Restricted(self.reason)
    except (ValueError,TypeError,KeyError,json.JSONDecodeError):continue
  except Restricted:raise
  except Exception as e:
   self.halt('Chrome 네트워크 로그 확인 실패')
   self.log('제한 확인 실패: 네트워크 로그 '+type(e).__name__)
   self.diagnostic_restriction(d,'네트워크 로그 확인 실패',type(e).__name__)
   raise Restricted(self.reason) from e
  title_raw=d.title;body_raw=d.find_element(By.TAG_NAME,'body').text[:5000];title=title_raw.lower();body=body_raw.lower();path=urlsplit(d.current_url).path
  markers=('too many requests','rate limit exceeded','access denied','checking your browser','verify you are human','just a moment...','captcha','sign in to continue','login required')
  # CAPTCHA must be a standalone token, not a substring of player names.
  # Known prefixed labels retain detection. Other markers are unchanged.
  match=None
  for marker in markers:
   for where,text in (('제목',title),('본문',body)):
    if marker=='captcha':
     found=re.search(r'(?<![a-z0-9_])(?:captcha|recaptcha|hcaptcha)(?![a-z0-9_])',text)
     if found:
      match=(found.group(0),where,found.start());break
    else:
     pos=text.find(marker)
     if pos>=0:
      match=(marker,where,pos);break
   if match:break
  path_match=re.search(r'/(login|signin|sign-in|challenge)(/|$)',path,re.I)
  if match or path_match:
   self.halt('접근 제한, CAPTCHA 또는 인증 화면')
   context=None
   if match:
    kind='문구';details=match[1]+'에서 감지: '+match[0]
    raw=title_raw if match[1]=='제목' else body_raw
    # Detect using the existing lowercased text; preserve original case in the excerpt.
    # Lowercase expansion can alter offsets, so map lowercased positions back to raw indices.
    lowered=raw.lower();pos=match[2];end=pos+len(match[0])
    if pos>=0:
     offsets=[]
     for i,ch in enumerate(raw):offsets.extend([i]*len(ch.lower()))
     first=offsets[pos];last=offsets[end-1]+1
     start=max(0,first-200);stop=min(len(raw),last+200)
     excerpt=raw[start:stop]
     excerpt=re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', excerpt)
     context=(f'대상: {match[1]}; 원문 위치: {first+1}번째 문자; '
              f'표시 범위: {start+1}~{stop}번째 문자; 앞뒤 최대 200자\n'
              f'--- 발췌 시작 ---\n{excerpt}\n--- 발췌 끝 ---')
   else:kind='URL 경로';details='감지된 경로 구성요소: '+path_match.group(1)
   self.log('제한 감지: '+details)
   self.diagnostic_restriction(d,kind,details,context)
   raise Restricted(self.reason)
 def navigate(self,d,url):
  with self.gate:
   self.check_stop();wait=max(0,self.last+random.uniform(1.2,1.7)-time.monotonic()) if self.last else 0
   if self.stop.wait(wait):raise Cancelled(self.reason or '중지')
   self.last=time.monotonic()
  d.get(url);self.restriction(d);self.check_stop()
 def rank(self):
  from selenium.webdriver.common.by import By
  d=self.driver()
  try:
   self.navigate(d,f'https://www.lastasylumtracker.com/servers/{self.server}')
   u=urlsplit(d.current_url)
   if u.scheme!='https' or u.netloc!='www.lastasylumtracker.com' or not re.fullmatch(r'/servers/'+str(self.server)+r'/?',u.path):raise ExtractionError('서버 URL이 예상과 다릅니다.')
   end=time.monotonic()+30;tab=None
   while time.monotonic()<end:
    self.check_stop();self.restriction(d);hits=d.execute_script(FIND_TAB_JS)
    if len(hits)==1:tab=hits[0];break
    if len(hits)>1:raise ExtractionError('Hero Power 탭이 여러 개여서 선택을 중단합니다.')
    self.stop.wait(.5)
   if not tab:raise ExtractionError('Hero Power 탭을 확인하지 못했습니다. 사이트 DOM 확인이 필요합니다.')
   tab.click();self.stop.wait(1);self.restriction(d)
   # The original code identifies the tab by label; this does not prove its semantic meaning.
   self.log('Hero Power 탭 선택: 총 영웅 전투력 기준 여부는 실제 사이트에서 검증 필요')
   rows=[];same=0;last=0
   for _ in range(max(32,min(self.top,200000))):
    self.check_stop();self.restriction(d);rows=d.execute_script(RANK_JS)
    if len(rows)>=self.top:break
    if len(rows)==last:same+=1
    else:same=0;last=len(rows)
    if same>=3:break
    buttons=d.execute_script("return Array.from(document.querySelectorAll('button')).filter(e=>e.getClientRects().length && /^(show more|load more|more)$/i.test((e.innerText||'').trim()));")
    if len(buttons)==1:buttons[0].click()
    elif len(buttons)>1:raise ExtractionError('추가 로딩 버튼이 여러 개입니다.')
    else:d.execute_script('window.scrollBy(0, 4500)')
    self.stop.wait(1)
   seenrank=set();seenid=set();players=[]
   for r in sorted(rows,key=lambda x:x.get('rank',0)):
    rank=r.get('rank');uid=str(r.get('id',''));url=r.get('url','');name=r.get('name','');power=r.get('power','')
    if not isinstance(rank,int) or not 1<=rank<=self.top:continue
    if rank in seenrank or uid in seenid:raise ExtractionError('랭킹 순위 또는 UID 중복')
    if not name or not re.fullmatch(r'[\d,.]+\s*[KMBkmb]?',power) or not profile_url(uid,url):raise ExtractionError('랭킹 항목 검증 실패')
    seenrank.add(rank);seenid.add(uid)
    players.append({'순위':rank,'이름':name,'영웅전투력_표시':power,'ID':uid,'URL':url,'상태':'대기','소대':[],'연맹':'확인 불가','TOP_HERO':'확인 불가','주의':[]})
   if not players:raise ExtractionError('검증 가능한 랭킹 행을 찾지 못했습니다. 기존 랭킹 JSON을 사용할 수 있습니다.')
   if sorted(seenrank)!=list(range(1,len(players)+1)):raise ExtractionError('랭킹 중간에 누락이 있습니다.')
   if len(players)<self.top:self.log(f'랭킹 {len(players)}명만 확보됨: 실제 인원 부족인지 추가 로딩 실패인지 확인 필요')
   return players
  finally:
   try:d.quit()
   except Exception:pass
 def profile(self,d,p):
  self.navigate(d,p['URL'])
  if not profile_url(p['ID'],d.current_url):raise ExtractionError('프로필 URL 불일치')
  self.stop.wait(1);self.restriction(d)
  end=time.monotonic()+25;data=None
  while time.monotonic()<end:
   self.check_stop();self.restriction(d);data=d.execute_script(SQUADS_JS)
   if data and data.get('cards'):break
   self.stop.wait(.5)
  if not data or not data.get('cards'):raise ExtractionError('소대 카드 미확인: 데이터 부재와 로딩 실패 구분 불가')
  self.check_stop();self.restriction(d)
  apply_profile_details(p, d.execute_script(PROFILE_DETAILS_JS))
  cards=data['cards'];nums=[]
  for c in cards:
   warnings=[];n=c.get('number');nums.append(n)
   if not re.fullmatch(r'[1-4]',n or ''):warnings.append('소대 번호 확인 필요')
   if not c.get('power'):warnings.append('소대 전투력 확인 필요')
   if not c.get('tiers') or any(not x.get('tier') or not x.get('count') for x in c['tiers']):warnings.append('병력 티어 또는 수량 확인 필요')
   c['warnings']=warnings
  if len(nums)!=len(set(nums)) or len(nums)>4:p['주의'].append('소대 번호 중복 또는 예상 밖 카드 수')
  if len(nums)<4:p['주의'].append('표시되지 않은 소대 존재 여부 확인 불가')
  p.update({'소대':cards,'소대_카드_수':len(cards),'소대_갱신_표시':data.get('refreshed'),'소대_갱신_원문':data.get('refreshed_title'),'수집_로컬시각':stamp(),'상태':'확인 필요' if p['주의'] or any(c['warnings'] for c in cards) else '추출 완료'})
 def import_players(self,data):
  candidates=[s for s in data.get('서버결과',[]) if s.get('서버')==self.server and s.get('랭킹_확보')]
  if len(candidates)!=1:raise ValueError('선택 서버의 랭킹이 하나 필요합니다.')
  rows=[];ids=set();ranks=set()
  for p in candidates[0].get('플레이어',[]):
   rank=int(p['순위']);uid=str(p['ID']);url=p['URL']
   if not 1<=rank<=self.top:continue
   if rank in ranks or uid in ids or not profile_url(uid,url):raise ValueError('순위·UID 중복 또는 프로필 URL 오류')
   ranks.add(rank);ids.add(uid)
   rows.append({'순위':rank,'이름':p['이름'],'영웅전투력_표시':p['영웅전투력_표시'],'ID':uid,'URL':url,'상태':'대기','소대':[],'연맹':'확인 불가','TOP_HERO':'확인 불가','주의':[]})
  if sorted(ranks)!=list(range(1,len(ranks)+1)) or not rows:raise ValueError('랭킹이 없거나 순위가 연속되지 않습니다.')
  if len(rows)<self.top:self.log('입력 랭킹이 요청 인원보다 적습니다. 전체 인원 확인 필요')
  self.log('기존 JSON 랭킹 사용: 수집 시점과 랭킹 기준은 원본 확인 필요')
  return sorted(rows,key=lambda x:x['순위'])
 def run(self,input_data=None):
  q=queue.Queue();threads=[]
  try:
   self.save();self.phase('랭킹 수집 중' if input_data is None else '기존 랭킹 검증 중')
   players=self.rank() if input_data is None else self.import_players(input_data)
   with self.lock:
    self.data['서버결과'][0].update({'랭킹_확보':True,'플레이어':players});self.state['target']=len(players)
   self.save();self.phase('개인 프로필 수집 중')
   for p in players:q.put(p)
   def worker():
    d=None
    try:
     if self.stop.is_set():return
     try:d=self.driver()
     except Exception as e:self.halt('Chrome 실행 실패: '+type(e).__name__);self.log(self.reason);return
     while not self.stop.is_set():
      try:original=q.get_nowait();p=copy.deepcopy(original)
      except queue.Empty:break
      try:
       with self.lock:self.state['current'].append(p['이름'])
       self.profile(d,p)
      except Cancelled as e:p.update({'상태':'중단','주의':p['주의']+[str(e)],'수집_로컬시각':stamp()})
      except Restricted as e:p.update({'상태':'중단','주의':p['주의']+[str(e)],'수집_로컬시각':stamp()})
      except Exception as e:p.update({'상태':'실패','주의':p['주의']+[type(e).__name__+': '+str(e).splitlines()[0][:200]],'수집_로컬시각':stamp()})
      finally:
       with self.lock:
        original.update(p)
        if p['이름'] in self.state['current']:self.state['current'].remove(p['이름'])
        self.state['completed']+=1
        if p['상태']=='실패':self.state['failed']+=1
        try:self.save()
        except Exception as e:self.halt('중간 JSON 저장 실패');self.log(str(e))
       self.log(f"#{p['순위']} {p['이름']}: {p['상태']}");q.task_done()
    finally:
     if d:
      try:d.quit()
      except Exception:pass
   for _ in range(min(3,len(players))):
    if self.stop.is_set():break
    t=threading.Thread(target=worker,daemon=False);threads.append(t);t.start()
   for t in threads:t.join()
   with self.lock:
    for p in players:
     if p['상태']=='대기':p['상태']='중단';p['주의'].append(self.reason or '작업 미실행')
    states=[p['상태'] for p in players]
    final=('사용자 중지' if self.reason=='사용자 중지' else '오류' if self.reason else '일부 실패' if '실패' in states else '완료, 확인 필요' if '확인 필요' in states or len(players)<self.top else '완료')
    self.data['상태']=final;self.data['마지막_종료_로컬시각']=stamp()
   self.save();self.phase('Excel 생성 중')
   try:
    atomic_excel(self.data,self.outdir/'랭킹_분석.xlsx',self.hero_min,self.squad_min)
    with self.lock:self.state['excel_ready']=True
   except Exception as e:
    self.log('Excel 저장 실패: '+type(e).__name__+': '+str(e)[:200]);final='오류'
   self.phase(final)
  except Exception as e:
   msg=type(e).__name__+': '+str(e)[:250];self.log(msg)
   self.data['오류'].append(msg);self.data['상태']='사용자 중지' if self.reason=='사용자 중지' else '오류';self.data['마지막_종료_로컬시각']=stamp()
   try:self.save()
   except Exception as ee:self.log('JSON 저장 실패: '+str(ee)[:200])
   self.phase(self.data['상태'])
