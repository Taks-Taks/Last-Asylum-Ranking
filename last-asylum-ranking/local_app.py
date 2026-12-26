"""로컬 UI 전용. 외부 CORS 및 GitHub Pages 연동은 지원하지 않음."""
import io,json,os,re,secrets,subprocess,sys,webbrowser,threading,datetime
from http.server import HTTPServer,ThreadingHTTPServer,BaseHTTPRequestHandler
from urllib.parse import urlsplit,unquote
from pathlib import Path
from excel_generator import create_workbook, parse_threshold
from collector import Job
MAX_BYTES=100*1024*1024
TOKEN=secrets.token_urlsafe(32)
JOB=None
JOB_LOCK=threading.Lock()
DEFAULT_BASE=Path.home()/'LastAsylumResults'
PS_PICK=("Add-Type -AssemblyName System.Windows.Forms\n"
 "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8\n"
 "$f=New-Object System.Windows.Forms.FolderBrowserDialog\n"
 "$f.Description='결과를 저장할 폴더를 선택하세요'\n$f.ShowNewFolderButton=$true\n"
 "if($env:LA_INIT -and (Test-Path -LiteralPath $env:LA_INIT)){$f.SelectedPath=$env:LA_INIT}\n"
 "$o=New-Object System.Windows.Forms.Form\n$o.TopMost=$true\n$o.ShowInTaskbar=$false\n$o.StartPosition='CenterScreen'\n$o.Opacity=0\n$o.Show()\n$o.Activate()\n"
 "if($f.ShowDialog($o) -eq [System.Windows.Forms.DialogResult]::OK){[Console]::Out.Write($f.SelectedPath)}\n$o.Close()\n")
TK_PICK=(
 "import os,sys,tkinter as tk\nfrom tkinter import filedialog\n"
 "r=tk.Tk();r.withdraw()\ntry:r.attributes('-topmost',True)\nexcept Exception:pass\n"
 "p=filedialog.askdirectory(title='결과를 저장할 폴더 선택',parent=r,initialdir=os.environ.get('LA_INIT') or None)\n"
 "sys.stdout.buffer.write((p or '').encode('utf-8'))\n")
def pick_folder(init=''):
 """폴더 선택 창을 이 PC에서 띄운다. 반환 (경로 또는 '' = 취소). 실패 시 RuntimeError(원인).
 Windows: PowerShell(.NET) 우선 → 실패하면 tkinter. 그 밖의 OS: tkinter."""
 import base64
 env=dict(os.environ,LA_INIT=init or '');flags=0x08000000 if sys.platform.startswith('win') else 0;problems=[]
 attempts=[]
 if sys.platform.startswith('win'):
  enc=base64.b64encode(PS_PICK.encode('utf-16-le')).decode()
  attempts.append(('PowerShell',['powershell','-NoProfile','-NonInteractive','-STA','-ExecutionPolicy','Bypass','-EncodedCommand',enc]))
 attempts.append(('tkinter',[sys.executable,'-c',TK_PICK]))
 for name,cmd in attempts:
  try:r=subprocess.run(cmd,capture_output=True,timeout=600,env=env,creationflags=flags)
  except subprocess.TimeoutExpired:raise RuntimeError('폴더 선택 시간이 초과되었습니다.')
  except OSError as e:problems.append(f'{name}: 실행 실패 {type(e).__name__}');continue
  if r.returncode==0:return r.stdout.decode('utf-8-sig','replace').strip()
  problems.append(f'{name}: '+(r.stderr.decode('utf-8','replace').strip().splitlines() or ['오류'])[-1][:120])
 raise RuntimeError('; '.join(problems))
def parse_int(v,label,maxlen):
 # 문자열(숫자만) 또는 정수만 허용. 소수·지수·부호·공백 혼입은 거부.
 if isinstance(v,bool):raise ValueError(label+'을(를) 확인하세요.')
 if isinstance(v,int):v=str(v)
 if not isinstance(v,str):raise ValueError(label+'을(를) 입력하세요.')
 v=v.strip()
 if not re.fullmatch(r'[0-9]+',v):raise ValueError(label+'은(는) 1 이상의 정수여야 합니다.')
 if len(v)>maxlen:raise ValueError(label+'이(가) 너무 큽니다. (최대 %d자리)'%maxlen)
 n=int(v)
 if n<1:raise ValueError(label+'은(는) 1 이상이어야 합니다.')
 return n
def safe_dir(raw):
 # 저장 폴더 검증: 비어 있으면 오류. 제어문자·상대경로 거부, 쓰기 가능 여부 확인.
 raw=(raw or '').strip()
 if not raw:raise ValueError('저장 위치를 선택하거나 입력하세요.')
 if True:
  if len(raw)>400 or re.search(r'[\x00-\x1f]',raw):raise ValueError('저장 폴더 경로가 올바르지 않습니다.')
  base=Path(os.path.expandvars(raw)).expanduser() if raw.startswith('~') else Path(raw)
  if not base.is_absolute():raise ValueError('저장 폴더는 전체 경로(예: C:\\Users\\이름\\Documents)로 입력하세요.')
 try:
  base=base.resolve(strict=False)
  if base.exists() and not base.is_dir():raise ValueError('선택한 경로가 폴더가 아닙니다.')
  base.mkdir(parents=True,exist_ok=True)
  probe=base/('.쓰기확인_'+secrets.token_hex(4));probe.write_text('ok');probe.unlink()
 except ValueError:raise
 except OSError as e:raise ValueError('이 폴더에 저장할 수 없습니다: '+type(e).__name__)
 return base
def open_folder(path):
 if sys.platform.startswith('win'):os.startfile(str(path))  # noqa
 elif sys.platform=='darwin':subprocess.Popen(['open',str(path)])
 else:subprocess.Popen(['xdg-open',str(path)])
class Server(ThreadingHTTPServer):allow_reuse_address=False;daemon_threads=True
class Handler(BaseHTTPRequestHandler):
 def log_message(self,format,*args):pass
 def allowed(self):
  port=self.server.server_address[1]
  if self.headers.get('Host','')!=f'127.0.0.1:{port}':return False
  origin=self.headers.get('Origin')
  if origin and origin!=f'http://127.0.0.1:{port}':return False
  site=self.headers.get('Sec-Fetch-Site')
  return not site or site in ('same-origin','none')
 def authenticated(self):return self.allowed() and secrets.compare_digest(self.headers.get('X-Local-Token',''),TOKEN)
 def reply(self,status,body,ctype='text/plain; charset=utf-8'):
  if isinstance(body,str):body=body.encode('utf-8')
  self.send_response(status);self.send_header('Content-Type',ctype);self.send_header('Content-Length',str(len(body)));self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff');self.send_header('Content-Security-Policy',"default-src 'none'; img-src 'self'; script-src 'self'; style-src 'self'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'");self.end_headers();self.wfile.write(body)
 def jsonreply(self,status,obj):self.reply(status,json.dumps(obj,ensure_ascii=False),'application/json; charset=utf-8')
 def readjson(self):
  n=int(self.headers.get('Content-Length','0'))
  if not 0<n<=MAX_BYTES:raise ValueError('요청은 100MB 이하 JSON이어야 합니다.')
  if self.headers.get_content_type()!='application/json':raise ValueError('JSON 형식이 필요합니다.')
  return json.loads(self.rfile.read(n).decode('utf-8-sig'))
 def do_GET(self):
  if not self.allowed():return self.reply(403,'접근 거부')
  path=urlsplit(self.path).path
  if path=='/':return self.reply(200,(Path(__file__).parent/'web/index.html').read_text(encoding='utf-8').replace('__TOKEN__',TOKEN),'text/html; charset=utf-8')
  if path in ('/app.js','/style.css','/bg.jpg'):
   fp=Path(__file__).parent/'web'/path[1:]
   if not fp.is_file():return self.reply(404,'없음')  # bg.jpg 는 선택 파일(배포본에는 없음)
   content=fp.read_bytes()
   ct={'js':'application/javascript; charset=utf-8','css':'text/css; charset=utf-8','jpg':'image/jpeg'}[path.rsplit('.',1)[1]]
   return self.reply(200,content,ct)
  if not self.authenticated():return self.reply(403,'접근 거부')
  if path=='/api/config':return self.jsonreply(200,{'default_dir':str(DEFAULT_BASE),'platform':sys.platform})
  if path=='/api/status':return self.jsonreply(200,JOB.snapshot() if JOB else {'state':'대기'})
  if path in ('/api/json','/api/excel'):
   if not JOB:return self.reply(404,'결과 없음')
   name='분석_결과.json' if path.endswith('json') else '랭킹_분석.xlsx'
   ready=JOB.snapshot()['json_ready' if path.endswith('json') else 'excel_ready']
   f=JOB.outdir/name
   if not ready or not f.is_file():return self.reply(404,'결과 없음')
   return self.reply(200,f.read_bytes(),'application/json; charset=utf-8' if path.endswith('json') else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  return self.reply(404,'없음')
 def do_POST(self):
  global JOB
  if not self.authenticated():return self.reply(403,'접근 거부')
  path=urlsplit(self.path).path
  try:
   if path=='/api/pickdir':
    init=(self.readjson() if int(self.headers.get('Content-Length','0') or 0) else {}).get('path','')
    try:init=init if init and Path(init).is_absolute() and Path(init).is_dir() else str(Path.home())
    except (OSError,ValueError):init=str(Path.home())
    try:return self.jsonreply(200,{'path':pick_folder(init)})
    except RuntimeError as e:return self.reply(501,'폴더 선택 창을 열 수 없습니다 ('+str(e)+'). 경로를 직접 입력하세요.')
   if path=='/api/checkdir':
    base=safe_dir((self.readjson() or {}).get('path'));return self.jsonreply(200,{'path':str(base)})
   if path=='/api/opendir':
    if not JOB:return self.reply(404,'열 결과 폴더가 없습니다.')
    if not JOB.outdir.is_dir():return self.reply(404,'결과 폴더가 아직 만들어지지 않았습니다.')
    open_folder(JOB.outdir);return self.jsonreply(200,{'path':str(JOB.outdir)})
   if path=='/api/convert':
    # 이전에 저장된 분석_결과.json 으로 Excel 만 다시 만든다. 선택한 저장 폴더에 새 이름으로 저장.
    data=self.readjson();server=self.headers.get('X-Server','').strip() or None
    if server:server=str(parse_int(server,'서버 번호',12))
    base=safe_dir(unquote(self.headers.get('X-Outdir','')))
    wb,_=create_workbook(data,server,unquote(self.headers.get('X-Hero-Heat','')),unquote(self.headers.get('X-Squad-Heat','')))
    out=base/f"랭킹_분석_변환_{datetime.datetime.now():%Y%m%d_%H%M%S}_{secrets.token_hex(2)}.xlsx"
    wb.save(out);return self.jsonreply(200,{'path':str(out)})
   if path=='/api/start':
    payload=self.readjson()
    if not isinstance(payload,dict) or payload.get('confirmed') is not True:raise ValueError('사이트의 자동 수집 허용 여부를 확인했다는 체크가 필요합니다.')
    server=parse_int(payload.get('server'),'서버 번호',12);top=parse_int(payload.get('top'),'수집 인원',9);data=payload.get('ranking')
    if data is not None and not isinstance(data,dict):raise ValueError('랭킹 JSON 형식 오류')
    hh=str(payload.get('hero_heat') or '').strip();sh=str(payload.get('squad_heat') or '').strip()
    parse_threshold(hh,'영웅 총전투력 히트맵 기준');parse_threshold(sh,'소대 전투력 히트맵 기준')
    base=safe_dir(payload.get('outdir'))
    with JOB_LOCK:
     if JOB and JOB.thread.is_alive():return self.reply(409,'진행 중인 작업이 있습니다.')
     folder=base/f"{datetime.datetime.now():%Y%m%d_%H%M%S}_{secrets.token_hex(3)}"
     job=Job(server,top,folder,hh,sh);job.thread=threading.Thread(target=job.run,args=(data,),daemon=False);JOB=job;job.thread.start()
    return self.jsonreply(202,{'message':'수집 시작','folder':str(folder)})
   if path=='/api/stop':
    if not JOB or not JOB.thread.is_alive():return self.reply(409,'진행 중인 작업이 없습니다.')
    JOB.halt('사용자 중지');return self.jsonreply(200,{'message':'중지 요청됨'})
   return self.reply(404,'없음')
  except (ValueError,UnicodeError,TypeError,KeyError,AttributeError,OverflowError) as e:return self.reply(400,'요청 실패: '+str(e)[:250])
  except Exception as e:print('오류:',type(e).__name__,str(e)[:200],file=sys.stderr);return self.reply(500,'오류가 발생했습니다. 터미널을 확인하세요.')
def main():
 server=Server(('127.0.0.1',0),Handler);url=f'http://127.0.0.1:{server.server_port}/';print('로컬 화면:',url,flush=True);print('종료: Ctrl+C',flush=True);webbrowser.open(url)
 try:server.serve_forever()
 except KeyboardInterrupt:print('\n종료 중')
 finally:
  if JOB and JOB.thread.is_alive():JOB.halt('사용자 중지');JOB.thread.join()
  server.server_close()
if __name__=='__main__':main()
