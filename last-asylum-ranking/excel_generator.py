"""Last Asylum: 기존 JSON -> Excel. 사이트 수집 기능은 포함하지 않습니다."""
import json, re, sys, os, tempfile
from pathlib import Path
from decimal import Decimal, InvalidOperation
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter


def safe(v):
    if isinstance(v, str):
        v = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', v)
        if v.lstrip().startswith(('=', '+', '-', '@')): v = "'" + v
    return v

def number(v):
    if isinstance(v, bool) or v is None: return None
    if not isinstance(v, (str, int, float)): return None
    s=str(v).strip().replace(',', '')
    m=re.fullmatch(r'(\d+(?:\.\d+)?)\s*([KMBkmb])?', s)
    if not m: return None
    try:
        n=Decimal(m.group(1))*{'':Decimal(1),'K':Decimal(1000),'M':Decimal(1000000),'B':Decimal(1000000000)}[(m.group(2) or '').upper()]
        if n > Decimal('999999999999999'): return None
        return int(n) if n == n.to_integral_value() else float(n)
    except (InvalidOperation, ValueError): return None

def army(v):
    if v is None: return None
    m=re.fullmatch(r'\s*([\d,]+)\s*(?:/\s*[\d,]+)?\s*',str(v))
    return number(m.group(1)) if m else None

def source_data(data, server=None):
    if not isinstance(data,dict) or not isinstance(data.get('서버결과'),list):
        raise ValueError('JSON의 서버결과 배열을 확인하세요.')
    items=data['서버결과']
    if server is not None: items=[s for s in items if isinstance(s,dict) and str(s.get('서버'))==str(server)]
    if len(items)!=1 or not isinstance(items[0],dict):
        raise ValueError('서버를 정확히 하나 선택해 주세요.')
    s=items[0]
    if not isinstance(s.get('플레이어'),list): raise ValueError('플레이어 배열을 확인하세요.')
    return s

def lookup(p, keys):
    for key in keys:
        v=p.get(key)
        if isinstance(v,str) and v.strip(): return v.strip()
    return '확인 불가'

def parse_threshold(text, label='히트맵 기준'):
    """'26M', '26m 이상', '26,000,000' 같은 입력을 숫자로. 비어 있으면 None(히트맵 없음)."""
    if text is None: return None
    if isinstance(text,bool): raise ValueError(label+'을(를) 확인하세요.')
    if isinstance(text,(int,float)): n=number(text)
    else:
        t=str(text).strip()
        if not t: return None
        t=re.sub(r'\s*이상\s*$','',t).strip()
        n=number(t)
    if n is None or n<=0: raise ValueError(label+'은(는) 0보다 큰 숫자로 입력하세요. 예: 26M, 500K, 26000000')
    return n

HEAT_FILL=('FFFFFF','F8B4AC','B71C1C')  # 기준 미만(흰색) → 기준값(연한 빨강) → 최대(진한 빨강)
def add_heat(sheet, col, threshold):
    """threshold 이상인 셀에만 붉은 계열 색상. 미만 셀은 흰색(무색)으로 유지. 반환: 적용 여부."""
    if threshold is None: return False
    vals=[c.value for c in sheet[col][1:] if isinstance(c.value,(int,float)) and not isinstance(c.value,bool)]
    if not vals or max(vals)<threshold: return False
    end=max(max(vals),threshold+1)
    sheet.conditional_formatting.add(f'{col}2:{col}{sheet.max_row}',ColorScaleRule(
        start_type='num',start_value=threshold-0.5,start_color=HEAT_FILL[0],
        mid_type='num',mid_value=threshold,mid_color=HEAT_FILL[1],
        end_type='num',end_value=end,end_color=HEAT_FILL[2]))
    return True

def fold(sheet, names):
    """제목 행 이름으로 열을 찾아 기본 접힘(그룹, 숨김) 처리. 엑셀 열 머리 위 +로 펼칠 수 있음."""
    heads={c.value:c.column_letter for c in sheet[1]}
    for n in names:
        d=sheet.column_dimensions[heads[n]]; d.outlineLevel=1; d.hidden=True
    sheet.sheet_properties.outlinePr.summaryRight=True

def create_workbook(data, server=None, hero_min=None, squad_min=None):
    hero_min=parse_threshold(hero_min,'영웅 총전투력 히트맵 기준'); squad_min=parse_threshold(squad_min,'소대 전투력 히트맵 기준')
    s=source_data(data,server); players=s['플레이어']
    if len(players)>200000: raise ValueError('플레이어가 너무 많습니다. (Excel 행 한도 보호)')
    if not all(isinstance(p,dict) for p in players): raise ValueError('플레이어 데이터 형식을 확인하세요.')
    HERO='서버 총영웅 전투력 랭킹'; SQUAD='소대 전투력 랭킹'
    wb=Workbook(); ws=wb.active; ws.title=HERO
    ws.append(['순위','플레이어','UID','연맹','TOP HERO','총 영웅 전투력','전투력 원본 표시','상태','주의','프로필 URL'])
    ranked=sorted(players,key=lambda p:(number(p.get('영웅전투력_표시')) is None, -(number(p.get('영웅전투력_표시')) or 0),number(p.get('순위')) or 999999))
    squad_rows=[]
    for p in ranked:
        name=p.get('이름') or '확인 불가'; uid=str(p.get('ID') or '')
        alliance=lookup(p,['연맹','연맹_태그','alliance']); hero=lookup(p,['TOP HERO','TOP_HERO','top_hero'])
        hp=number(p.get('영웅전투력_표시'))
        warnings=p.get('주의',[]); warnings=warnings if isinstance(warnings,list) else [str(warnings)]
        ws.append([safe(x) for x in [p.get('순위'),name,uid,alliance,hero,hp,p.get('영웅전투력_표시'),p.get('상태'),'; '.join(str(x) for x in warnings),p.get('URL')]])
        cards=p.get('소대',[])
        if not isinstance(cards,list): cards=[]
        for c in cards:
            if not isinstance(c,dict): continue
            tiers=c.get('tiers') if isinstance(c.get('tiers'),list) else []
            tiertext=', '.join(f"{t.get('tier') or '?'}: {t.get('count') or '?'}" for t in tiers if isinstance(t,dict))
            cw=c.get('warnings',[]); cw=cw if isinstance(cw,list) else [str(cw)]
            squad_rows.append({'name':name,'uid':uid,'alliance':alliance,'number':number(c.get('number')),'title':c.get('title'),'power':number(c.get('power')),'raw':c.get('power'),'army':army(c.get('total')),'tiers':tiertext,'hero_power':hp,'seen':c.get('seen_title') or c.get('seen'),'warnings':'; '.join(str(x) for x in cw)})
    squad_rows.sort(key=lambda x:(x['power'] is None,-(x['power'] or 0),x['hero_power'] is None,-(x['hero_power'] or 0),x['uid'],x['number'] if x['number'] is not None else 999))
    sh=wb.create_sheet(SQUAD)
    sh.append(['소대 순위','플레이어','UID','연맹','소대 이름','소대 전투력','병력 수량','병력 티어별 수량','마지막 발견','주의'])
    for i,c in enumerate(squad_rows,1):
        # 소대 전투력: 사이트 표시값(예: 39.7M)을 숫자로 저장하고 같은 모양(M/K)으로 보여 줍니다. 숫자로 읽을 수 없으면 원문 그대로.
        power=c['power'] if c['power'] is not None else c['raw']
        sh.append([safe(x) for x in [i if c['power'] is not None else None,c['name'],c['uid'],c['alliance'],c['title'],power,c['army'],c['tiers'],c['seen'],c['warnings']]])
    for sheet in wb:
        sheet.freeze_panes='A2'; sheet.auto_filter.ref=sheet.dimensions
        for c in sheet[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1E3A5F')
        for col in sheet.columns:
            col=list(col); width=min(48,max(12,max(len(str(c.value or '')) for c in col)+2))
            sheet.column_dimensions[get_column_letter(col[0].column)].width=width
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value,(int,float)) and c.column not in (1,): c.number_format='#,##0.##'
    for c in sh['F'][1:]:
        if isinstance(c.value,(int,float)): c.number_format='[>=1000000]0.0,,"M";[>=1000]0.0,"K";0'
    applied={'hero':add_heat(ws,'F',hero_min),'squad':add_heat(sh,'F',squad_min)}
    fold(ws,['UID','상태','주의','프로필 URL']); fold(sh,['병력 수량','병력 티어별 수량'])
    return wb, {'server':s.get('서버'),'players':len(players),'squads':len(squad_rows),'heat_applied':applied,'unknown_alliance':sum(1 for p in players if lookup(p,['연맹','연맹_태그','alliance'])=='확인 불가')}

def save_atomic(wb,path):
    path=Path(path); path.parent.mkdir(parents=True,exist_ok=True)
    f=tempfile.NamedTemporaryFile(prefix='.ranking_',suffix='.xlsx',dir=path.parent,delete=False); tmp=f.name; f.close()
    try: wb.save(tmp); os.replace(tmp,path)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)

def main():
    import argparse
    ap=argparse.ArgumentParser(description='기존 수집 JSON을 Excel로 변환합니다.')
    ap.add_argument('json_path'); ap.add_argument('output_xlsx'); ap.add_argument('--server',help='서버가 여럿인 JSON에서 서버 번호 지정')
    args=ap.parse_args()
    try:
        with open(args.json_path,encoding='utf-8-sig') as f: data=json.load(f)
        wb,info=create_workbook(data,args.server); save_atomic(wb,args.output_xlsx)
        print(f"완료: 서버 {info['server']}, 플레이어 {info['players']}명, 소대 {info['squads']}개 → {args.output_xlsx}")
    except (ValueError, OSError, json.JSONDecodeError) as e:
        print(f'변환 실패: {e}',file=sys.stderr); return 1
    return 0
if __name__=='__main__': sys.exit(main())
