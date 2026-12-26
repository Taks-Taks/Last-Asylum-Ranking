const $=s=>document.querySelector(s), token=$('meta[name="local-token"]').content;
const MAX_JSON=100*1024*1024;
let running=false;
async function req(path,opts={}){const r=await fetch(path,{...opts,headers:{'X-Local-Token':token,...(opts.headers||{})}});if(!r.ok)throw Error(await r.text());return r;}
const post=(path,obj,headers={})=>req(path,{method:'POST',headers:{'Content-Type':'application/json',...headers},body:JSON.stringify(obj||{})});
async function save(r,name){const url=URL.createObjectURL(await r.blob()),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),10000);}

// ---- 히트맵 기준: 비우면 미적용, 숫자+K/M/B ----
function heatOf(id,label){
  const el=$('#'+id),v=el.value.trim();let err=null;
  if(v){const m=v.replace(/\s*이상\s*$/,'').replace(/,/g,'').match(/^(\d+(?:\.\d+)?)\s*([KMBkmb])?$/);if(!m||Number(m[1])<=0)err='예: 26M, 500K, 26000000 (0보다 큰 값)';}
  el.classList.toggle('bad',!!err);const h=$('#'+id+'-hint');h.classList.toggle('err',!!err);
  h.textContent=err||(v?'기준 이상인 셀만 붉은색으로 칠합니다.':'비어 있음: 히트맵을 적용하지 않습니다.');
  return {value:v,err};
}
// ---- 입력 검증: 숫자만, 1 이상, 상한은 두지 않음(자릿수만 제한) ----
function intOf(id,label,maxlen){
  const el=$('#'+id),v=el.value.trim();
  let err=null;
  if(!v)err=label+'을(를) 입력하세요.';
  else if(!/^[0-9]+$/.test(v))err=label+'은(는) 숫자만 입력할 수 있습니다.';
  else if(v.length>maxlen)err='너무 큰 값입니다. (최대 '+maxlen+'자리)';
  else if(Number(v)<1)err='1 이상이어야 합니다.';
  el.classList.toggle('bad',!!err);
  return {value:err?null:v,err};
}
function fmtTime(sec){if(sec<90)return '약 '+Math.round(sec)+'초';const m=sec/60;if(m<90)return '약 '+Math.round(m)+'분';const h=m/60;return '약 '+h.toFixed(1)+'시간';}
function refresh(){
  const s=intOf('server','서버 번호',12),t=intOf('top','수집 인원',9);
  $('#server-hint').textContent=s.err||'필수 · 1 이상의 정수';$('#server-hint').classList.toggle('err',!!s.err);
  $('#top-hint').textContent=t.err||'필수 · 1 이상의 정수 (상한 없음)';$('#top-hint').classList.toggle('err',!!t.err);
  const hh=heatOf('hero-heat','영웅'),sq=heatOf('squad-heat','소대');
  const est=$('#estimate');est.className='estimate';
  if(t.value){
    const n=Number(t.value),hasJson=!!$('#ranking').files[0],pages=n+(hasJson?0:1),sec=pages*1.45+20;
    let msg=`페이지 요청 약 ${pages.toLocaleString()}회 · 최소 ${fmtTime(sec)} 소요 예상 (요청 간격 1.2~1.7초 순차 · Chrome 3개 · 로딩 시간 제외)`;
    if(n>1000){est.classList.add('huge');msg+=` — 매우 많은 요청입니다. 사이트에 큰 부담을 줄 수 있고 제한 감지로 중단될 수 있으니 나누어 수집하세요.`;}
    else if(n>100){est.classList.add('heavy');msg+=` — 많은 요청입니다. 사이트 부담과 제한 감지 가능성을 고려하세요.`;}
    est.textContent=msg;
  }else est.textContent='';
  let why='';
  if(running)why='수집이 진행 중입니다.';
  else if(!$('#server').value.trim()||!$('#top').value.trim())why='서버 번호와 수집 인원을 입력하세요.';
  else if(s.err||t.err||hh.err||sq.err)why='입력값을 확인하세요.';
  else if(!$('#outdir').value.trim())why='저장 위치를 선택하세요.';
  else if(!$('#confirm').checked)why='4단계 사이트 이용 확인에 체크하면 시작할 수 있어요.';
  $('#start').disabled=!!why;$('#why').textContent=why;$('#stop').disabled=!running;
}
['server','top','outdir','hero-heat','squad-heat'].forEach(id=>$('#'+id).addEventListener('input',refresh));
$('#confirm').addEventListener('change',refresh);$('#ranking').addEventListener('change',refresh);

// ---- 저장 위치 ----
$('#pick').onclick=async()=>{
  $('#pick').disabled=true;$('#outdir-hint').textContent='폴더 선택 창을 여는 중… (다른 창 뒤에 열렸다면 작업 표시줄을 확인하세요)';
  try{const d=await(await post('/api/pickdir',{path:$('#outdir').value.trim()})).json();if(d.path){$('#outdir').value=d.path;refresh();}$('#outdir-hint').textContent=d.path?'선택됨. 시작 시 이 폴더 안에 새 하위 폴더를 만듭니다.':'선택을 취소했습니다.';}
  catch(e){$('#outdir-hint').textContent=e.message+' (경로를 직접 입력해도 됩니다)';}
  $('#pick').disabled=false;
};

// ---- 시작/중지 ----
$('#start').onclick=async()=>{
  try{
    const s=intOf('server','서버 번호',12),t=intOf('top','수집 인원',9);if(s.err||t.err)throw Error(s.err||t.err);
    const f=$('#ranking').files[0];if(f&&f.size>MAX_JSON)throw Error('JSON은 100MB 이하이어야 합니다.');
    if(Number(t.value)>100&&!confirm(`${Number(t.value).toLocaleString()}명을 수집합니다.\n페이지 요청이 매우 많아 사이트에 부담을 줄 수 있고, 접근 제한이 감지되면 중단됩니다.\n계속할까요?`))return;
    const ranking=f?JSON.parse(await f.text()):null;
    const outdir=$('#outdir').value.trim();if(!outdir)throw Error('저장 위치를 선택하세요.');const hh=heatOf('hero-heat'),sq=heatOf('squad-heat');if(hh.err||sq.err)throw Error('히트맵 기준을 확인하세요.');
    await post('/api/start',{server:s.value,top:t.value,confirmed:$('#confirm').checked,ranking,outdir,hero_heat:hh.value,squad_heat:sq.value});
    running=true;refresh();await poll();
  }catch(e){$('#status').textContent=e.message;$('#chip').className='chip err';$('#chip').textContent='오류';}
};
$('#stop').onclick=async()=>{try{await req('/api/stop',{method:'POST'});}catch(e){$('#status').textContent=e.message;}};

// ---- 진행 표시 ----
const DONE=['완료','완료, 확인 필요','일부 실패','사용자 중지','오류'];
async function poll(){
  try{
    const d=await(await req('/api/status')).json();
    running=!!d.target&&!DONE.includes(d.state)&&d.state!=='대기';
    const pct=d.target?Math.min(100,Math.round((d.completed||0)/d.target*100)):0;
    $('#bar').style.width=pct+'%';$('#barwrap').setAttribute('aria-valuenow',pct);
    $('#chip').textContent=d.state;
    $('#chip').className='chip'+(running?' run':d.state==='완료'?' ok':(d.state==='오류'||d.state==='일부 실패')?' err':'');
    $('#status').textContent=d.target?`처리 ${d.completed||0}/${d.target} (${pct}%) · 실패 ${d.failed||0}${(d.current||[]).length?' · 진행 '+d.current.join(', '):''}`:'아직 시작하지 않았습니다.';
    const logs=$('#logs'),stick=logs.scrollTop+logs.clientHeight>=logs.scrollHeight-8;logs.textContent=(d.logs||[]).join('\n');if(stick)logs.scrollTop=logs.scrollHeight;
    if(d.folder&&d.target)$('#resdir').textContent='저장 폴더: '+d.folder;
    $('#json').disabled=!d.json_ready;$('#excel').disabled=!d.excel_ready;$('#open').disabled=!(d.target&&d.json_ready);
    refresh();
  }catch(e){$('#status').textContent=e.message;}
}
$('#json').onclick=async()=>{try{await save(await req('/api/json'),'분석_결과.json');}catch(e){$('#status').textContent=e.message;}};
$('#excel').onclick=async()=>{try{await save(await req('/api/excel'),'랭킹_분석.xlsx');}catch(e){$('#status').textContent=e.message;}};
$('#open').onclick=async()=>{try{await post('/api/opendir');}catch(e){$('#status').textContent=e.message;}};
$('#convert').onclick=async()=>{
  const out=$('#convert-status');
  try{const f=$('#file').files[0];if(!f)throw Error('JSON 파일을 선택하세요.');if(!$('#outdir').value.trim())throw Error('먼저 2단계에서 저장 위치를 선택하세요.');if(f.size>MAX_JSON)throw Error('100MB 이하 JSON 파일만 가능합니다.');
    const r=await req('/api/convert',{method:'POST',headers:{'Content-Type':'application/json','X-Outdir':encodeURIComponent($('#outdir').value.trim()),'X-Hero-Heat':encodeURIComponent($('#hero-heat').value.trim()),'X-Squad-Heat':encodeURIComponent($('#squad-heat').value.trim())},body:await f.arrayBuffer()});
    out.textContent='저장 완료: '+(await r.json()).path;}
  catch(e){out.textContent=e.message;}
};
refresh();poll();setInterval(poll,2000);
