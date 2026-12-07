import json,re,sys
SP='/tmp/claude-0/-home-user/5cef5dca-889e-5842-9941-4e2642b69be7/scratchpad/'
src=open('/mnt/project-files/design/gantt-mock.html',encoding='utf-8').read()
def rep(old,new,count=1):
    global src
    n=src.count(old)
    assert n==count,(n,old[:80])
    src=src.replace(old,new)
def cut(a,b,new):
    """replace from marker a (inclusive) to marker b (exclusive)"""
    global src
    i=src.index(a);j=src.index(b,i)
    src=src[:i]+new+src[j:]
hol=json.load(open(SP+'merged.json'))['hol']

# ---------- head / title ----------
rep('<title>SAMPLE スケジュールボード</title>','<title>スケジュールボード α版</title>')
rep('.robadge{display:none;','.alpha{background:var(--accent);color:#fff;border-radius:4px;padding:1px 7px;font-size:11px;font-weight:700;margin-left:6px;vertical-align:2px}\n.robadge{display:none;')
rep('<div><h1 id="pname">サンプル商事</h1><div class="sub" id="psub">基幹システム刷新 業務移行計画</div></div>',
    '<div><h1><span id="pname">新しいプロジェクト</span><span class="alpha" title="試用版">α版</span></h1><div class="sub" id="psub"></div></div>')
rep('<div class="sub mono" id="fileinfo">共有フォルダー / SAMPLEスケジュールデータ.xlsx ・ 版 12 ・ 未保存の変更なし</div>',
    '<div class="sub mono" id="fileinfo">Excelを開いていません</div>')
rep('<button type="button" id="openBtn">開く</button>','<button type="button" id="openBtn" title="起動・ファイル画面へ">ファイル</button>')
rep('<button type="button" class="primary" id="saveBtn">保存</button>','<button type="button" class="primary" id="saveBtn" title="開いているExcelに上書き保存（Ctrl+S）">保存</button>')

# ---------- SC-06 markup ----------
i=src.index('<!-- SC-06 -->');j=src.index('</section>',i)+len('</section>')
src=src[:i]+'''<!-- SC-06 -->
  <section class="screen" id="scr-file">
    <div class="card">
      <h2>データ用Excelを開く</h2>
      <div class="note">一覧表形式のデータ用Excel（「一覧」シートがあるもの）を開くと、ガントチャートを表示します。変更は「保存」で、最初に開いたExcelに上書きされます。Edge か Chrome で使ってください。</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:12px">
        <button type="button" class="btn primary" id="pickBtn">Excelを選ぶ（開く）</button>
        <button type="button" class="btn" id="appendBtn" title="別のExcelの一覧を今のデータに足します">追加する</button>
        <button type="button" class="btn" id="newBtn">新規作成</button>
        <button type="button" class="btn" id="saveAsBtn">名前を付けて保存</button>
      </div>
      <div class="note" id="fsNote" style="margin-top:8px"></div>
      <h3>最近使ったExcel <span class="note" id="mruCount"></span></h3>
      <div class="tbl-wrap"><table class="t" id="mruTbl"></table></div>
      <div class="note" style="margin-top:6px">履歴はこのPCのブラウザだけに記録します（Excelの中身は記録しません）。ブラウザを開き直したあとは「このファイルの編集を許可しますか」と確認が出るので、許可してください。「外す」は履歴から消すだけで、Excelファイルは消えません。</div>
      <h3>追加する（追加読み込み）のルール</h3>
      <div class="tbl-wrap"><table class="t">
        <tr><th>シート</th><th>扱い</th></tr>
        <tr><td>一覧</td><td>今のデータの最後に足します。スケジュールIDと項目IDは振り直し、親子と先行項目のつながりは保ちます。Statusは名前で照合し、見つからなければ空欄にします。</td></tr>
        <tr><td>項目マスタ</td><td>同じ名前の項目があれば今の項目を使います。なければ追加します（IDが重なるときは新しいIDにします）。</td></tr>
        <tr><td>設定・非稼働日・ステータスマスタ</td><td>読みません。先に開いたExcelのものを使います。</td></tr>
        <tr><td>保存先</td><td>変わりません。最初に開いたExcelに保存します。</td></tr>
      </table></div>
      <h3>α版でまだできないこと</h3>
      <ul class="note" style="margin:6px 0 0;padding-left:20px;line-height:1.8">
        <li>現行のガントExcel（シート「スケジュール_…」）を直接取り込むこと。変換済みの一覧表形式Excelを開いてください。</li>
        <li>日付が決まっていない項目をガントに出すこと。読み込んだ内容はそのまま保存し直します。</li>
        <li>同じExcelを複数の人が同時に編集すること。保存の前に、ほかの人が更新していないかだけ確認します。</li>
      </ul>
    </div>
  </section>'''+src[j:]

# ---------- library inline placeholder ----------
rep('<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>','<!--XLSXLIB-->')

# ---------- today ----------
rep("const TODAY=D('2026-12-03');","const TODAY=(()=>{const t=new Date();return Date.UTC(t.getFullYear(),t.getMonth(),t.getDate())/864e5})();\nconst E0=D('1899-12-30');")

# ---------- sample data -> blank template ----------
a=src.index('/* ===== sample data');b=src.index('/* ===== tree helpers')
old=src[a:b]
cats=re.search(r" cats:\[\n(.*?)\],\n sts:(\[.*?\]),\n",old,re.S)
catsJs='['+cats.group(1).strip()+']';stsJs=cats.group(2)
src=src[:a]+f'''/* ===== 新規作成のひな形 ===== */
const DEF_CATS={catsJs};
const DEF_STS={stsJs};
const DEF_HOL={json.dumps(hol,ensure_ascii=False)};
const clone=o=>JSON.parse(JSON.stringify(o));
function blankState(){{const[y,m]=YMD(TODAY);return{{set:{{name:'新しいプロジェクト',sub:'',pstart:`${{y}}-${{String(m).padStart(2,'0')}}-01`,scale:7,offset:0,week:1,today:1,nonwork:[0,6],count:'WORKDAY',shownw:1}},
  hol:clone(DEF_HOL),cats:clone(DEF_CATS),sts:clone(DEF_STS),rows:[],bars:[],pend:[],marks:[]}}}}
const S={{...blankState(),ui:{{scr:'file',collapsed:new Set(),compact:false,sel:'',f:{{ven:'',st:'',cat:'',kw:''}}}}}};
let seq=0;
const newBarId=()=>{{let id;do{{id='B'+String(++seq).padStart(4, '0')}}while(S.bars.some(b=>b.id===id)||S.pend.some(b=>b.id===id));return id}};
const newRowId=(taken)=>{{let n=S.rows.length+1,id;const has=id=>S.rows.some(r=>r.id===id)||(taken&&taken.has(id));do{{id='R'+String(n++).padStart(4,'0')}}while(has(id));return id}};

'''+src[b:]

rep("'B'+String(++seq).padStart(4,'0')","newBarId()",2)

# ---------- undo includes cats/pend ----------
rep("const pushUndo=()=>{undoStack.push(JSON.stringify({bars:S.bars,rows:S.rows}));",
    "const pushUndo=()=>{undoStack.push(JSON.stringify({bars:S.bars,rows:S.rows,pend:S.pend,cats:S.cats}));")
rep("const o=JSON.parse(v);S.bars=o.bars;S.rows=o.rows;dirty();",
    "const o=JSON.parse(v);S.bars=o.bars;S.rows=o.rows;if(o.pend)S.pend=o.pend;if(o.cats)S.cats=o.cats;dirty();")

# ---------- row dialog ----------
rep("{id:null,parent:pre.parent??'P1',order:pre.order??999,kind:'通常',name:'',vendor:'',st:'S1',owner:''}",
    "{id:null,parent:pre.parent??'',order:pre.order??999,kind:pre.kind||'通常',name:'',vendor:'',st:pre.kind==='見出し'?'':(S.sts[0]||{}).id||'',owner:''}")
rep('''    <label class="fld"><span>責任者</span><input type="text" id="rO" value="${esc(r.owner)}"></label>\n''','')
rep("owner:$('rO').value.trim()});","owner:r.owner||''});")
rep("const o=id?r:{id:'R'+String(100+S.rows.length),","const o=id?r:{id:newRowId(),")
rep("const dsc=r.id?desc(r.id):[];const ids=r.id?[r.id,...dsc.map(x=>x.id)]:[];const nb=S.bars.filter(b=>ids.includes(b.row)).length;",
    "const dsc=r.id?desc(r.id):[];const ids=r.id?[r.id,...dsc.map(x=>x.id)]:[];const nb=S.bars.filter(b=>ids.includes(b.row)).length;const np=S.pend.filter(b=>ids.includes(b.row)).length;")
rep("${id?`<div class=\"note\">このスケジュールの項目: ${nb}個",
    "${np?`<div class=\"note\">日付が決まっていない項目が ${np} 個あります（α版ではガントに出ませんが、保存すると残ります）。</div>`:''}${id?`<div class=\"note\">このスケジュールの項目: ${nb}個")
rep("S.rows=S.rows.filter(x=>!ids.includes(x.id));S.bars=S.bars.filter(b=>!ids.includes(b.row));",
    "S.rows=S.rows.filter(x=>!ids.includes(x.id));S.bars=S.bars.filter(b=>!ids.includes(b.row));S.pend=S.pend.filter(b=>!ids.includes(b.row));")

# ---------- empty gantt ----------
rep('if(!rows.length)html+=`<div class="note" style="padding:24px">条件に合うスケジュールがありません。絞り込みを解除してください。</div>`;',
    'if(!rows.length)html+=S.rows.length?`<div class="note" style="padding:24px">条件に合うスケジュールがありません。絞り込みを解除してください。</div>`:`<div class="note" style="padding:24px">スケジュールがまだありません。 <button type="button" class="btn primary" data-newrow>＋ 最初のスケジュールを追加</button></div>`;')

# ---------- file logic: dirty/save ----------
a=src.index('let ver=12,isDirty=false;');b=src.index("document.addEventListener('click',e=>{const t=e.target.closest('[data-toast]')")
src=src[:a]+'''let isDirty=false,savedAt='';
let CUR={name:'',handle:null,mod:0,extra:[]};
const hm=()=>{const d=new Date();return `${String(d.getHours()).padStart(2,'0')}:${String(d.getMinutes()).padStart(2,'0')}`};
function info(){const el=document.getElementById('fileinfo');
  const nm=CUR.name||(S.rows.length||isDirty?'新規データ（保存先未設定）':'');
  if(!nm){el.textContent='Excelを開いていません';return}
  el.textContent=`${nm}${CUR.extra.length?`（＋追加読み込み ${CUR.extra.length}件）`:''} ・ ${isDirty?'未保存の変更あり':savedAt?`${savedAt} に保存済み`:'未保存の変更なし'}`;
  document.title=`${isDirty?'● ':''}${S.set.name||'スケジュール'} - スケジュールボード α版`}
function dirty(){isDirty=true;info()}
document.getElementById('saveBtn').onclick=()=>save();
'''+src[b:]

# ---------- SC-06 MRU + IO ----------
a=src.index('/* ===== SC-06 起動・参照履歴 ===== */');b=src.index('/* ===== 一覧表形式のExcelを読み込む ===== */')
src=src[:a]+r'''/* ===== SC-06 起動・参照履歴（IndexedDB に5件） ===== */
const MRU_MAX=5;let MRU=[];
let idbP=null;
const idb=()=>idbP||(idbP=new Promise((res,rej)=>{const q=indexedDB.open('gantt-alpha',1);q.onupgradeneeded=()=>q.result.createObjectStore('mru',{keyPath:'f'});q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error)}));
const tx=(mode,fn)=>idb().then(db=>new Promise((res,rej)=>{const t=db.transaction('mru',mode);const st=t.objectStore('mru');const r=fn(st);t.oncomplete=()=>res(r&&r.result);t.onerror=()=>rej(t.error)}));
async function mruLoad(){try{MRU=(await tx('readonly',s=>s.getAll())||[]).sort((a,b)=>a.at<b.at?1:-1)}catch(e){MRU=[]}renderMru()}
async function mruAdd(f,h){try{let list=(await tx('readonly',s=>s.getAll()))||[];
    const rec={f,p:S.set.name,at:nowStr()};if(h)rec.h=h;
    try{await tx('readwrite',s=>s.put(rec))}catch(e){delete rec.h;await tx('readwrite',s=>s.put(rec))}list=[rec,...list.filter(x=>x.f!==f)].sort((a,b)=>a.at<b.at?1:-1);
    for(const old of list.slice(MRU_MAX))await tx('readwrite',s=>s.delete(old.f))}catch(e){}
  await mruLoad()}
async function mruDel(f){try{await tx('readwrite',s=>s.delete(f))}catch(e){}await mruLoad()}
function renderMru(){document.getElementById('mruCount').textContent=`（${MRU.length}／${MRU_MAX}件）`;
  document.getElementById('mruTbl').innerHTML=MRU.length?'<tr><th>ファイル名</th><th>プロジェクト名</th><th>最後に開いた日時</th><th></th></tr>'+MRU.map((m,i)=>`<tr><td><button type="button" class="btn" data-open="${i}" style="border:0;padding:2px 0;color:var(--accent);font-weight:700;background:none">${esc(m.f)}</button>${m.h?'':' <span class="note">（場所の記録なし）</span>'}</td><td>${esc(m.p)}</td><td class="mono">${m.at}</td><td><button type="button" class="btn" data-mdel="${i}" aria-label="履歴から外す">外す</button></td></tr>`).join(''):'<tr><td class="note">まだ開いたExcelはありません。「Excelを選ぶ（開く）」から始めてください。</td></tr>'}
function nowStr(){const d=new Date();const z=n=>String(n).padStart(2,'0');return `${d.getFullYear()}-${z(d.getMonth()+1)}-${z(d.getDate())} ${z(d.getHours())}:${z(d.getMinutes())}:${z(d.getSeconds())}`.slice(0,16)}
document.getElementById('mruTbl').addEventListener('click',e=>{const o=e.target.closest('[data-open]');if(o){openMru(MRU[+o.dataset.open]);return}
  const d=e.target.closest('[data-mdel]');if(d){const m=MRU[+d.dataset.mdel];mruDel(m.f).then(()=>toast(`${m.f} を履歴から外しました（ファイルは消えません）`))}});

/* ===== 確認ダイアログ ===== */
function ask(html,ok,cancel='キャンセル'){return new Promise(res=>{
  mroot.innerHTML=`<div class="mask"><div class="modal" role="dialog" aria-modal="true" aria-labelledby="askT" style="max-width:520px"><h2 id="askT">確認</h2><div style="line-height:1.7">${html}</div><div class="foot"><button type="button" class="btn" id="askNo">${cancel}</button><button type="button" class="btn primary" id="askOk">${ok}</button></div></div></div>`;
  const done=v=>{close();res(v)};document.getElementById('askNo').onclick=()=>done(false);document.getElementById('askOk').onclick=()=>done(true);document.getElementById('askOk').focus()})}
const discardOk=()=>isDirty?ask('保存していない変更があります。<b>変更を捨てて</b>続けますか？<br><span class="note">残したいときは「キャンセル」を押して、先に「保存」してください。</span>','変更を捨てて続ける'):Promise.resolve(true);

/* ===== ファイルの選択・読み書き ===== */
const XT=[{description:'Excel ブック',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}];
let FSOK=typeof window.showOpenFilePicker==='function';
const pickFile=document.getElementById('pickFile');
async function pickExcel(){
  if(FSOK){try{const[h]=await window.showOpenFilePicker({types:XT,multiple:false});return{file:await h.getFile(),handle:h}}
    catch(e){if(e.name==='AbortError')return null;FSOK=false;fsNote()}}
  return new Promise(res=>{pickFile.onchange=()=>{const f=pickFile.files[0];pickFile.value='';res(f?{file:f,handle:null}:null)};pickFile.click()})}
function fsNote(){document.getElementById('fsNote').textContent=FSOK?'':'このブラウザ（または表示のしかた）では、Excelへの直接の上書きができません。「保存」はExcelのダウンロードになります。共有フォルダーのHTMLを Edge か Chrome で直接開くと、上書き保存できます。'}
async function openPicked(pick){if(!pick)return;
  let R;try{R=readListExcel(await pick.file.arrayBuffer())}catch(err){toast(err.message||String(err));return}
  applyState(R.state);CUR={name:pick.file.name,handle:pick.handle,mod:pick.file.lastModified,extra:[]};isDirty=false;savedAt='';info();
  await mruAdd(pick.file.name,pick.handle);
  document.querySelector('[data-scr="gantt"]').click();
  toast(`${pick.file.name} を開きました（スケジュール${R.rows}件・項目${R.bars}個${R.undated?`。日付未定の項目${R.undated}個はガントに出ません`:''}）`)}
async function openMru(m){if(!m)return;
  if(!m.h){toast('このExcelは場所を記録できていません。「Excelを選ぶ（開く）」から選び直してください');return}
  try{let p=await m.h.queryPermission({mode:'readwrite'});if(p!=='granted')p=await m.h.requestPermission({mode:'readwrite'});
    if(p!=='granted'){toast('ファイルの編集が許可されませんでした');return}
    const file=await m.h.getFile();if(!await discardOk())return;await openPicked({file,handle:m.h})}
  catch(e){toast(`${m.f} を開けませんでした。移動・名前の変更・削除をされた可能性があります。「外す」で履歴から外せます`)}}
async function writeTo(h){const w=await h.createWritable();await w.write(new Blob([workbookBytes()],{type:XT[0].accept&&Object.keys(XT[0].accept)[0]}));await w.close();return(await h.getFile()).lastModified}
async function save(){
  if(!CUR.handle)return saveAs();
  try{let p=await CUR.handle.queryPermission({mode:'readwrite'});if(p!=='granted')p=await CUR.handle.requestPermission({mode:'readwrite'});
    if(p!=='granted'){toast('ファイルの編集が許可されませんでした。「名前を付けて保存」で別の場所に保存できます');return}
    const f=await CUR.handle.getFile();
    if(CUR.mod&&f.lastModified!==CUR.mod&&!await ask(`<b>${esc(CUR.name)}</b> は、このアプリで開いたあとに別の人かアプリで更新されています。<br>上書きすると、その更新は消えます。上書きしますか？<br><span class="note">迷うときは「キャンセル」して「名前を付けて保存」で別名に保存してください。</span>`,'上書きする'))return;
    CUR.mod=await writeTo(CUR.handle);isDirty=false;savedAt=hm();info();await mruAdd(CUR.name,CUR.handle);toast(`${CUR.name} に保存しました`)}
  catch(e){toast(e&&e.name==='NoModificationAllowedError'||e&&e.name==='InvalidStateError'?'保存できませんでした。Excelでこのファイルを開いていると上書きできません。Excelを閉じてからもう一度「保存」を押してください':`保存できませんでした（${e&&e.message||e}）`)}}
async function saveAs(){const name=CUR.name||`${(S.set.name||'スケジュール').replace(/[\\\/:*?"<>|]/g,'_')}.xlsx`;
  if(FSOK&&typeof window.showSaveFilePicker==='function'){
    try{const h=await window.showSaveFilePicker({suggestedName:name,types:XT});const mod=await writeTo(h);
      CUR={name:h.name,handle:h,mod,extra:[]};isDirty=false;savedAt=hm();info();await mruAdd(h.name,h);toast(`${h.name} に保存しました。これからはこのExcelに保存します`);return}
    catch(e){if(e.name==='AbortError')return;FSOK=false;fsNote()}}
  const url=URL.createObjectURL(new Blob([workbookBytes()],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),4000);
  isDirty=false;savedAt=hm();if(!CUR.name)CUR.name=name;info();toast(`${name} をダウンロードしました。共有フォルダーの元のExcelと置き換えてください`)}
async function newData(){if(!await discardOk())return;applyState(blankState());CUR={name:'',handle:null,mod:0,extra:[]};isDirty=false;savedAt='';info();
  document.querySelector('[data-scr="gantt"]').click();toast('新しいデータを作りました。「名前を付けて保存」で保存先を決めてください')}

/* ===== 追加する（設計書5.12） ===== */
function planAppend(X){
  const catMap={},newCats=[];const ids=new Set(S.cats.map(c=>c.id));
  for(const c of X.cats){const same=S.cats.find(x=>x.name===c.name)||newCats.find(x=>x.name===c.name);
    if(same){catMap[c.id]=same.id;continue}
    let id=c.id;if(ids.has(id)){let n=S.cats.length+newCats.length+1;do{id='C'+String(n++).padStart(2,'0')}while(ids.has(id))}
    ids.add(id);newCats.push({...c,id});catMap[c.id]=id}
  const stName=Object.fromEntries(X.sts.map(s=>[s.id,s.name]));let stMiss=0;
  const rowMap={},taken=new Set();for(const r of X.rows){const id=newRowId(taken);taken.add(id);rowMap[r.id]=id}
  let top=Math.max(0,...S.rows.filter(r=>!r.parent).map(r=>r.order));
  const rows=X.rows.map(r=>{const nm=stName[r.st];const s=nm?S.sts.find(x=>x.name===nm):null;if(r.st&&!s)stMiss++;
    return{...r,id:rowMap[r.id],parent:r.parent?rowMap[r.parent]||'':'',order:r.parent?r.order:(top+=10),st:s?s.id:''}});
  const barMap={};const used=new Set([...S.bars,...S.pend].map(b=>b.id));let n=seq;
  const nb=()=>{let id;do{id='B'+String(++n).padStart(4,'0')}while(used.has(id));used.add(id);return id};
  for(const b of[...X.bars,...X.pend])barMap[b.id]=nb();
  const fix=b=>({...b,id:barMap[b.id],row:rowMap[b.row],cat:catMap[b.cat]||b.cat,pred:b.pred?barMap[b.pred]||'':''});
  return{rows,bars:X.bars.map(fix),pend:X.pend.map(fix),newCats,stMiss,seq:n}}
async function appendData(){if(roBlock())return;
  if(!CUR.name&&!S.rows.length){toast('先に「Excelを選ぶ（開く）」か「新規作成」をしてください');return}
  const pick=await pickExcel();if(!pick)return;
  let R;try{R=readListExcel(await pick.file.arrayBuffer())}catch(err){toast(err.message||String(err));return}
  const P=planAppend(R.state);
  const ok=await ask(`<b>${esc(pick.file.name)}</b> を今のデータに追加します。
    <ul style="margin:8px 0;padding-left:20px"><li>スケジュール ${P.rows.length} 件（最上位 ${P.rows.filter(r=>!r.parent).length} 件をいちばん下に追加）</li><li>項目 ${P.bars.length} 個${P.pend.length?`（ほかに日付未定 ${P.pend.length} 個）`:''}</li>
    <li>項目マスタに追加 ${P.newCats.length} 件${P.newCats.length?`：${P.newCats.map(c=>esc(c.name)).join('、')}`:''}</li>${P.stMiss?`<li>Statusの名前が見つからないスケジュール ${P.stMiss} 件は、Statusを空欄にします</li>`:''}</ul>
    <span class="note">設定・非稼働日・ステータスマスタは読みません。保存先は ${esc(CUR.name||'（未設定）')} のままです。</span>`,'追加する');
  if(!ok)return;
  pushUndo();S.cats.push(...P.newCats);S.rows.push(...P.rows);S.bars.push(...P.bars);S.pend.push(...P.pend);seq=P.seq;CUR.extra.push(pick.file.name);
  dirty();fillFilters();document.querySelector('[data-scr="gantt"]').click();toast(`${pick.file.name} を追加しました（スケジュール${P.rows.length}件・項目${P.bars.length}個）`,true)}

/* ===== 一覧表形式のExcelを書き出す ===== */
function workbookBytes(){
  const W7='日月火水木金土',st=S.set,thin={style:'thin',color:{rgb:'D0D5DD'}};
  const order=[];const walk=(p,lv)=>{for(const r of kids(p)){order.push([r,lv]);walk(r.id,lv+1)}};walk('',1);
  const H=['スケジュールID','親スケジュールID','階層Lv','種別','担当','対象名','Status','項目ID','項目','ラベル','開始日','終了日',WD()?'日数（稼働日）':'日数（暦日）','先行項目ID','ずらし日数','備考'];
  const aoa=[H],sty=[];const stN=id=>(S.sts.find(s=>s.id===id)||{}).name||'';
  for(const[r,lv]of order){
    const items=[...S.bars.filter(b=>b.row===r.id).sort((a,b)=>a.s-b.s||a.e-b.e),...S.pend.filter(b=>b.row===r.id).map(b=>({...b,und:1}))];
    for(const b of(items.length?items:[null])){
      const note=b?(b.und?(b.note||'日付未定'):(b.note||(b.s===b.e?'マイルストン（◆）':''))):'';
      aoa.push([r.id,r.parent,lv,r.kind,r.vendor,r.name,stN(r.st),b?b.id:'',b?cat(b.cat).name:'',b?b.label:'',b&&!b.und?b.s-E0:'',b&&!b.und?b.e-E0:'',b&&!b.und?days(b):'',b?b.pred:'',b&&b.pred?b.lag:'',note]);
      sty.push({r,lv,b})}}
  const ws=XLSX.utils.aoa_to_sheet(aoa);const A=(c,r)=>XLSX.utils.encode_cell({c,r});
  H.forEach((_,c)=>{ws[A(c,0)].s={font:{bold:true,color:{rgb:'FFFFFF'}},fill:{patternType:'solid',fgColor:{rgb:'1F2937'}},alignment:{vertical:'center',wrapText:true}}});
  sty.forEach(({r,lv,b},i)=>{const R=i+1;const fill=r.kind==='見出し'?'E5E7EB':r.kind==='項'?'F3F4F6':null;
    for(let c=0;c<H.length;c++){const k=A(c,R);if(!ws[k])ws[k]={t:'s',v:''};const s={border:{bottom:thin}};if(fill)s.fill={patternType:'solid',fgColor:{rgb:fill}};ws[k].s=s}
    ws[A(5,R)].s.alignment={indent:lv-1};if(fill)ws[A(5,R)].s.font={bold:true};
    for(const c of[10,11])if(ws[A(c,R)].t==='n'){ws[A(c,R)].z='yyyy/mm/dd';ws[A(c,R)].s.numFmt='yyyy/mm/dd'}
    if(b){const col=cat(b.cat).color.replace('#','').toUpperCase();ws[A(8,R)].s.fill={patternType:'solid',fgColor:{rgb:col}};if(lum('#'+col)<.55)ws[A(8,R)].s.font={color:{rgb:'FFFFFF'}};
      if(b.und)ws[A(15,R)].s.fill={patternType:'solid',fgColor:{rgb:'FEF3C7'}}}});
  ws['!cols']=[11,11,7,7,10,34,20,9,16,30,11,11,9,11,8,24].map(w=>({wch:w}));
  ws['!autofilter']={ref:`A1:${XLSX.utils.encode_col(H.length-1)}${aoa.length}`};
  const sheet=(rows,widths,fmt)=>{const s=XLSX.utils.aoa_to_sheet(rows);s['!cols']=widths.map(w=>({wch:w}));rows[0].forEach((_,c)=>{s[A(c,0)].s={font:{bold:true}}});if(fmt)fmt(s);return s};
  const od=D(st.pstart)+(+st.offset);
  const setS=sheet([['項目','値','説明'],['プロジェクト名',st.name,''],['サブタイトル',st.sub||'',''],['プロジェクト開始日',D(st.pstart)-E0,'日付軸の基準日（現行 I1）'],
    ['スケール（1列の日数）',+st.scale,'1=日、7=週、28以上は月表示'],['表示開始（開始日から何日後）',+st.offset,`日付では ${ISO(od).replace(/-/g,'/')}`],
    ['週の始まり',+st.week===1?'月曜':'日曜',''],['今日線',+st.today?'表示する':'表示しない',''],['休みの曜日',[...st.nonwork].sort().map(i=>W7[i]).join('・'),''],
    ['日数の数え方',st.count==='WORKDAY'?'稼働日で数える':'暦日で数える','開始日・終了日を含む'],['非稼働日を塗る',+st.shownw?'塗る（日スケールのとき）':'塗らない','']],[28,30,30],
    s=>{s.B4.z='yyyy/mm/dd';s.B4.s={numFmt:'yyyy/mm/dd'}});
  const hs=[...S.hol].sort((a,b)=>a.d<b.d?-1:1);
  const holS=sheet([['日付','区分','名称'],...hs.map(h=>[D(h.d)-E0,h.t,h.n])],[12,8,30],s=>{hs.forEach((_,i)=>{const c=s[A(0,i+1)];c.z='yyyy/mm/dd';c.s={numFmt:'yyyy/mm/dd'}})});
  const catS=sheet([['項目ID','項目','色','凡例に出す','有効','使用数'],...S.cats.map(c=>[c.id,c.name,c.color,c.legend?'○':'',c.on?'○':'',S.bars.filter(b=>b.cat===c.id).length+S.pend.filter(b=>b.cat===c.id).length])],[9,20,10,10,6,8],
    s=>S.cats.forEach((c,i)=>{s[A(2,i+1)].s={fill:{patternType:'solid',fgColor:{rgb:c.color.replace('#','').toUpperCase()}},font:{color:{rgb:lum(c.color)<.55?'FFFFFF':'1A1A1A'}}}}));
  const stS=sheet([['ステータスID','ステータス','色'],...S.sts.map(s=>[s.id,s.name,s.color])],[12,26,10],
    s=>S.sts.forEach((t,i)=>{s[A(2,i+1)].s={fill:{patternType:'solid',fgColor:{rgb:t.color.replace('#','').toUpperCase()}}}}));
  const nb=S.bars.length,np=S.pend.length;const d=new Date();
  const lines=[['スケジュールボード α版 データ用Excel（一覧表形式）'],[`プロジェクト: ${st.name}　${st.sub||''}`],
    [`保存日時: ${nowStr().replace(/-/g,'/')}　　スケジュール ${S.rows.length} 件・項目 ${nb+np} 個（うち日付未定 ${np} 個）`],[''],
    ['シートの内容'],['・一覧: 1行が「スケジュール1つ」または「スケジュールの中の項目1つ」。同じスケジュールIDの行が続くと、そのスケジュールに項目が複数あることを表す。'],
    ['・設定 / 非稼働日: プロジェクト設定と、休日・出勤日の一覧（祝日マスタ）。'],['・項目マスタ / ステータスマスタ: 一覧の「項目」「Status」列で使う名前と色。'],[''],
    ['列の説明（一覧シート）'],['・スケジュールID・親スケジュールID: 階層を決める列。親が空なら最上位。'],['・階層Lv・対象名の字下げ・日数: 見やすさのための参考。読み込みでは使わない。'],
    ['・種別: 見出し（最上位の区切り）／項（細いグレーの区切り線）／通常（項目を置けるスケジュール）。'],['・項目・ラベル: 項目マスタの名前（色が決まる）と、その項目1個ごとの表示名。'],
    ['・先行項目ID・ずらし日数: 先行項目の終了日から何稼働日あけて始めるか。'],['・備考: 開始日＝終了日の項目は「マイルストン（◆）」。日付未定の項目は開始日・終了日が空（黄色）。'],[''],
    ['このExcelをExcelで直接直すときの注意'],['・行の並び順がアプリの表示順になる。スケジュールIDは重ならないようにする。'],['・アプリで開いている間にExcelで直したときは、アプリで保存する前にアプリで開き直す。']];
  const ex=XLSX.utils.aoa_to_sheet(lines);ex['!cols']=[{wch:120}];[0,4,9,17].forEach(r=>{ex[A(0,r)].s={font:{bold:true,sz:12}}});
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ex,'説明');XLSX.utils.book_append_sheet(wb,ws,'一覧');XLSX.utils.book_append_sheet(wb,setS,'設定');XLSX.utils.book_append_sheet(wb,holS,'非稼働日');
  XLSX.utils.book_append_sheet(wb,catS,'項目マスタ');XLSX.utils.book_append_sheet(wb,stS,'ステータスマスタ');
  wb.Workbook={Views:[{activeTab:1}]};
  return XLSX.write(wb,{bookType:'xlsx',type:'array',cellStyles:true})}

'''+src[b:]

# ---------- reader tweaks ----------
rep('const snapState=()=>JSON.parse(JSON.stringify({set:S.set,hol:S.hol,cats:S.cats,sts:S.sts,rows:S.rows,bars:S.bars,marks:S.marks}));\nconst SAMPLE=snapState();\n','')
rep("Object.assign(S,{set:c.set,hol:c.hol,cats:c.cats,sts:c.sts,rows:c.rows,bars:c.bars,marks:c.marks||[]});",
    "Object.assign(S,{set:c.set,hol:c.hol,cats:c.cats,sts:c.sts,rows:c.rows,bars:c.bars,pend:c.pend||[],marks:c.marks||[]});S.ui.f={ven:'',st:'',cat:'',kw:''};['fKw'].forEach(x=>document.getElementById(x).value='');")
rep("seq=Math.max(0,...S.bars.map(b=>+String(b.id).replace(/\\D/g,'')||0));","seq=Math.max(0,...[...S.bars,...S.pend].map(b=>+String(b.id).replace(/\\D/g,'')||0));")
rep("function readListExcel(buf,fname){\n  if(typeof XLSX==='undefined')throw new Error('Excelを読む部品（SheetJS）を読み込めませんでした。ネットワークを確認してください');",
    "function readListExcel(buf){\n  if(typeof XLSX==='undefined')throw new Error('Excelを読む部品を読み込めませんでした');")
rep("const E0=D('1899-12-30');const day=","const day=")
rep("const set={...SAMPLE.set};","const B0=blankState();const set={...B0.set};")
rep(":SAMPLE.sts;",":B0.sts;")
rep("const rows=[],bars=[],seen=new Map(),ord={};let undated=0,gen=0;","const rows=[],bars=[],pend=[],seen=new Map(),ord={};let undated=0,gen=0;")
rep("const s0=day(r['開始日']),e0=day(r['終了日']);if(s0==null||e0==null||s0>e0){undated++;continue}\n    bars.push({id:bid||'BX'+(++gen),row:sid,cat:catId(r['項目']),s:s0,e:e0,label:str(r['ラベル']),pred:str(r['先行項目ID']),lag:r['ずらし日数']===''?1:+r['ずらし日数']||0})}",
    "const s0=day(r['開始日']),e0=day(r['終了日']);let note=str(r['備考']);if(note==='マイルストン（◆）')note='';\n    const it={id:bid||'BX'+(++gen),row:sid,cat:catId(r['項目']),label:str(r['ラベル']),pred:str(r['先行項目ID']),lag:r['ずらし日数']===''?1:+r['ずらし日数']||0};if(note)it.note=note;\n    if(s0==null||e0==null||s0>e0){undated++;pend.push(it);continue}\n    bars.push({...it,s:s0,e:e0})}")
rep("const ids=new Set(bars.map(b=>b.id));bars.forEach(b=>{if(b.pred&&!ids.has(b.pred))b.pred=''});\n  return {state:{set,hol,cats,sts,rows,bars,marks:[]},rows:rows.length,bars:bars.length,undated}}",
    "const ids=new Set([...bars,...pend].map(b=>b.id));[...bars,...pend].forEach(b=>{if(b.pred&&!ids.has(b.pred))b.pred=''});\n  return {state:{set,hol,cats,sts,rows,bars,pend,marks:[]},rows:rows.length,bars:bars.length,undated}}")

# ---------- wiring (end) ----------
a=src.index('const pickFile=document.getElementById(\'pickFile\');\ndocument.getElementById(\'pickBtn\')');b=src.index('</script>',a)
src=src[:a]+'''document.getElementById('pickBtn').onclick=async()=>{if(!await discardOk())return;openPicked(await pickExcel())};
document.getElementById('appendBtn').onclick=()=>appendData();
document.getElementById('newBtn').onclick=()=>newData();
document.getElementById('saveAsBtn').onclick=()=>saveAs();
document.getElementById('openBtn').onclick=()=>document.querySelector('[data-scr="file"]').click();
document.addEventListener('click',e=>{if(e.target.closest('[data-newrow]'))openRow(null,{parent:'',kind:'見出し'})});
document.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='s'){e.preventDefault();save()}});
window.addEventListener('beforeunload',e=>{if(isDirty){e.preventDefault();e.returnValue=''}});
fsNote();mruLoad();info();
fillFilters();head();renderGantt();
'''+src[b:]

# ---------- 12/3 変更: 追加読み込みは「一覧」シートだけ ----------
rep("function readListExcel(buf){","function readListExcel(buf,opt={}){const only=!!opt.listOnly;")
rep("for(const r of sh('項目マスタ')||[]){","for(const r of(only?[]:sh('項目マスタ')||[])){")
rep("const SM=sh('ステータスマスタ');","const SM=only?null:sh('ステータスマスタ');")
rep(":B0.sts;",":(only?clone(S.sts):B0.sts);let stMiss=0;")
rep("const stId=n=>{n=str(n);const x=sts.find(s=>s.name===n||s.id===n);return x?x.id:''};","const stId=n=>{n=str(n);const x=sts.find(s=>s.name===n||s.id===n);if(n&&!x)stMiss++;return x?x.id:''};")
rep("rows:rows.length,bars:bars.length,undated}}","rows:rows.length,bars:bars.length,undated,stMiss}}")
rep("let R;try{R=readListExcel(await pick.file.arrayBuffer())}catch(err){toast(err.message||String(err));return}\n  const P=planAppend(R.state);",
    "let R;try{R=readListExcel(await pick.file.arrayBuffer(),{listOnly:true})}catch(err){toast(err.message||String(err));return}\n  const P=planAppend(R.state);P.stMiss=R.stMiss;")
rep("項目マスタに追加 ${P.newCats.length} 件${P.newCats.length?`：${P.newCats.map(c=>esc(c.name)).join('、')}`:''}</li>",
    "項目マスタにない項目名 ${P.newCats.length} 件${P.newCats.length?`：${P.newCats.map(c=>esc(c.name)).join('、')}（仮の色で項目マスタに追加。色はSC-04で直せます）`:''}</li>")
rep("設定・非稼働日・ステータスマスタは読みません。","読むのは「一覧」シートだけです（項目マスタ・設定・非稼働日・ステータスマスタは読みません）。")
rep("""<tr><td>一覧</td><td>今のデータの最後に足します。スケジュールIDと項目IDは振り直し、親子と先行項目のつながりは保ちます。Statusは名前で照合し、見つからなければ空欄にします。</td></tr>
        <tr><td>項目マスタ</td><td>同じ名前の項目があれば今の項目を使います。なければ追加します（IDが重なるときは新しいIDにします）。</td></tr>
        <tr><td>設定・非稼働日・ステータスマスタ</td><td>読みません。先に開いたExcelのものを使います。</td></tr>""",
"""<tr><td>一覧</td><td>このシートだけを読み、今のデータの最後に足します。スケジュールIDと項目IDは振り直し、親子と先行項目のつながりは保ちます。</td></tr>
        <tr><td>項目・Status</td><td>今の項目マスタ・ステータスマスタと名前で照合します。項目マスタにない項目名は、仮の色で項目マスタに追加します。見つからないStatusは空欄にします。</td></tr>
        <tr><td>ほかのシート</td><td>項目マスタ・設定・非稼働日・ステータスマスタは読みません。先に開いたExcelのものを使います。</td></tr>""")

# ---------- 12/3 変更: 日付未定の項目も読み込んで、画面から日付を入れられる ----------
rep(".robadge{display:none;",".und{margin-left:6px;border:1px dashed var(--ink2);background:var(--panel);color:var(--ink2);border-radius:4px;font-size:11px;line-height:16px;padding:0 5px;cursor:pointer;flex:none;font-weight:400;white-space:nowrap}\n.und:hover{color:var(--accent);border-color:var(--accent)}\n.robadge{display:none;")
rep("const b=id?S.bars.find(x=>x.id===id):{id:null,row:pre.row||'R01',",
    "const und=!!id&&!S.bars.some(x=>x.id===id);const b=id?(S.bars.find(x=>x.id===id)||S.pend.find(x=>x.id===id)):{id:null,row:pre.row||'',")
rep('<input type="date" id="bS" value="${ISO(b.s)}">','<input type="date" id="bS" value="${b.s==null?\'\':ISO(b.s)}">')
rep('<input type="date" id="bE" value="${ISO(b.e)}">','<input type="date" id="bE" value="${b.e==null?\'\':ISO(b.e)}">')
rep('<input type="number" id="bD" min="1" value="${days(b)}">','<input type="number" id="bD" min="1" value="${b.s==null?\'\':days(b)}">')
rep("${id?'項目の編集':'項目の登録'}</h2>\n","${id?'項目の編集':'項目の登録'}</h2>\n   ${und?`<div class=\"note\" style=\"margin:-4px 0 10px;color:var(--accent)\">この項目は日付が決まっていません${b.note?`（${esc(b.note)}）`:''}。開始日と終了日を入れて「更新」すると、ガントに出ます。</div>`:''}\n")
rep("if(!id)S.bars.push(o);cascade(o.id);","if(!id||und){if(und){S.pend=S.pend.filter(x=>x.id!==id);delete o.note}S.bars.push(o)}cascade(o.id);")
rep("S.bars=S.bars.filter(x=>x.id!==id);if(S.ui.sel===id)","S.bars=S.bars.filter(x=>x.id!==id);S.pend.forEach(x=>{if(x.pred===id)x.pred=''});S.pend=S.pend.filter(x=>x.id!==id);if(S.ui.sel===id)")
rep("${esc(r.name)}</span>${warn}","${esc(r.name)}</span>${warn}${(()=>{const n=S.pend.filter(b=>b.row===r.id).length;return n?`<button type=\"button\" class=\"und\" data-und=\"${r.id}\" title=\"日付が決まっていない項目 ${n}個（クリックで日付を入れる）\">未定 ${n}</button>`:''})()}")
rep("if(!c||e.target.dataset.tg)return;","if(!c||e.target.dataset.tg||e.target.closest('[data-und]'))return;")
rep("/* ===== modal: SC-03 スケジュール編集 ===== */",r"""/* ===== 日付未定の項目 ===== */
gw.addEventListener('click',e=>{const u=e.target.closest('[data-und]');if(!u)return;e.stopPropagation();openUnd(u.dataset.und)},true);
function openUnd(rowId){if(roBlock())return;const L=S.pend.filter(b=>b.row===rowId);if(!L.length)return;if(L.length===1){openBar(L[0].id);return}
  const r=S.rows.find(x=>x.id===rowId)||{name:''};
  mroot.innerHTML=`<div class="mask"><div class="modal" role="dialog" aria-modal="true" aria-labelledby="muT"><h2 id="muT">日付未定の項目 ／ ${esc(r.name)}</h2>
   <div class="note" style="margin-bottom:8px">日付を入れたい項目を選んでください。日付を入れて「更新」するとガントに出ます。</div>
   <div class="tbl-wrap"><table class="t"><tr><th>項目</th><th>ラベル</th><th>備考</th></tr>${L.map(b=>{const c=cat(b.cat);return `<tr><td><button type="button" class="chip" data-ub="${b.id}" style="border:0;cursor:pointer;background:${c.color};color:${fg(c)}">${esc(c.name)}</button></td><td><button type="button" class="btn" data-ub="${b.id}" style="border:0;background:none;padding:0;color:var(--accent);text-align:left">${esc(b.label||'（ラベルなし）')}</button></td><td class="note">${esc(b.note||'')}</td></tr>`}).join('')}</table></div>
   <div class="foot"><button type="button" class="btn" id="muClose">閉じる</button></div></div></div>`;
  document.getElementById('muClose').onclick=close;
  mroot.querySelector('table').onclick=e=>{const t=e.target.closest('[data-ub]');if(t)openBar(t.dataset.ub)}}

/* ===== modal: SC-03 スケジュール編集 ===== */""")
rep("const s0=day(r['開始日']),e0=day(r['終了日']);","let s0=day(r['開始日']),e0=day(r['終了日']);if(s0!=null&&e0==null)e0=s0;if(e0!=null&&s0==null)s0=e0;")
rep("日付未定の項目${R.undated}個はガントに出ません","日付未定の項目${R.undated}個は対象名の横に「未定」と出ます")
rep("        <li>日付が決まっていない項目をガントに出すこと。読み込んだ内容はそのまま保存し直します。</li>\n","")

# ---------- 12/3 変更: スケジュール・項目の画面に開始日・終了日 ----------
# 項目画面: 日付は両方空なら「日付未定」で登録できる
rep('<label class="fld"><span class="req">開始日</span><input type="date" id="bS"','<label class="fld"><span>開始日</span><input type="date" id="bS"')
rep('<label class="fld"><span class="req">終了日</span><input type="date" id="bE"','<label class="fld"><span>終了日</span><input type="date" id="bE"')
rep("<small>2つ入れると残りを自動計算。開始日＝終了日（1日）はマイルストン◆</small>","<small>2つ入れると残りを自動計算。開始日＝終了日（1日）はマイルストン◆。開始日・終了日を両方空にすると「日付未定」で登録</small>")
rep("""    if(!$('bS').value||!$('bE').value){err.textContent='開始日と終了日を入れてください。';return}
    const s=D($('bS').value)""","""    if(!$('bS').value&&!$('bE').value){
      if(id&&!und&&S.bars.some(x=>x.pred===id)){err.textContent='この項目を先行にしている項目があるので、日付を空にできません。先にそちらの先行を外してください。';return}
      pushUndo();const o=id?b:{id:newBarId()};Object.assign(o,{row:$('bRow').value,cat:catSel,label:$('bL').value.trim(),pred:'',lag:+$('bLag').value||0});delete o.s;delete o.e;
      if(id&&!und)S.bars=S.bars.filter(x=>x.id!==id);if(!und||!id)S.pend.push(o);if(S.ui.sel===o.id)S.ui.sel='';
      dirty();close();renderGantt();toast('日付未定の項目として'+(id?'更新':'登録')+'しました（対象名の横の「未定」から開けます）');return}
    if(!$('bS').value||!$('bE').value){err.textContent='開始日と終了日は両方入れてください（両方空なら日付未定で登録）。';return}
    const s=D($('bS').value)""")
# スケジュール画面: 追加時は期間＋項目で項目を1つ作る、編集時は期間を表示
rep("""${S.sts.map(s=>`<option value="${s.id}" ${s.id===r.st?'selected':''}>${esc(s.name)}</option>`).join('')}</select></label>
""","""${S.sts.map(s=>`<option value="${s.id}" ${s.id===r.st?'selected':''}>${esc(s.name)}</option>`).join('')}</select></label>
   </div>
   ${(()=>{if(id){const bs=S.bars.filter(b=>ids.includes(b.row));const s0=bs.length?Math.min(...bs.map(b=>b.s)):null,e0=bs.length?Math.max(...bs.map(b=>b.e)):null;
     return `<div class="form" style="grid-template-columns:repeat(auto-fit,minmax(140px,1fr));margin-top:10px"><label class="fld"><span>開始日</span><input type="date" value="${s0==null?'':ISO(s0)}" disabled></label><label class="fld"><span>終了日</span><input type="date" value="${e0==null?'':ISO(e0)}" disabled></label></div><div class="note">中の項目の最初から最後までの期間です（自動）。日付は項目の編集で変えてください。</div>`}
     return `<div class="form" style="grid-template-columns:repeat(auto-fit,minmax(140px,1fr));margin-top:10px"><label class="fld"><span>開始日</span><input type="date" id="rSd"></label><label class="fld"><span>終了日</span><input type="date" id="rEd"></label>
       <label class="fld"><span>項目</span><select id="rC">${S.cats.filter(c=>c.on).map(c=>`<option value="${c.id}">${esc(c.name)}</option>`).join('')}</select></label></div>
       <div class="note">日付を入れると、その期間の項目を1つ一緒に作ります（空なら項目なしで追加）。種別が「通常」のときだけ使えます。</div>`})()}
   <div class="form" style="display:none">
""")
rep("""    const o=id?r:{id:newRowId(),""","""    const sd=!id&&$('rSd').value,ed=!id&&$('rEd').value;
    if(!id&&(sd||ed)){if(!sd||!ed){$('rErr').textContent='開始日と終了日は両方入れてください（両方空なら項目なしで追加）。';return}
      if(ed<sd){$('rErr').textContent='終了日が開始日より前になっています。';return}
      if($('rK').value!=='通常'){$('rErr').textContent='「見出し」「項」には項目を置けません。日付を空にするか、種別を「通常」にしてください。';return}}
    pushUndo();
    const o=id?r:{id:newRowId(),""")
rep("if(!id)S.rows.push(o);if(o.parent)S.ui.collapsed.delete(o.parent);",
    "if(!id)S.rows.push(o);if(!id&&sd&&ed){const nb={id:newBarId(),row:o.id,cat:$('rC').value,s:D(sd),e:D(ed),label:'',pred:'',lag:1};S.bars.push(nb)}if(o.parent)S.ui.collapsed.delete(o.parent);")

rep("（α版ではガントに出ませんが、保存すると残ります）","（対象名の横の「未定」から日付を入れられます）")

rep("async function newData(){if(!await discardOk())return;",
    "async function newData(){if((CUR.name||S.rows.length)&&!await ask('開いているガントチャートは保存されません。<br>新規作成しますか？','はい','いいえ'))return;")

# ---------- 12/3 変更: 右上の「ファイル」「保存」を削除（保存はSC-06とCtrl+S） ----------
rep('<button type="button" id="openBtn" title="起動・ファイル画面へ">ファイル</button>\n','')
rep('\n      <button type="button" class="primary" id="saveBtn" title="開いているExcelに上書き保存（Ctrl+S）">保存</button>','')
rep('<button type="button" class="btn" id="saveAsBtn">名前を付けて保存</button>','<button type="button" class="btn" id="saveBtn" title="開いているExcelに上書き保存（Ctrl+S）">上書き保存</button>\n        <button type="button" class="btn" id="saveAsBtn">名前を付けて保存</button>')
rep("document.getElementById('openBtn').onclick=()=>document.querySelector('[data-scr=\"file\"]').click();\n",'')

# ---------- 12/3 変更: SC-05から表示開始の2項目を削除（ガントの「表示開始」で設定） ----------
rep('        <label class="fld"><span class="req">表示開始（開始日から何日後）</span><input type="number" id="sOffset" min="0"><small>日数か右の日付のどちらかを入れる</small></label>\n        <label class="fld"><span class="req">表示開始（日付で指定）</span><input type="date" id="sOffsetDate"><small id="sOffsetHint"></small></label>\n','')
rep('現行Excelの I1（開始日）・I3（スケール）・I2（表示開始）に当たる設定です。変更するとガントがすぐ描き直されます。','現行Excelの I1（開始日）・I3（スケール）に当たる設定です。変更するとガントがすぐ描き直されます。表示開始はガントチャートの「表示開始」で変えます。')
rep("$('sOffset').value=s.offset;","")
rep("function hint(){const s=S.set;document.getElementById('sOffsetDate').value=ISO(D(s.pstart)+(+s.offset));document.getElementById('sOffsetHint').textContent=`開始日から ${s.offset} 日後（現行I2の週数なら ${Math.round(s.offset/7)+1} 相当）`}","function hint(){}")
rep("document.getElementById('sOffsetDate').addEventListener('change',e=>{if(!e.target.value)return;S.set.offset=Math.max(0,D(e.target.value)-D(S.set.pstart));document.getElementById('sOffset').value=S.set.offset;dirty();hint()});\n","")
rep("['sOffset','offset'],","")

# ---------- 12/3 追加: ガントを画像（PNG）で出力 ----------
rep('<button type="button" data-th="dark">ダーク</button></span><span class="vsep"></span>',
    '<button type="button" data-th="dark">ダーク</button></span><span class="vsep"></span><button type="button" class="btn" id="imgBtn" title="今の表示（階層・開閉・絞り込み）のままPNG画像にします。PowerPointに貼り付けられます">画像で出力</button><span class="vsep"></span>')
rep("let maxN=Math.max(...S.bars.map(b=>b.e),...S.marks.map(m=>D(m.end||m.start)),TODAY)+31;",
    "let maxN=Math.max(...S.bars.map(b=>b.e),...S.marks.map(m=>D(m.end||m.start)),TODAY)+31;if(EXP){left=EXP.start;maxN=EXP.end}")
rep("const cols=Math.max(12,my*12+mm-1-li+1);","const cols=Math.max(EXP?1:12,my*12+mm-1-li+1);")
rep("const cols=Math.max(Math.ceil((maxN-left)/sc)+1,Math.ceil(900/W));","const cols=EXP?Math.max(1,Math.ceil((maxN-left+1)/sc)):Math.max(Math.ceil((maxN-left)/sc)+1,Math.ceil(900/W));")
rep("const rows=visibleRows();let html=headerHTML()","let rows=visibleRows();if(EXP&&EXP.rows)rows=rows.slice(EXP.rows[0],EXP.rows[1]);let html=headerHTML()")
rep("/* ===== 日付未定の項目 ===== */",r"""/* ===== 画像で出力 ===== */
let EXP=null;
function openImg(){const st=D(S.set.pstart)+(+S.set.offset);const[y,m]=YMD(st);const en=D(`${m+6>12?y+1:y}-${String((m+5)%12+1).padStart(2,'0')}-01`)-1;
  const nRows=visibleRows().length;
  mroot.innerHTML=`<div class="mask"><div class="modal" role="dialog" aria-modal="true" aria-labelledby="miT" style="max-width:560px"><h2 id="miT">画像で出力</h2>
   <div class="note" style="margin-bottom:10px">今のガントの表示（階層・開いた／閉じた行・絞り込み・スケール）のまま、PNG画像にします。今は ${nRows} 行が表示されています。ステコミ用なら、先に「Lv2 項」などで行を絞ると見やすくなります。</div>
   <div class="form" style="grid-template-columns:1fr 1fr"><label class="fld"><span>期間（開始）</span><input type="date" id="iS" value="${ISO(st)}"></label><label class="fld"><span>期間（終了）</span><input type="date" id="iE" value="${ISO(en)}"></label></div>
   <div class="fld" style="margin-top:10px"><span>分け方</span><label style="display:block;font-weight:400"><input type="radio" name="iSplit" value="0" checked> 1枚にまとめる</label>
     <label style="display:block;font-weight:400"><input type="radio" name="iSplit" value="1"> <input type="number" id="iN" value="25" min="5" max="200" style="width:64px"> 行ごとに分ける（日付の見出しは毎枚に付く）</label></div>
   <label style="display:block;margin-top:8px"><input type="checkbox" id="iTitle" checked> 上にプロジェクト名・期間・項目の色の説明を付ける</label>
   <label style="display:block;margin-top:4px"><input type="checkbox" id="iLight" checked> ダークモードでもライトの色で出す</label>
   <div class="err" id="iErr" role="alert"></div>
   <div class="foot"><button type="button" class="btn" id="iCancel">キャンセル</button><button type="button" class="btn" id="iCopy" title="1枚にまとめるときだけ使えます">コピー（そのまま貼り付け）</button><button type="button" class="btn primary" id="iSave">PNGを保存</button></div></div></div>`;
  const $=x=>document.getElementById(x);$('iCancel').onclick=close;
  const go=async mode=>{const s=$('iS').value,e=$('iE').value;if(!s||!e){$('iErr').textContent='期間の開始と終了を入れてください。';return}
    if(D(e)<D(s)){$('iErr').textContent='終了が開始より前になっています。';return}
    const split=document.querySelector('[name=iSplit]:checked').value==='1';const N=Math.max(5,+$('iN').value||25);
    if(mode==='copy'&&split){$('iErr').textContent='コピーは「1枚にまとめる」のときだけ使えます。';return}
    const opt={start:D(s),end:D(e),N:split?N:0,title:$('iTitle').checked,light:$('iLight').checked};close();
    try{await exportImages(opt,mode)}catch(err){EXP=null;renderGantt();toast('画像にできませんでした（'+(err&&err.message||err)+'）')}};
  $('iSave').onclick=()=>go('save');$('iCopy').onclick=()=>go('copy')}
async function exportImages(o,mode){
  const root=document.documentElement,oldTheme=root.getAttribute('data-theme');if(o.light)root.setAttribute('data-theme','light');
  const oldSel=S.ui.sel;S.ui.sel='';const total=visibleRows().length;const pages=o.N?Math.max(1,Math.ceil(total/o.N)):1;const out=[];
  toast('画像を作っています…');
  try{for(let i=0;i<pages;i++){EXP={start:o.start,end:o.end,rows:o.N?[i*o.N,(i+1)*o.N]:null};renderGantt();
      const gin=document.getElementById('gin');const cs=getComputedStyle(root);const w=gin.scrollWidth,h=gin.scrollHeight;
      let pr=2;while(pr>1&&(w*pr>16000||h*pr>16000||w*h*pr*pr>120e6))pr-=.5;
      const cv=await htmlToImage.toCanvas(gin,{pixelRatio:pr,backgroundColor:cs.getPropertyValue('--panel').trim()||'#fff',width:w,height:h,skipFonts:true,cacheBust:false});
      out.push(o.title?addTitle(cv,pr,cs,o,pages>1?`${i+1}／${pages}`:''):cv)}}
  finally{EXP=null;S.ui.sel=oldSel;if(o.light){oldTheme==null?root.removeAttribute('data-theme'):root.setAttribute('data-theme',oldTheme)}renderGantt()}
  const blobs=await Promise.all(out.map(c=>new Promise(r=>c.toBlob(r,'image/png'))));
  if(mode==='copy'){try{await navigator.clipboard.write([new ClipboardItem({'image/png':blobs[0]})]);toast('画像をコピーしました。PowerPointで Ctrl+V で貼り付けられます');return}
    catch(e){toast('このブラウザではコピーできなかったので、PNGを保存します')}}
  const nm=(S.set.name||'ガント').replace(/[\\\/:*?"<>|]/g,'_'),d=new Date(),ymd=`${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
  for(let i=0;i<blobs.length;i++){const url=URL.createObjectURL(blobs[i]);const a=document.createElement('a');a.href=url;a.download=`${nm}_ガント_${ymd}${blobs.length>1?`_${i+1}`:''}.png`;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),4000);if(blobs.length>1)await new Promise(r=>setTimeout(r,300))}
  toast(blobs.length>1?`PNGを${blobs.length}枚保存しました（ブラウザが「複数のファイルのダウンロード」を確認したら許可してください）`:'PNGを保存しました')}
function addTitle(cv,pr,cs,o,page){const H=Math.round(64*pr),c=document.createElement('canvas');c.width=cv.width;c.height=cv.height+H;const x=c.getContext('2d');
  const v=k=>cs.getPropertyValue(k).trim();x.fillStyle=v('--panel')||'#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(cv,0,H);
  const F='"BIZ UDPGothic","Yu Gothic UI","Meiryo",sans-serif';x.textBaseline='middle';x.fillStyle=v('--ink')||'#18212f';
  x.font=`700 ${18*pr}px ${F}`;x.fillText(`${S.set.name||''}${S.set.sub?'　'+S.set.sub:''}`,12*pr,20*pr);
  x.fillStyle=v('--ink2')||'#5a6475';x.font=`${12*pr}px ${F}`;const d=new Date();
  x.fillText(`期間 ${ISO(o.start).replace(/-/g,'/')} 〜 ${ISO(o.end).replace(/-/g,'/')}　　${d.getFullYear()}/${d.getMonth()+1}/${d.getDate()} 時点${page?'　　'+page:''}`,12*pr,46*pr);
  let lx=c.width-12*pr;const cats=S.cats.filter(k=>k.legend&&k.on).slice().reverse();x.font=`${11.5*pr}px ${F}`;
  for(const k of cats){const tw=x.measureText(k.name).width+12*pr;lx-=tw;if(lx<c.width*0.45)break;x.fillStyle=k.color;x.fillRect(lx,12*pr,tw,18*pr);x.fillStyle=fg(k);x.fillText(k.name,lx+6*pr,21*pr);lx-=6*pr}
  return c}
document.getElementById('imgBtn').onclick=openImg;

/* ===== 日付未定の項目 ===== */""")

# ---------- 画像出力: 期間外のはみ出しを切る ----------
rep(".tr{position:relative;flex:none}",".tr{position:relative;flex:none}\n.gin.exp .tr,.gin.exp .ov{overflow:hidden}.gin.exp .row{overflow:hidden}")
rep("renderGantt();\n      const gin=document.getElementById('gin');const cs=getComputedStyle(root);const w=gin.scrollWidth,h=gin.scrollHeight;",
    "const gin=document.getElementById('gin');gin.classList.add('exp');renderGantt();\n      const cs=getComputedStyle(root);const w=LT+G.total,h=gin.scrollHeight;")
rep("finally{EXP=null;S.ui.sel=oldSel;","finally{EXP=null;S.ui.sel=oldSel;document.getElementById('gin').classList.remove('exp');")

# ---------- 12/3 変更: 操作方法を別タブに（SC-06の追加ルール・α版の制限も移す） ----------
HELP=re.search(r'\n    <div class="note">操作: .*?</div>',src).group(0)
src=src.replace(HELP,'',1)
i=src.index('      <h3>追加する（追加読み込み）のルール</h3>');j=src.index('</ul>\n',i)+len('</ul>\n')
MOVED=src[i:j];src=src[:i]+src[j:]
rep('<button type="button" role="tab" data-scr="file" aria-selected="true"><span class="sc">SC-06</span>起動・ファイル</button>',
    '<button type="button" role="tab" data-scr="file" aria-selected="true"><span class="sc">SC-06</span>起動・ファイル</button>\n    <button type="button" role="tab" data-scr="help" aria-selected="false">操作方法</button>')
rep("['gantt','cats','settings','file']","['gantt','cats','settings','file','help']")
HELPHTML=open(SP+'help.html',encoding='utf-8').read().replace('<!--MOVED-->',MOVED)
rep('  <!-- SC-06 -->',HELPHTML+'\n  <!-- SC-06 -->')
rep(".robadge{display:none;",".help ul{margin:6px 0 4px;padding-left:20px;line-height:1.9}.help h3{margin-top:16px}\n.robadge{display:none;")

# ---------- 12/3 変更: 対象名クリックで行をハイライト ----------
rep(".b.sel{outline:2px solid var(--ink);outline-offset:1px;z-index:2}",".b.sel{outline:2px solid var(--ink);outline-offset:1px;z-index:2}\n.row.rsel>.lc,.row.rsel>.tr{background:var(--accent-soft)!important}.row.rsel{box-shadow:inset 0 2px 0 var(--accent),inset 0 -2px 0 var(--accent);z-index:3}.row.rsel .c-name .tx{color:var(--accent)}")
rep('<div class="row ${kindCls}" data-row="${r.id}"','<div class="row ${kindCls}${S.ui.rsel===r.id?\' rsel\':\'\'}" data-row="${r.id}"')
rep("  const am=t.closest('[data-addmenu]');if(am){showAddMenu(am.dataset.addmenu,am);return}\n",
    "  const am=t.closest('[data-addmenu]');if(am){showAddMenu(am.dataset.addmenu,am);return}\n  const nm=t.closest('[data-edit-row]');if(nm){const id=nm.dataset.editRow;S.ui.rsel=S.ui.rsel===id?'':id;document.querySelectorAll('.row.rsel').forEach(x=>x.classList.remove('rsel'));if(S.ui.rsel)nm.closest('.row').classList.add('rsel');return}\n")

# ---------- 12/3 不具合: 日付なしで作ったスケジュールの開始日・終了日が編集できない ----------
rep("""   ${(()=>{if(id){const bs=S.bars.filter(b=>ids.includes(b.row));""","""   ${(()=>{const own=id?S.bars.filter(b=>b.row===id):[];const one=own[0];
     if(id&&r.kind==='通常'&&!hasKids(id)&&own.length<=1)return `<div class="form" style="grid-template-columns:repeat(auto-fit,minmax(140px,1fr));margin-top:10px"><label class="fld"><span>開始日</span><input type="date" id="rSd" value="${one?ISO(one.s):''}"></label><label class="fld"><span>終了日</span><input type="date" id="rEd" value="${one?ISO(one.e):''}"></label>
       <label class="fld"><span>項目</span><select id="rC">${S.cats.filter(c=>c.on||(one&&c.id===one.cat)).map(c=>`<option value="${c.id}" ${one&&c.id===one.cat?'selected':''}>${esc(c.name)}</option>`).join('')}</select></label></div>
       <div class="note">${one?'このスケジュールの項目（1つ）の期間と項目を変えます。先行項目に連動している項目もあとから動きます。':'日付を入れると、その期間の項目を1つ作ります。'}</div>`;
     if(id){const bs=S.bars.filter(b=>ids.includes(b.row));""")
rep("<div class=\"note\">中の項目の最初から最後までの期間です（自動）。日付は項目の編集で変えてください。</div>",
    "<div class=\"note\">中の項目${S.bars.filter(b=>ids.includes(b.row)).length}個の、最初から最後までの期間です（自動）。項目が2つ以上あるときは、日付は項目の編集で変えてください。</div>")
rep("const sd=!id&&$('rSd').value,ed=!id&&$('rEd').value;\n    if(!id&&(sd||ed)){",
    "const sd=$('rSd')?$('rSd').value:'',ed=$('rEd')?$('rEd').value:'';const own1=id?S.bars.find(b=>b.row===id):null;\n    if(id&&own1&&!sd&&!ed){$('rErr').textContent='日付を空にはできません。項目を日付未定にするときは、項目の編集で日付を消してください。';return}\n    if(sd||ed){")
rep("if(!id&&sd&&ed){const nb={id:newBarId(),row:o.id,cat:$('rC').value,s:D(sd),e:D(ed),label:'',pred:'',lag:1};S.bars.push(nb)}",
    "if(sd&&ed){if(own1){own1.s=D(sd);own1.e=D(ed);own1.cat=$('rC').value;cascade(own1.id)}else S.bars.push({id:newBarId(),row:o.id,cat:$('rC').value,s:D(sd),e:D(ed),label:'',pred:'',lag:1})}")

# ---------- 12/5 追加: 複数のスケジュールを選んで、まとめて「親を変更」 ----------
rep("ui:{scr:'file',collapsed:new Set(),compact:false,sel:''","ui:{scr:'file',collapsed:new Set(),compact:false,sel:'',msel:new Set(),manc:''")
rep("${S.ui.rsel===r.id?' rsel':''}","${S.ui.msel.has(r.id)?' rsel':''}")
rep("const nm=t.closest('[data-edit-row]');if(nm){const id=nm.dataset.editRow;S.ui.rsel=S.ui.rsel===id?'':id;document.querySelectorAll('.row.rsel').forEach(x=>x.classList.remove('rsel'));if(S.ui.rsel)nm.closest('.row').classList.add('rsel');return}",
    "const nm=t.closest('[data-edit-row]');if(nm){rowSelect(nm.dataset.editRow,e);return}")
rep('<button type="button" class="btn" id="imgBtn"','<button type="button" class="btn" id="mvBtn" disabled title="対象名を Ctrl+クリック（Shift+クリックで範囲）で複数選んでから押します">親を変更</button><span class="vsep"></span><button type="button" class="btn" id="imgBtn"')
rep("<button type=\"button\" role=\"menuitem\" data-act=\"editrow\">スケジュールの編集<span class=\"k\">ダブルクリック</span></button>`;",
    "<button type=\"button\" role=\"menuitem\" data-act=\"editrow\">スケジュールの編集<span class=\"k\">ダブルクリック</span></button><button type=\"button\" role=\"menuitem\" data-act=\"reparent\">${S.ui.msel.size>1&&S.ui.msel.has(rid)?`選択中の${S.ui.msel.size}件の親を変更`:'親を変更'}</button>`;")
rep("if(a.dataset.act==='editrow'){openRow(rid);","if(a.dataset.act==='reparent'){if(!S.ui.msel.has(rid))S.ui.msel=new Set([rid]);hideCtx();openReparent();return}if(a.dataset.act==='editrow'){openRow(rid);")
rep("/* ===== 日付未定の項目 ===== */",r"""/* ===== 複数選択と「親を変更」 ===== */
function rowSelect(id,e){const m=S.ui.msel;
  if(e.shiftKey&&S.ui.manc){const v=visibleRows().map(r=>r.id);let a=v.indexOf(S.ui.manc),b=v.indexOf(id);if(a>=0&&b>=0){if(a>b)[a,b]=[b,a];if(!(e.ctrlKey||e.metaKey))m.clear();v.slice(a,b+1).forEach(x=>m.add(x))}}
  else if(e.ctrlKey||e.metaKey){m.has(id)?m.delete(id):m.add(id);S.ui.manc=id}
  else{const only=m.size===1&&m.has(id);m.clear();if(!only)m.add(id);S.ui.manc=id}
  paintSel()}
function paintSel(){const m=S.ui.msel;for(const id of[...m])if(!S.rows.some(r=>r.id===id))m.delete(id);
  document.querySelectorAll('.gwrap .row').forEach(x=>x.classList.toggle('rsel',m.has(x.dataset.row)));
  const b=document.getElementById('mvBtn');b.disabled=!m.size;b.textContent=m.size?`親を変更（${m.size}件）`:'親を変更'}
function topSel(){const m=S.ui.msel;const order=[];const walk=p=>kids(p).forEach(r=>{order.push(r.id);walk(r.id)});walk('');
  return order.filter(id=>m.has(id)&&!(()=>{let p=(S.rows.find(r=>r.id===id)||{}).parent;while(p){if(m.has(p))return true;p=(S.rows.find(r=>r.id===p)||{}).parent}return false})()).map(id=>S.rows.find(r=>r.id===id))}
function reparentErr(s,P){if(P&&(P.id===s.id||desc(s.id).some(x=>x.id===P.id)))return'自分の配下には移せません';
  if(s.kind==='見出し'&&P)return'見出しは最上位にしか置けません';if(s.kind==='項'&&(!P||P.kind!=='見出し'))return'項は見出しの直下にしか置けません';
  if(P&&P.kind==='通常'&&S.bars.some(b=>b.row===P.id))return'項目を持つスケジュールの中には入れられません';return''}
function openReparent(){if(roBlock())return;const L=topSel();if(!L.length){toast('対象名をクリックして、親を変えたいスケジュールを選んでください');return}
  const bad=new Set(L.flatMap(s=>[s.id,...desc(s.id).map(x=>x.id)]));const order=[];const walk=p=>kids(p).forEach(r=>{order.push(r);walk(r.id)});walk('');
  const opts=order.filter(r=>!bad.has(r.id)&&!(r.kind==='通常'&&S.bars.some(b=>b.row===r.id)));
  const nm=r=>`${r.vendor?esc(r.vendor)+' ／ ':''}${esc(r.name)}`;
  mroot.innerHTML=`<div class="mask"><div class="modal" role="dialog" aria-modal="true" aria-labelledby="mpT" style="max-width:600px"><h2 id="mpT">親を変更（${L.length}件）</h2>
   <div class="note" style="margin-bottom:6px">選んだスケジュールを、新しい親の中の最後にまとめて移します。配下のスケジュールと項目も一緒に移ります。</div>
   <div class="tbl-wrap" style="max-height:150px;overflow:auto;margin-bottom:10px"><table class="t">${L.map(r=>`<tr><td>${'　'.repeat(depth(r))}${nm(r)}</td><td class="note">${r.kind}${hasKids(r.id)?`・配下${desc(r.id).length}件`:''}</td></tr>`).join('')}</table></div>
   <label class="fld"><span class="req">新しい親スケジュール</span><select id="mpP"><option value="">（最上位）</option>${opts.map(p=>`<option value="${p.id}">${'　'.repeat(depth(p))}${p.kind!=='通常'?`［${p.kind}］`:''}${nm(p)}</option>`).join('')}</select><small>項目を持つスケジュールは、親にできないので出していません</small></label>
   <div class="warnbox" id="mpW"></div><div class="err" id="mpErr" role="alert"></div>
   <div class="foot"><button type="button" class="btn" id="mpNo">キャンセル</button><button type="button" class="btn primary" id="mpOk">移す</button></div></div></div>`;
  const $=x=>document.getElementById(x);
  const chk=()=>{const P=$('mpP').value?S.rows.find(r=>r.id===$('mpP').value):null;const ng=L.map(s=>[s,reparentErr(s,P)]).filter(x=>x[1]);
    $('mpW').innerHTML=ng.length?`⚠ ${ng.length}件は移せません（${[...new Set(ng.map(x=>x[1]))].join('、')}）：${ng.map(x=>nm(x[0])).join('、')}`:'';$('mpOk').disabled=ng.length===L.length;
    $('mpOk').textContent=ng.length&&ng.length<L.length?`移せる${L.length-ng.length}件を移す`:'移す';return{P,ok:L.filter(s=>!ng.some(x=>x[0]===s))}};
  $('mpP').onchange=chk;chk();$('mpNo').onclick=close;
  $('mpOk').onclick=()=>{const{P,ok}=chk();if(!ok.length)return;pushUndo();const pid=P?P.id:'';let o=Math.max(0,...kids(pid).filter(r=>!ok.includes(r)).map(r=>r.order));
    ok.forEach(s=>{s.parent=pid;s.order=(o+=10)});['',...new Set(S.rows.map(r=>r.parent))].forEach(p=>kids(p).forEach((r,i)=>r.order=(i+1)*10));
    if(pid){let p=pid;while(p){S.ui.collapsed.delete(p);p=(S.rows.find(r=>r.id===p)||{}).parent}}
    close();dirty();renderGantt();toast(`${ok.length}件の親を「${P?P.name:'最上位'}」に変えました`,true)};
  $('mpP').focus()}
document.getElementById('mvBtn').onclick=openReparent;
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&!mroot.innerHTML&&S.ui.msel.size&&S.ui.scr==='gantt'){S.ui.msel.clear();paintSel()}});

/* ===== 日付未定の項目 ===== */""")
rep("  renderLegend();}","  renderLegend();if(typeof paintSel==='function')paintSel()}")
rep("<li>対象名を上下にドラッグ：並べ替え（配下のスケジュールも一緒に動く）</li>","<li>対象名をクリック：その行をハイライト。Ctrl+クリックで複数選択、Shift+クリックで範囲選択、Esc で選択解除</li><li>親を変更：複数選んでから、ガント上部の「親を変更」か対象名の右クリックメニュー。配下ごとまとめて新しい親の最後に移ります（元に戻せます）</li><li>対象名を上下にドラッグ：並べ替え（配下のスケジュールも一緒に動く）</li>")

# ---------- 12/5 決定: 階層は 見出し→項→通常 の3段だけ ----------
rep("function rowPlan(src,tgt,where){",r"""const KIND_PARENT={'見出し':'','項':'見出し','通常':'項'};
const kindFor=pid=>{const P=pid?S.rows.find(r=>r.id===pid):null;return!P?'見出し':P.kind==='見出し'?'項':'通常'};
function kindErr(kind,P){if(kind==='見出し')return P?'見出しは最上位にしか置けません':'';
  if(kind==='項')return P&&P.kind==='見出し'?'':'項は見出しの直下にしか置けません';
  if(!P||P.kind!=='項')return'通常のスケジュールは項の直下にしか置けません';return''}
function rowPlan(src,tgt,where){""")
rep("""  if(s.kind==='見出し'&&P)return{err:'見出しは最上位にしか置けません'};
  if(s.kind==='項'&&(!P||P.kind!=='見出し'))return{err:'項は見出しの直下にしか置けません'};
  if(P&&P.kind==='通常'&&S.bars.some(b=>b.row===P.id))return{err:'項目を持つスケジュールの中には入れられません'};""",
"""  {const k=kindErr(s.kind,P);if(k)return{err:k}}""")
rep("""  if(s.kind==='見出し'&&P)return'見出しは最上位にしか置けません';if(s.kind==='項'&&(!P||P.kind!=='見出し'))return'項は見出しの直下にしか置けません';
  if(P&&P.kind==='通常'&&S.bars.some(b=>b.row===P.id))return'項目を持つスケジュールの中には入れられません';return''}""",
"""  return kindErr(s.kind,P)}""")
rep("const opts=order.filter(r=>!bad.has(r.id)&&!(r.kind==='通常'&&S.bars.some(b=>b.row===r.id)));","const opts=order.filter(r=>!bad.has(r.id)&&r.kind!=='通常');")
rep("<small>項目を持つスケジュールは、親にできないので出していません</small>","<small>親にできるのは見出しと項だけです（見出し→項→通常の3段）</small>")
rep("if($('rK').value==='見出し'&&$('rP').value){$('rErr').textContent='「見出し」は最上位にだけ置けます。親スケジュールを「（最上位）」にしてください。';return}",
    "{const P=$('rP').value?S.rows.find(x=>x.id===$('rP').value):null;const k=kindErr($('rK').value,P);const was=id&&r.parent===$('rP').value&&r.kind===$('rK').value;if(k&&!was){$('rErr').textContent=k+'。親スケジュールか種別を直してください。';return}\n      if(id&&$('rK').value!==r.kind&&kids(id).some(c=>kindErr(c.kind,{kind:$('rK').value}))){$('rErr').textContent='配下のスケジュールの種別と合わなくなるので、種別は変えられません。';return}}")
rep("const parents=S.rows.filter(x=>x.id!==r.id&&!(r.id&&desc(r.id).some(d=>d.id===x.id)));","const parents=S.rows.filter(x=>x.id!==r.id&&!(r.id&&desc(r.id).some(d=>d.id===x.id))&&(x.kind!=='通常'||x.id===r.parent));")
rep("kind:pre.kind||'通常',","kind:pre.kind||kindFor(pre.parent??''),")
rep("st:pre.kind==='見出し'?'':(S.sts[0]||{}).id||''","st:(pre.kind||kindFor(pre.parent??''))==='通常'?(S.sts[0]||{}).id||'':''")
rep("  $('rN').focus()}","  if(!id)$('rP').addEventListener('change',()=>{$('rK').value=kindFor($('rP').value)});\n  $('rN').focus()}")
rep("<li>親を変更：","<li>階層は「見出し（最上位）→ 項（見出しの直下）→ 通常（項の直下）」の3段です。並べ替え・編集・親を変更はこのルールに合う場所にだけできます</li><li>親を変更：")

# ---------- 12/5 不具合: 項目マスタの色を選ぶと色選択が消える（入力のたびに表を描き直していた） ----------
rep("  if(e.target.type!=='text'){renderCats()}else{tr.querySelector('.chip').textContent=c.name}});",
    "  const ch=tr.querySelector('.chip');if(e.target.type==='color'){ch.style.background=c.color;ch.style.color=fg(c);const m=e.target.nextElementSibling;if(m)m.textContent=c.color;if(S.ui.scr==='gantt')renderGantt();return}\n  if(e.target.type==='checkbox'){ch.style.opacity=c.on?1:.45;return}ch.textContent=c.name});")
rep("s[e.target.dataset.sk]=e.target.value;dirty();if(e.target.type==='color')renderCats()});",
    "s[e.target.dataset.sk]=e.target.value;dirty();if(e.target.type==='color'){const d=e.target.parentElement.querySelector('.dot');if(d)d.style.background=s.color}});")

# ---------- 12/5 変更: 「追加する」を「スケジュールの追加」と「項目マスタの追加」に分ける ----------
rep('<button type="button" class="btn" id="appendBtn" title="別のExcelの一覧を今のデータに足します">追加する</button>',
    '<button type="button" class="btn" id="appendBtn" title="別のExcelの「一覧」シートのスケジュールと項目を、今のデータに足します">スケジュールの追加</button>\n        <button type="button" class="btn" id="appendCatBtn" title="別のExcelの「項目マスタ」シートから、まだない項目を足します">項目マスタの追加</button>')
rep("document.getElementById('appendBtn').onclick=()=>appendData();",r"""document.getElementById('appendBtn').onclick=()=>appendData();
async function appendCats(){if(roBlock())return;
  const pick=await pickExcel();if(!pick)return;
  let rows;try{const wb=XLSX.read(await pick.file.arrayBuffer(),{type:'array'});const ws=wb.Sheets['項目マスタ'];if(!ws)throw new Error('「項目マスタ」シートがありません');rows=XLSX.utils.sheet_to_json(ws,{defval:''})}
  catch(err){toast(err.message||String(err));return}
  const str=v=>String(v??'').trim();const ids=new Set(S.cats.map(c=>c.id));const add=[],same=[];let n=S.cats.length+1;
  for(const r of rows){const name=str(r['項目']);if(!name)continue;if(S.cats.some(c=>c.name===name)||add.some(c=>c.name===name)){same.push(name);continue}
    let col=str(r['色']||r['色（近似）']);if(!/^#?[0-9a-f]{6}$/i.test(col))col='#4472c4';if(!col.startsWith('#'))col='#'+col;
    let id=str(r['項目ID']);if(!id||ids.has(id)){do{id='C'+String(n++).padStart(2,'0')}while(ids.has(id))}ids.add(id);
    add.push({id,name,color:col.toLowerCase(),legend:str(r['凡例に出す'])===''?0:1,on:str(r['有効'])===''?0:1})}
  if(!add.length){toast(`追加する項目はありませんでした（同じ名前の項目がすでに${same.length}件あります）`);return}
  const ok=await ask(`<b>${esc(pick.file.name)}</b> の「項目マスタ」から、項目を ${add.length} 件追加します。
    <div style="display:flex;flex-wrap:wrap;gap:6px;margin:8px 0">${add.map(c=>`<span class="chip" style="background:${c.color};color:${fg(c)}">${esc(c.name)}</span>`).join('')}</div>
    <span class="note">同じ名前の項目 ${same.length} 件は、今の色のまま使うので読みません。読むのは「項目マスタ」シートだけです。</span>`,'追加する');
  if(!ok)return;pushUndo();S.cats.push(...add);dirty();fillFilters();if(S.ui.scr==='cats')renderCats();renderGantt();toast(`項目マスタに ${add.length} 件追加しました`,true)}
document.getElementById('appendCatBtn').onclick=()=>appendCats();""")
rep('<h3>追加する（追加読み込み）のルール</h3>','<h3>「スケジュールの追加」のルール</h3>')
rep("<tr><td>保存先</td><td>変わりません。最初に開いたExcelに保存します。</td></tr>","<tr><td>保存先</td><td>変わりません。最初に開いたExcelに保存します。</td></tr>\n        <tr><td>「項目マスタの追加」</td><td>別のExcelの「項目マスタ」シートだけを読み、今の項目マスタにない名前の項目を足します。同じ名前の項目は今の色のまま使います。IDが重なるときは新しいIDにします。</td></tr>")
rep("<li>「起動・ファイル」で、開く・追加する・新規作成","<li>「起動・ファイル」で、開く・スケジュールの追加・項目マスタの追加・新規作成")

# ---------- 12/5 変更: 「Excelを選ぶ」→「Excelを開く」、最近使ったExcel（履歴）を削除 ----------
src=src.replace('Excelを選ぶ（開く）','Excelを開く')
i=src.index('      <h3>最近使ったExcel');j=src.index('</div>\n',src.index('履歴はこのPCのブラウザだけに記録します',i))+len('</div>\n');src=src[:i]+src[j:]
i=src.index('async function mruLoad()');j=src.index('/* ===== 確認ダイアログ ===== */')
src=src[:i]+"""async function mruLoad(){try{indexedDB.deleteDatabase('gantt-alpha')}catch(e){}}
async function mruAdd(){}
function nowStr(){const d=new Date();const z=n=>String(n).padStart(2,'0');return `${d.getFullYear()}-${z(d.getMonth()+1)}-${z(d.getDate())} ${z(d.getHours())}:${z(d.getMinutes())}`}

"""+src[j:]

# ---------- 12/5 変更: 右クリックの「親を変更」を削除（上部ボタンだけ） ----------
rep("<button type=\"button\" role=\"menuitem\" data-act=\"reparent\">${S.ui.msel.size>1&&S.ui.msel.has(rid)?`選択中の${S.ui.msel.size}件の親を変更`:'親を変更'}</button>","")
rep("if(a.dataset.act==='reparent'){if(!S.ui.msel.has(rid))S.ui.msel=new Set([rid]);hideCtx();openReparent();return}","")
rep("ガント上部の「親を変更」か対象名の右クリックメニュー。","ガント上部の「親を変更」ボタン。")

# ---------- 12/5 追加: ＋メニューに「このスケジュールを複製（下に）」 ----------
rep("このスケジュールに項目を追加<span class=\"k\">SC-02</span></button>`;",
    "このスケジュールに項目を追加<span class=\"k\">SC-02</span></button><hr><button type=\"button\" role=\"menuitem\" data-act=\"duprow\">このスケジュールを複製（下に）</button>`;")
rep("a.dataset.act==='addrow'||a.dataset.act==='addbar'){const rid=ctx.dataset.row;hideCtx();",
    "a.dataset.act==='addrow'||a.dataset.act==='addbar'||a.dataset.act==='duprow'){const rid=ctx.dataset.row;hideCtx();if(a.dataset.act==='duprow'){dupRow(rid);return}")
rep("/* ===== 日付未定の項目 ===== */",r"""/* ===== スケジュールの複製 ===== */
function dupRow(rid){if(roBlock())return;const src=S.rows.find(r=>r.id===rid);if(!src)return;
  pushUndo();const all=[src,...desc(rid)];const map={},taken=new Set();all.forEach(r=>{const id=newRowId(taken);taken.add(id);map[r.id]=id});
  const sib=kids(src.parent);const i=sib.indexOf(src);sib.forEach((r,k)=>r.order=(k+1)*10+(k>i?10:0));
  const rows=all.map(r=>({...r,id:map[r.id],parent:r===src?r.parent:map[r.parent],order:r===src?src.order+10:r.order}));
  const ids=new Set(all.map(r=>r.id));const bmap={};const cp=[...S.bars,...S.pend].filter(b=>ids.has(b.row));cp.forEach(b=>bmap[b.id]=newBarId());
  const fix=b=>({...b,id:bmap[b.id],row:map[b.row],pred:b.pred?(bmap[b.pred]||b.pred):''});
  S.rows.push(...rows);S.bars.push(...S.bars.filter(b=>ids.has(b.row)).map(fix));S.pend.push(...S.pend.filter(b=>ids.has(b.row)).map(fix));
  S.ui.msel=new Set([map[rid]]);dirty();fillFilters();renderGantt();
  toast(`「${src.name}」を複製しました（${all.length>1?`配下${all.length-1}件・`:''}項目${cp.length}個）。ダブルクリックで名前を変えられます`,true)}

/* ===== 日付未定の項目 ===== */""")
rep("<li>左端の＋：「スケジュールを追加（SC-03）」か「このスケジュールに項目を追加（SC-02）」を選ぶ</li>","<li>左端の＋：「スケジュールを追加（SC-03）」「このスケジュールに項目を追加（SC-02）」「このスケジュールを複製（下に）」を選ぶ。複製は中の項目と配下のスケジュールも一緒にコピーします</li>")

# ---------- 12/5 追加: α版の右にリビジョン（ビルドごとに自動で+1） ----------
import datetime as _dt
_rf='/mnt/project-files/app/tools/rev.txt'
REV=int(open(_rf).read().strip() or 0)+1
open(_rf,'w').write(str(REV))
_now=_dt.datetime.now(_dt.timezone(_dt.timedelta(hours=9))).strftime('%Y/%m/%d %H:%M')
rep('<span class="alpha" title="試用版">α版</span>',f'<span class="alpha" title="試用版">α版</span><span class="rev" title="リビジョン（{_now} 作成）">（r{REV}・{_now[:10]}）</span>')
rep(".robadge{display:none;",".rev{font-size:11px;font-weight:400;color:var(--navy-ink);opacity:.75;margin-left:4px;vertical-align:2px;font-family:'IBM Plex Mono',monospace}\n.robadge{display:none;")
rep("- スケジュールボード α版`}","- スケジュールボード α版 r"+str(REV)+"`}")

# ---------- 12/5 不具合: 項目が2つ以上あるスケジュールを編集すると「日付を空にはできません」になる ----------
rep("if(id&&own1&&!sd&&!ed){$('rErr')","if($('rSd')&&id&&own1&&!sd&&!ed){$('rErr')")

# ---------- 12/5 変更: 同じ名前の結合表示でも、行の区切りを点線で残す ----------
rep("same?'color:transparent;box-shadow:0 -1px 0 0 var(--panel)':''",
    "same?'color:transparent;box-shadow:0 -1px 0 0 var(--panel);background-image:linear-gradient(to right,var(--line2) 50%,transparent 50%);background-size:6px 1px;background-repeat:repeat-x;background-position:left -1px top 0':''")

# ---------- 12/5 変更: 「上書き保存」「名前を付けて保存」を「保存」に一本化 ----------
rep('title="開いているExcelに上書き保存（Ctrl+S）">上書き保存</button>\n        <button type="button" class="btn" id="saveAsBtn">名前を付けて保存</button>',
    'title="開いているExcelに保存（Ctrl+S）。まだ保存先がないときは保存先を選びます">保存</button>')
rep("document.getElementById('saveAsBtn').onclick=()=>saveAs();\n","")
rep("・上書き保存・名前を付けて保存ができます</li><li>Ctrl+S：どの画面からでも上書き保存</li>",
    "・保存ができます。保存は最初に開いたExcelに上書きします。新規作成したときや、開いたExcelに書けないときは、保存先を選ぶ画面が出ます</li><li>Ctrl+S：どの画面からでも保存</li>")
rep("if(p!=='granted'){toast('ファイルの編集が許可されませんでした。「名前を付けて保存」で別の場所に保存できます');return}",
    "if(p!=='granted'){toast('ファイルの編集が許可されませんでした。保存先を選んでください');return saveAs()}")
rep("<br><span class=\"note\">迷うときは「キャンセル」して「名前を付けて保存」で別名に保存してください。</span>`,'上書きする'))return;",
    "<br><span class=\"note\">迷うときは「別の名前で保存」を押して、別のファイルに保存してください。</span>`,'上書きする','別の名前で保存'))return saveAs();")
rep("「名前を付けて保存」で保存先を決めてください","「保存」を押すと保存先を選べます")

# ---------- 12/5 変更: SC-05のスケールを削除（ガントのスケールで変える） ----------
rep('        <label class="fld"><span class="req">スケール（1列の日数）</span><input type="number" id="sScale" min="1" max="31"><small>1=日、7=週、28以上は月表示モード（1列＝1か月）</small></label>\n','')
rep("$('sScale').value=s.scale;","")
rep("['sScale','scale'],","")
rep("I1（開始日）・I3（スケール）に当たる設定です。変更するとガントがすぐ描き直されます。表示開始はガントチャートの「表示開始」で変えます。",
    "I1（開始日）に当たる設定です。スケールと表示開始は、ガントチャートの上部で変えます（変えた内容はExcelに保存されます）。")

# ---------- 12/5: ガント上部のスケール・表示開始の変更も「未保存の変更あり」にする ----------
rep("S.set.scale=+b.dataset.s;renderGantt()};","S.set.scale=+b.dataset.s;dirty();renderGantt()};")
rep("S.set.offset=Math.max(0,D(e.target.value)-D(S.set.pstart));renderGantt()};","S.set.offset=Math.max(0,D(e.target.value)-D(S.set.pstart));dirty();renderGantt()};")

# ---------- 12/5 変更: SC-06 の名称を「ファイル」に ----------
assert src.count('起動・ファイル')==2
src=src.replace('<span class="sc">SC-06</span>起動・ファイル','<span class="sc">SC-06</span>ファイル').replace('「起動・ファイル」で','「ファイル」タブで')
assert '起動・ファイル' not in src

# ---------- 12/5 変更: β版に切り替え ----------
src=src.replace('α版','β版').replace('title="試用版"','title="ベータ版"')

# ---------- 12/5 変更: 月表示の1か月の幅を半分に（2週表示と見分けがつくように） ----------
rep("const W=mon?96:","const W=mon?48:")

# ---------- 12/5 変更: 2週表示の1列の幅も半分に ----------
rep("sc<14?30:44;","sc<14?30:22;")

# ---------- 12/5 変更: 月表示をさらに半分（1か月 約24px） ----------
rep("const W=mon?48:","const W=mon?24:")
rep("return g.mon?(m===1||s===cols[0]?`${String(y).slice(2)}/${m}`:m):m+'月'}","return g.mon?m:m+'月'}")
rep("const cols=Math.max(EXP?1:12,my*12+mm-1-li+1);","const cols=Math.max(EXP?1:Math.max(12,Math.ceil(1000/W)),my*12+mm-1-li+1);")

exec(open(SP+'extra28.txt',encoding='utf-8').read())
exec(open(SP+'extra29.txt',encoding='utf-8').read())
exec(open(SP+'extra30.txt',encoding='utf-8').read())
exec(open(SP+'extra31.txt',encoding='utf-8').read())
exec(open(SP+'extra32.txt',encoding='utf-8').read())
exec(open(SP+'extra33.txt',encoding='utf-8').read())
exec(open(SP+'extra34.txt',encoding='utf-8').read())
exec(open(SP+'extra35.txt',encoding='utf-8').read())
exec(open(SP+'extra37.txt',encoding='utf-8').read())
open(SP+'alpha.src.html','w',encoding='utf-8').write(src)
lib=open(SP+'jsstyle/package/dist/xlsx.bundle.js',encoding='utf-8').read()
h2i=open(SP+'h2i/package/dist/html-to-image.js',encoding='utf-8').read()
src=src.replace('<!--XLSXLIB-->','<script>/* html-to-image 1.11.11, MIT */\n'+h2i+'\n</script>\n<!--XLSXLIB-->')
out=src.replace('<!--XLSXLIB-->','<script>/* xlsx-js-style 1.2.0 (SheetJS 0.18.5 + styles), Apache-2.0 */\n'+lib+'\n</script>')
open('/mnt/project-files/app/gantt-v1.0.html','w',encoding='utf-8').write(out)
print('ok',len(out))
