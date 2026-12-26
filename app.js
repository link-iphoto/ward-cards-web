(async function(){
 'use strict';
 const C=WardCore,E=WardExcel,seed=WARD_SEED,$=s=>document.querySelector(s),esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
 const KEY='ward-cards-db-v1',SNAP='ward-cards-output-v1',storage=window.WARD_STORAGE||localStorage;let state,undo=[],view='cards',mode='rows',query='',filter='',directory=window.WARD_WEB_DIRECTORY||null,dragId=null,blocked=false,busy=false;
 const dateLocal=()=>{const d=new Date();return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;};let outputDate=dateLocal();
 try{const stored=storage.getItem(KEY);state=stored?C.validateImport(JSON.parse(stored)):C.syncRoomGroups(C.copy(seed.state));}catch(e){state=C.syncRoomGroups(C.copy(seed.state));blocked=true;}
 let snapshot;try{snapshot=JSON.parse(storage.getItem(SNAP)||JSON.stringify(state.outputBaseline||{}));}catch{snapshot={};}
 const T=WARD_THEMES;let themeId=T.themes.some(t=>t.id===state.settings?.themeId)?state.settings.themeId:T.defaultId;
 function applyTheme(id){const t=T.themes.find(t=>t.id===id)||T.themes[0];themeId=t.id;for(const [k,v] of Object.entries(t.variables))document.documentElement.style.setProperty(k,v);document.documentElement.style.colorScheme=t.colorScheme;document.documentElement.dataset.theme=t.id;$('#theme-select').value=t.id;$('#theme-select').title=t.description;}
 $('#theme-select').innerHTML=T.themes.map(t=>`<option value="${t.id}">${esc(t.name)}</option>`).join('');applyTheme(themeId);
 const names={cards:'個人カード',bath:'入浴配置',care:'排泄チェック配置',laundry:'洗濯表の配置',rooms:'部屋・ベッド',staff:'スタッフ',review:'取込内容の確認',reports:'体重表・担当表',export:'Excelへ反映',history:'変更履歴'};
 const icons={cards:'▦',bath:'≋',care:'☑',laundry:'▤',rooms:'⊞',staff:'♙',review:'◇',reports:'▤',export:'↗',history:'◷'};
 const byId=id=>state.residents.find(p=>p.id===id),active=()=>state.residents.filter(p=>p.active),bedSort=(a,b)=>a.bed.localeCompare(b.bed,undefined,{numeric:true});
 function toast(t){$('#toast').textContent=t;$('#toast').style.display='block';clearTimeout(toast.timer);toast.timer=setTimeout(()=>$('#toast').style.display='none',4200);}
 // New ledgers and file-only sessions live in memory until an explicit download.
 let savedRevision=window.WARD_WEB_START==='import'?null:state.revision,exported=false;
 if(window.WARD_WEB_MODE&&!directory)window.addEventListener('beforeunload',e=>{
  if(savedRevision!==state.revision){e.preventDefault();e.returnValue='';}
 });
 function noteDownload(){
  savedRevision=state.revision;exported=true;status();
 }
 function status(){ $('#save-status').textContent=blocked?'保存できません：DBを退避してください':window.WARD_WEB_MODE?(window.WARD_WEB_SAVE_ERROR?'DB保存失敗：再保存してください':window.WARD_WEB_PENDING?'ローカルDBへ保存中':directory?'ローカルDBへ保存済み':savedRevision!==state.revision?'未保存：カードDBを保存してください':exported?'DBのダウンロード先を確認してください':'ファイル保存モード（自動保存なし）'):state.updatedAt?`ブラウザ保存 ${new Date(state.updatedAt).toLocaleTimeString('ja-JP',{hour:'2-digit',minute:'2-digit'})}`:'初期データ';$('#undo').disabled=!undo.length;$('#storage-label').textContent=directory?`${directory.name} / DB・印刷用Excel`:'終了前にカードDBをファイル保存';}
 window.WARD_WEB_STATUS=status;
 function autosave(){if(!window.WARD_WEB_MODE||!directory)return;window.WARD_WEB_AUTOSAVE({...state,outputBaseline:snapshot}).then(status).catch(e=>{status();message('ローカルDBを保存できませんでした',`<p>${esc(e.message)}。カードDBをファイル保存してから作業を続けてください。</p>`);});}
 function commit(label,fn,refresh=true){
  if(busy)throw Error('Excel処理が終わるまでお待ちください。');
  if(blocked)throw Error('保存データを読み込めないため編集を止めています。カードDBを読み込んで復旧してください。');
  const disk=storage.getItem(KEY);if(disk&&JSON.parse(disk).revision!==state.revision)throw Error('別の画面で変更されています。この画面を再読み込みしてください。');
  const previous=C.copy(state);
  try{
   fn();
   const warnings=C.bedMoveWarnings(state,previous);
   if(warnings.length&&!confirm(warnings.join('\n')+'\nこのまま変更しますか？'))throw Error('変更を取り消しました。');
   C.syncRoomGroups(state,previous);
   state.revision=(state.revision||0)+1;state.updatedAt=new Date().toISOString();state.history=state.history||[];state.history.unshift({at:state.updatedAt,label});state.history=state.history.slice(0,100);storage.setItem(KEY,JSON.stringify(state));blocked=false;undo.push({previous});undo=undo.slice(-25);}
  catch(e){state=previous;throw e;}
  if(refresh)render();else status();autosave();
 }
 function nav(){const pending=state.issues.filter(q=>!q.resolved).length;$('#nav').innerHTML=Object.entries(names).map(([key,name],i)=>`${i===1?'<div class="nav-label">帳票ごとの配置</div>':i===5?'<div class="nav-label">管理・出力</div>':''}<a href="#${key}" class="${view===key?'active':''}"><span>${icons[key]}</span>${name}${key==='review'&&pending?`<span class="count">${pending}</span>`:''}</a>`).join('');}
 function header(title,description,extra=''){return `<div class="page-heading"><div><div class="eyebrow">2F / ${view==='cards'?'RESIDENT CARDS':view==='export'?'WORKSHEETS':'WORKSPACE'}</div><h1>${title}</h1><p class="subtle">${description}</p></div>${extra}</div>`;}
 function badges(p){return `${p.balloon?'<span class="tag blue">バルーン</span>':''}${p.portable?'<span class="tag amber">P</span>':''}${p.toilet?'<span class="tag blue">TTT</span>':''}${p.meal?`<span class="tag ${p.meal==='経管'?'amber':'gray'}">${esc(p.meal)}</span>`:''}`;}
 function carePreview(p){const v=C.careCells(p);return `<div class="care-preview" title="6〜10時／10〜15時／15〜19時">${v.checks.map((x,i)=>`<span class="${i===1&&v.gray?'shaded':''}">${esc(x)||'&nbsp;'}</span>`).join('')}</div>`;}
 function residentCard(p){const bath=Object.keys(C.GROUPS).find(k=>k.startsWith('bath')&&state.orders[k].includes(p.id));return `<button class="resident-card" data-edit="${p.id}"><span class="card-top"><span class="bed-label">${esc(p.bed)}</span><span class="avatar">${esc(p.name.trim()[0])}</span></span><span class="resident-name">${esc(p.name)}</span><span class="card-caption">${!p.active?'最終設定':bath?C.GROUPS[bath].label:p.bathEligible?'入浴 未配置':'入浴 対象外'}${p.bath.kind?' / '+esc(p.bath.kind):''}</span><span class="tags">${badges(p)}</span><span class="card-footer"><span>${C.statuses[p.status]}</span><span>カードを編集 ↗</span></span></button>`;}
 function cards(){
  const pending=state.issues.filter(q=>!q.resolved).length;const residents=state.residents.filter(p=>(filter==='inactive'?!p.active:Object.hasOwn(C.statuses,filter)?p.status===filter:p.active)&&(!query||`${p.name.replace(/\s/g,'')} ${p.bed}`.includes(query.replace(/\s/g,'')))&&(!['balloon','portable','toilet'].includes(filter)||p[filter])&&(!['A','B'].includes(filter)||C.roomGroup(p)===filter)).sort(bedSort);
  return header('個人台帳','氏名をクリックして編集。A：215～222号室 ／ B：202～213・223・225号室。',`<div class="summary-strip"><span><strong>${active().length}<span class="unit">人</span></strong>入院中</span><span><strong>${seed.beds.length-active().length}<span class="unit">床</span></strong>空床</span><span><strong>5<span class="unit">種類</span></strong>いつものExcel</span></div>`)+
   (!directory&&window.WARD_WEB_MODE&&window.WARD_WEB_START!=='existing'?
    '<div class="notice info"><p>新しい台帳です。閉じる前にJSONを保存してください。次回は「既存の台帳を開く」で保存したJSONを選べます。</p><button data-save-db>カードDBを保存</button></div>':'')+
   (pending?`<div class="notice"><span>◇</span><p><b>最初に確認したい情報が ${pending} 件あります。</b><br>元のExcel同士で氏名や配置が異なる箇所です。確認してから出力できます。</p><button data-route="review">内容を確認</button></div>`:'')+
   `<div class="toolbar"><input class="search" id="search" aria-label="氏名・部屋を検索" placeholder="氏名・部屋番号で探す" value="${esc(query)}"><select id="filter" aria-label="カードの絞り込み">${[['','入院中すべて'],['A','A：215～222'],['B','B：202～213・223・225'],['balloon','バルーン'],['portable','P'],['toilet','TTT'],['inactive','退院・非表示すべて'],...Object.entries(C.statuses).slice(1)].map(([v,l])=>`<option value="${v}" ${filter===v?'selected':''}>${l}</option>`).join('')}</select><span class="subtle">${residents.length} 人</span><div class="segmented"><button data-mode="rows" class="${mode==='rows'?'active':''}">データバー</button><button data-mode="cards" class="${mode==='cards'?'active':''}">カード</button><button data-mode="table" class="${mode==='table'?'active':''}">一覧</button></div></div>`+
   (mode==='rows'?`<div class="resident-bars">${['A','B',''].map(g=>{const members=residents.filter(p=>C.roomGroup(p)===g);return members.length?`<section><h2 class="group-heading">${g?g+'グループ':'部屋未設定'} <span>${members.length}人</span></h2>${members.map(p=>{const b=Object.keys(C.GROUPS).find(k=>k.startsWith('bath')&&state.orders[k].includes(p.id));return `<button class="resident-bar" data-edit="${p.id}"><span class="bed-label">${esc(p.bed)}</span><strong>${esc(p.name)}</strong><span class="bar-bath">${p.active?(b?C.GROUPS[b].label:p.bathEligible?'入浴 未配置':'入浴 対象外')+' / '+esc(p.bath.kind):C.statuses[p.status]}</span><span class="tags">${badges(p)}</span><span class="bar-edit">編集 ↗</span></button>`;}).join('')}</section>`:'';}).join('')}</div>`:mode==='cards'?`<div class="cards-grid">${residents.map(residentCard).join('')}</div>`:`<div class="table-wrap"><table><thead><tr><th>部屋・ベッド</th><th>氏名</th><th>状態</th><th>個人特性</th><th>看護</th><th>リハ</th><th>介護</th></tr></thead><tbody>${residents.map(p=>`<tr><td>${esc(p.bed)}</td><td><button class="link-button" data-edit="${p.id}">${esc(p.name)}</button></td><td>${C.statuses[p.status]}</td><td>${badges(p)}</td>${['nurse','rehab','care'].map(k=>`<td>${esc(p.assigned[k])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`)+(residents.length?'':state.residents.length?'<div class="empty">該当するカードはありません。</div>':'<div class="empty"><p>まだカードがありません。最初の1人を登録しましょう。</p><button class="primary" data-add-first>＋ 患者を追加</button></div>');
 }
 function sortCard(id,group,index){if(C.isBathBlank(id)||C.isCareBlank(id))return `<article class="sort-card ${C.isCareBlank(id)?'care care-blank':'bath bath-blank'}" draggable="true" data-id="${id}" data-group="${group}" data-index="${index}"><div class="sort-line"><span class="handle" aria-hidden="true">⠿</span><strong>空白行</strong></div><button type="button" data-remove-blank="${id}" aria-label="空白行を削除">×</button></article>`;const p=byId(id);if(!p){const q=state.issues.find(q=>'?'+q.id===id);return `<div class="sort-card" data-index="${index}"><b>◇ ${esc(q?.sourceName||'未確認')}</b><p class="subtle">対応するカードの確認が必要です</p><button data-route="review">確認する</button></div>`;}
  const family=group.startsWith('unassigned-')?group.slice(11):C.GROUPS[group].family;
  return `<article class="sort-card ${family}" draggable="${family!=='laundry'}" data-id="${p.id}" data-group="${group}" data-index="${index}"><div class="sort-line">${family!=='laundry'?'<span class="handle" aria-hidden="true">⠿</span>':''}${family!=='bath'?`<span class="sort-bed">${esc(p.bed)}</span>`:''}<button class="sort-name" data-edit="${p.id}">${esc(p.name)}</button><span class="sort-number">${index+1}</span></div>${family==='bath'?`<div class="sort-meta">${esc(p.bed)} · ${esc(p.bath.kind||'入浴形態未設定')}</div>`:''}${family==='care'?`<div class="tags">${badges(p)}</div>${carePreview(p)}`:''}${family==='bath'?`<div class="sort-tools"><select data-move="${p.id}" aria-label="${esc(p.name)}の移動先"><option value="">↔</option>${Object.entries(C.GROUPS).filter(([k,g])=>g.family===family&&k!==group).map(([k,g])=>`<option value="${k}">${g.label}</option>`).join('')}<option value="unassigned-bath">未配置へ戻す</option></select></div>`:''}</article>`;
 }
 function placementCards(k,family){
  if(family==='bath'){
   const counts=new Map(),seen=new Set();
   for(const id of state.orders[k]){
    const p=byId(id);
    if(p)counts.set(C.room(p),(counts.get(C.room(p))||0)+1);
   }
   return state.orders[k].map((id,i)=>{
    const p=byId(id),n=C.room(p);
    const first=p&&!seen.has(n);
    if(p)seen.add(n);
    const heading=first?`<button class="bath-room-move" data-index="${i}" data-bath-room="${esc(n)}" data-from="${k}" aria-label="${esc(n)}号室の${C.GROUPS[k].label}の${counts.get(n)}人を移動"><b>${esc(n)}号室</b><span>${counts.get(n)}人を移動 ↗</span></button>`:'';
    return heading+sortCard(id,k,i);
   }).join('');
  }
  if(family==='laundry')return state.orders[k].map((id,i)=>sortCard(id,k,i)).join('');
  const roomOf=id=>C.careBlankRoom(id)||C.room(byId(id));
  const rooms=[...new Set([...seed.beds.filter(b=>C.roomGroup({bed:b})===k.slice(-1)).map(b=>b.split('-')[0]),...state.orders[k].map(roomOf)])].sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));
  return rooms.map(room=>{const rows=state.orders[k].map((id,i)=>({id,i})).filter(x=>roomOf(x.id)===room),next=state.orders[k].findIndex(id=>roomOf(id).localeCompare(room,undefined,{numeric:true})>0),end=rows.length?rows.at(-1).i+1:next<0?state.orders[k].length:next;return `<section class="care-room"><h4>${esc(room)}${room==='未確認'?'':'号室'} <span>${rows.length}行</span></h4><div class="lane-list" data-drop="${k}" data-room="${esc(room)}" data-end="${end}">${rows.map(x=>sortCard(x.id,k,x.i)).join('')}</div><button class="add-blank" data-add-care-blank="${k}" data-room="${esc(room)}" ${state.orders[k].length>=C.GROUPS[k].cap?'disabled':''}>＋ 空白行</button></section>`;}).join('');
 }
 function acceptsDrop(id,lane){if(!lane)return false;if(C.isBathBlank(id)&&!lane.dataset.drop.startsWith('bath-'))return false;if(id.startsWith('staff:'))return lane.dataset.drop==='staff-'+state.staff.find(s=>s.id===id.slice(6))?.role;if(lane.dataset.drop.startsWith('staff-')||C.isCareBlank(id)&&!lane.dataset.drop.startsWith('care-'))return false;return (!lane.dataset.drop.startsWith('care-')||lane.dataset.room===(C.careBlankRoom(id)||C.room(byId(id))))&&!lane.dataset.drop.startsWith('laundry-');}
 function bathRoomDialog(number,from){
  const members=state.orders[from].map(byId).filter(p=>p&&C.room(p)===number);
  const options=Object.entries(C.GROUPS).filter(([k,g])=>g.family==='bath'&&k!==from).map(([k,g])=>{
   const free=g.cap-state.orders[k].length;
   return `<option value="${k}" ${free<members.length?'disabled':''}>${g.label}（空き${free}行）</option>`;
  }).join('');
  message(number+'号室の入浴枠を変更',`<p>${C.GROUPS[from].label}の${members.length}人をまとめて移動します。</p>
    <p>${members.map(p=>esc(p.bed+' '+p.name)).join(' ／ ')}</p>
    <p class="subtle">別の枠にいる同室の方と空白行はそのまま残ります。</p>
    <label class="field">移動先<select id="bath-destination"><option value="">選択してください</option>${options}</select></label>
    <p class="form-error" id="bath-move-error"></p>`,
    '<button data-close="message-dialog">キャンセル</button><button class="primary" id="bath-room-confirm" disabled>まとめて移動</button>');
  $('#bath-destination').onchange=e=>$('#bath-room-confirm').disabled=!e.target.value;
  $('#bath-room-confirm').onclick=()=>{
   try{
    const to=$('#bath-destination').value;
    commit(number+'号室の入浴を'+C.GROUPS[to].label+'に移動',()=>C.moveBathRoom(state,number,from,to));
    $('#message-dialog').close();
    toast(number+'号室の'+members.length+'人を移動しました。');
   }catch(err){$('#bath-move-error').textContent=err.message;}
  };
 }
 function board(family){const groups=Object.entries(C.GROUPS).filter(([k,g])=>g.family===family),placed=new Set(groups.flatMap(([k])=>state.orders[k])),unassigned=active().filter(p=>C.eligible(p,family)&&!placed.has(p.id)).sort(bedSort);let description={bath:'部屋の見出しで枠内の同室者をまとめて移動。個別の順番はドラッグで調整できます。',care:'部屋ごとに表示。同じ部屋の中で電カルの順番に並べ替えできます。',laundry:'部屋・ベッド番号の昇順固定です。変更は個人カードで行います。'}[family];
  return header(names[family],description,`<button class="secondary" data-route="export">Excelへ反映 ↗</button>`)+`<div class="toolbar"><span class="tag">${family==='laundry'?'部屋・ベッド順 固定':family==='care'?'同じ部屋の中でドラッグ':'ドラッグで並べ替え'}</span><span class="subtle">${directory?'変更は作業フォルダに自動保存します。':'終了前にカードDBをファイル保存してください。'}</span></div><div class="board ${family} ${groups.length===2?'two':''}">${groups.map(([k,g])=>`<section class="lane"><div class="lane-header"><h3>${g.label}${family!=='bath'?`<small>${k.endsWith('A')?'215～222':'202～213・223・225'}</small>`:''}</h3><span>${state.orders[k].length} / ${g.cap}${family==='care'?'行':family==='bath'?'枠':'人'}</span></div><div class="lane-list" data-drop="${k}">${placementCards(k,family)||'<div class="empty">ここへカードを移動</div>'}</div>${family==='bath'?`<button class="add-blank" data-add-blank="${k}" ${state.orders[k].length>=g.cap?'disabled':''}>＋ 空白行</button>`:''}</section>`).join('')}</div><section class="unassigned"><h3>未配置 <span class="tag amber">${unassigned.length}人</span></h3><div class="lane-list" data-drop="unassigned-${family}">${unassigned.map((p,i)=>sortCard(p.id,'unassigned-'+family,i)).join('')||'<span class="subtle">対象者は全員配置されています。</span>'}</div></section>`;
 }
 function review(){const unresolved=state.issues.filter(q=>!q.resolved);return header('元データの食い違いを確認','患者一覧を基本に取り込みました。表記の違いは、本人を確認してひも付けてください。')+`<div class="notice info"><p>候補は名前・部屋から選んでいます。候補が正しいか確認してから確定してください。ベッド位置が違う場合は、個人カードの部屋・ベッドを修正できます。</p></div>`+unresolved.map(q=>`<section class="issue-card"><p><b>${esc(q.text)}</b></p><div class="issue-source">${esc(q.source)}</div><div class="issue-actions">${q.kind==='link'?`<select id="target-${q.id}" aria-label="対応する患者">${active().sort(bedSort).map(p=>`<option value="${p.id}" ${p.id===q.suggested?'selected':''}>${esc(p.bed+' '+p.name)}</option>`).join('')}</select><label class="checkline"><input type="checkbox" id="adopt-${q.id}">元用紙の「${esc(q.sourceName)}」を正式名にする</label><button class="primary" data-resolve="${q.id}">この人にひも付ける</button>`:`<button data-edit="${q.residentId}">個人カードを確認</button><button class="primary" data-resolve="${q.id}">現在の名簿の配置を採用</button>`}</div></section>`).join('')+(unresolved.length?'':`<div class="empty">取込内容の確認が完了しました。<br><button data-route="export" class="primary">出力前のチェックへ</button></div>`);}
 function rooms(){
  const byBed=new Map(active().map(p=>[p.bed,p]));
  const numbers=[...new Set(seed.beds.map(b=>b.split('-')[0]))];
  const pending=numbers.filter(n=>state.roomSheetDays[n]===null);
  return header('部屋・ベッド','シーツ交換は部屋ごとに曜日を選択。転室後は移動先の曜日を使います。','<button class="secondary" id="swap-beds">2人のベッドを交換</button>')+
   (pending.length?`<div class="notice"><p><b>${pending.join('・')}号室は曜日の確認が必要です。</b><br>旧設定から1つに決められません。曜日か「未設定」を選択してください。</p></div>`:'')+
   `<div class="room-grid">${numbers.map(n=>{
    const day=state.roomSheetDays[n],unresolved=day===null;
    const candidates=(state.sheetDayCandidates?.[n]||[]).map(d=>d?d+'曜':'未設定');
    const beds=seed.beds.filter(b=>b.startsWith(n+'-'));
    const rows=beds.map(b=>{
     const p=byBed.get(b);
     return `<div class="room-bed"><span>${b.split('-')[1]}</span>${p?`<button data-edit="${esc(p.id)}">${esc(p.name)}</button>`:'<small class="subtle">空床</small>'}</div>`;
    }).join('');
    return `<section class="panel${unresolved?' needs-day':''}"><h2>${n}<span class="subtle">号室</span></h2>
      <label class="field sheet-field">シーツ交換
       <select aria-label="${n}号室のシーツ交換曜日" data-sheet-room="${n}">
        ${unresolved?'<option value="pending" disabled selected>要確認</option>':''}
        ${C.sheetDays.map(v=>`<option value="${v}" ${(day??'')===v&&!unresolved?'selected':''}>${v?v+'曜日':'未設定'}</option>`).join('')}
       </select></label>
      ${unresolved?`<p class="subtle">旧設定　${esc(candidates.join('・')||'読み取り要確認')}</p>`:''}
      ${rows}</section>`;
   }).join('')}</div>`;
 }
 function staffPage(){return header('スタッフ一覧','職種内でドラッグして、排泄表のリスト順を変更できます。当日出勤者欄は手書きのままです。')+`<div class="staff-grid">${Object.entries({nurse:'看護',rehab:'リハ',care:'介護'}).map(([role,label])=>{const members=state.staff.filter(s=>s.active&&s.role===role);return `<section class="panel"><h2>${label} <span class="tag">${members.length}人</span></h2><div class="staff-list" data-drop="staff-${role}" data-end="${members.length}">${members.map((s,i)=>`<div class="sort-card staff-row" draggable="true" data-id="staff:${s.id}" data-group="staff-${role}" data-index="${i}"><span class="handle" aria-label="${esc(s.name)}の順番を変更">⠿</span><input aria-label="スタッフ名" value="${esc(s.name)}" data-staff="${s.id}"><button class="quiet" data-staff-remove="${s.id}" aria-label="${esc(s.name)}を名簿から外す">×</button></div>`).join('')}</div><button class="secondary full" data-staff-add="${role}">＋ スタッフを追加</button></section>`;}).join('')}</div>`;}
 const fileLabels={food:'食事量記入シート',map:'病棟マップ',laundry:'洗濯物確認表（入浴日）',bath:'入浴表',care:'排泄チェック表'};
 function exportProblems(bathSelected){
  return C.problems(state,seed.beds).filter(issue=>issue.type!=='sheets'||bathSelected);
 }
 function exportPage(bathSelected=!!C.bathDay(outputDate)){
  if(!seed.templates)return header('いつものExcelへ反映','帳票の原本を選んでください。編集中のカードや配置はそのまま残ります。')+
   `<section class="panel"><h2>Excel原本を追加</h2>
    <p>次の5冊をまとめて選択してください。ここでは印刷用の書式として使います。</p>
    <ul>${Object.values(seed.meta).map(m=>'<li>'+esc(m.filename)+'</li>').join('')}</ul>
    <label class="field">Excel原本 5ファイル<input type="file" id="attach-templates" multiple accept=".xlsx"></label>
    <p id="attach-status" class="form-error" role="status"></p>
    <button data-save-db>カードDBを保存</button></section>`;
  const day=C.bathDay(outputDate),problems=exportProblems(bathSelected);return header('いつものExcelへ反映','原本の書式から作り直し、氏名・配置・個人特性を反映します。')+`<div class="export-grid"><section class="panel"><h2>出力する用紙</h2><label class="field">対象日（夜勤が明ける日）<input type="date" id="output-date" value="${outputDate}" required></label><div class="notice info"><p>${day?`${day==='mon'?'月木':'火金'}am・pm・洗濯表の3シートが入浴の印刷対象です。`:'この曜日の入浴印刷は未設定です。入浴の出力チェックは外しています。'}</p></div>${Object.entries(fileLabels).map(([k,label])=>`<div class="export-item"><label><input type="checkbox" data-export-key="${k}" ${k!=='bath'||day?'checked':''}>${label}</label><p>${{food:'印刷：談話・Ａ・Ｂ ／ 経管は確認用',map:'印刷：２階',laundry:'印刷：Ａグループ・Ｂグループ',bath:'午前・午後と洗濯表を同時更新（空白行を含め各枠22行まで）',care:'印刷：排泄ケアチェック ／ 当日出勤者は手書き'}[k]}</p></div>`).join('')}<div class="export-actions"><button id="preview-excel">選択した用紙をプレビュー</button><button class="primary" id="export-folder" ${problems.length||blocked?'disabled':''}>${directory?'保存フォルダへ出力':'フォルダを選んで出力'}</button><button id="export-zip" ${problems.length||blocked?'disabled':''}>ZIPでダウンロード</button><button id="compare-excel">既存Excelの変更を確認</button></div><div class="rule">初回は「印刷用Excel」フォルダへ出力します。元の5ファイルは変更しません。次回から同じ出力先を更新し、更新前のファイルを退避します。Excelを閉じてから実行してください。</div></section><div><section id="export-checks" class="panel"><h2>出力前のチェック <span class="tag ${problems.length?'amber':''}">${problems.length}件</span></h2>${problems.length?`<p class="subtle">漏れ・重複・未確認がある間は出力を止めます。</p><ul class="problem-list">${problems.map(p=>`<li>${esc(p.text)} ${p.type==='sheets'?'<button class="link-button" data-route="rooms">部屋で設定</button>':p.id?`<button class="link-button" data-edit="${p.id}">編集</button>`:''}</li>`).join('')}</ul><button data-route="review">取込内容を確認</button>`:'<p class="status-ok">✓ 配置漏れ・重複・未確認はありません。</p>'}</section><section class="panel"><h2>保存について</h2><p class="subtle">${directory?'変更は作業フォルダに自動保存します。':'ページを閉じる前に、カードDBをファイル保存してください。'}</p><button class="secondary" data-save-db>カードDBを保存</button><div class="rule">既存Excelの直接修正は、出力前に比較します。氏名などの差分を確認し、カードへ反映してから再出力できます。数式・書式は原本から復元されます。</div></section></div></div>`;}

 const R=WardReports,now=new Date();
 let reportOptions={date:dateLocal(),year:now.getMonth()<3?now.getFullYear()-1:now.getFullYear(),startMonth:now.getMonth()>=9||now.getMonth()<3?10:4,referenceMonth:R.monthBefore(dateLocal())},reportKind='weight',reportDownload=null;
 function reportsPage(){
  const inputRows=active().sort(bedSort).map(p=>`<tr><td>${esc(p.bed)}</td><td>${esc(p.name)}</td><td><input class="weight-input" type="number" min="0.01" step="0.01" data-weight="${esc(p.id)}" aria-label="${esc(p.name)}の${reportOptions.referenceMonth}の体重" value="${esc(p.weightReferences?.[reportOptions.referenceMonth]??'')}"> kg</td></tr>`).join('');
  return header('体重表・担当表','現在の患者名簿と担当割から、手書き用の体重表と担当一覧を作ります。')+`<section class="panel"><div class="report-controls"><label class="field">用紙<select id="report-kind">${[['weight','体重表（半年分）'],['staff','スタッフ別担当表'],['patient','患者別担当表']].map(([v,t])=>`<option value="${v}" ${reportKind===v?'selected':''}>${t}</option>`).join('')}</select></label>${reportKind==='weight'?`<label class="field">開始年<input id="report-year" type="number" min="2000" max="2100" value="${reportOptions.year}"></label><label class="field">期間<select id="report-start">${[[1,'前期 1〜6月'],[4,'前期 4〜9月'],[7,'後期 7〜12月'],[10,'後期 10〜翌3月']].map(([v,t])=>`<option value="${v}" ${reportOptions.startMonth===v?'selected':''}>${t}</option>`).join('')}</select></label><label class="field">前回体重の参照月<input id="report-reference" type="month" value="${reportOptions.referenceMonth}"></label>`:''}</div><p class="report-help">${reportKind==='weight'?'参照月は作成時点の先月を初期表示します。その月の値だけを載せ、未入力は空欄にします。半年分の測定欄は手書き用です。':'個人カードの看護・リハ・介護の担当を反映します。未設定の担当も省略せず表示します。'}</p><div class="report-actions"><button class="primary" id="preview-report">プレビューしてExcelを保存</button><button data-save-db>カードDBを保存</button></div></section>${reportKind==='weight'?`<section class="panel"><h2>${esc(reportOptions.referenceMonth)} の参照体重</h2><p class="report-help">値を入力して欄を離れると保存します。持ち運びにはカードDBを保存してください。別の月へ自動転用しません。</p><div class="table-wrap"><table class="weight-table"><thead><tr><th>部屋・ベッド</th><th>氏名</th><th>参照体重</th></tr></thead><tbody>${inputRows}</tbody></table></div></section>`:''}`;
 }
 function previewDialog(title,body,buttons=''){
  let d=$('#report-dialog');if(!d){d=document.createElement('dialog');d.id='report-dialog';d.className='report-dialog';d.setAttribute('aria-labelledby','report-title');document.body.appendChild(d);}
  d.innerHTML=`<div class="dialog-header"><h2 id="report-title">${esc(title)}</h2><button data-close="report-dialog" aria-label="閉じる">✕</button></div><div class="dialog-body">${body}</div><div class="dialog-footer">${buttons}<button data-close="report-dialog">戻る</button></div>`;d.showModal();
 }
 function previewReport(){
  if(blocked)throw Error('カードDBを読み込んで復旧してください。');
  const duplicateBeds=new Set();for(const p of active()){if(!p.name.trim()||!seed.beds.includes(p.bed)||duplicateBeds.has(p.bed))throw Error('患者の氏名・部屋・ベッドの重複を確認してください。');duplicateBeds.add(p.bed);}
  R.validateOptions(reportOptions);const sheets=R.build(reportKind,state,reportOptions),pending=state.issues.some(q=>!q.resolved);
  reportDownload={bytes:R.workbook(sheets),name:`${{weight:'体重表',staff:'スタッフ別担当表',patient:'患者別担当表'}[reportKind]}_${reportKind==='weight'?reportOptions.year+'-'+reportOptions.startMonth+'_参照'+reportOptions.referenceMonth:reportOptions.date}.xlsx`};
  previewDialog('出力プレビュー',`<p class="report-help">${pending?'取込内容に未確認の情報があります。確認を完了するとExcelを保存できます。 ' : ''}${sheets.length}ページ。各シートをA4横1ページで印刷する設定です。</p><div class="report-preview">${R.reportHTML(sheets)}</div>`,`<button class="primary" id="download-report" ${pending?'disabled':''}>この内容をExcelで保存</button>`);
 }
 async function previewExcel(){
  if(busy)return;const keys=[...document.querySelectorAll('[data-export-key]:checked')].map(x=>x.dataset.exportKey);if(!keys.length)throw Error('プレビューする用紙を選んでください。');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(outputDate)||Number.isNaN(Date.parse(outputDate)))throw Error('対象日を選択してください。');
  busy=true;toast('プレビューを準備しています…');
  try{if(window.WARD_WEB_REFRESH_TEMPLATES)await window.WARD_WEB_REFRESH_TEMPLATES();const current=C.copy(state);let body='';for(const key of keys){const result=await E.generate(key,current,seed,outputDate);body+=`<h3>${esc(fileLabels[key])}</h3>`+R.excelHTML(await E.read(result.bytes));}
   previewDialog('Excel出力プレビュー',`<p class="report-help">${keys.includes('bath')&&C.pendingSheetRooms(current).length?'要確認の部屋はシーツ交換曜日が空欄です。 ':''}対象日 ${esc(outputDate)}　${keys.includes('bath')?'入浴は月木・火金とも表示します。 ':''}${keys.includes('food')?'経管は確認用です。 ':''}図形・条件付き書式・日付の書式・改ページはExcelで確認してください。</p><div class="report-preview">${body}</div>`);
  }finally{busy=false;status();}
 }

 function history(){return header('変更履歴','このブラウザで行った変更を100件まで残します。戻す操作は直近25回までです。')+`<section class="panel">${(state.history||[]).map(h=>`<div class="history-row"><time>${new Date(h.at).toLocaleString('ja-JP')}</time>${esc(h.label)}</div>`).join('')||'<p class="subtle">まだ変更はありません。</p>'}</section>`;}
 function render(){
  const main=$('#main'),placement=view==='bath'||view==='care';
  const same=placement&&main.querySelector('.board.'+view);
  const left=same?.scrollLeft,offsets=new Map();
  if(same)for(const el of main.querySelectorAll('.lane>.lane-list,.unassigned>.lane-list'))offsets.set(el.dataset.drop,el.scrollTop);
  main.classList.toggle('placement',placement);
  applyTheme(state.settings?.themeId||T.defaultId);nav();$('#breadcrumb').textContent='2階 / '+names[view];$('#main').innerHTML=({cards,bath:()=>board('bath'),care:()=>board('care'),laundry:()=>board('laundry'),rooms,staff:staffPage,review,reports:reportsPage,export:exportPage,history}[view]||cards)();
  if(same){
   main.querySelector('.board').scrollLeft=left;
   for(const el of main.querySelectorAll('.lane>.lane-list,.unassigned>.lane-list'))el.scrollTop=offsets.get(el.dataset.drop)||0;
  }
  status();
 }
 function route(){view=location.hash.slice(1)||'cards';if(!names[view])view='cards';query='';filter='';render();window.scrollTo(0,0);}
 function field(label,name,value,type='text',options){return `<label class="field">${label}${options?`<select name="${name}">${options.map(([v,l])=>`<option value="${esc(v)}" ${value===v?'selected':''}>${esc(l)}</option>`).join('')}</select>`:`<input type="${type}" name="${name}" value="${esc(value)}" ${name==='name'?'required maxlength="60"':''}>`}</label>`;}
 function mobilityOptions(current){return [...new Set(['','ストレッチャー','車椅子','歩行器','独歩','杖歩行',current])].map(x=>[x,x||'未設定']);}
 function changeEditor(form){
  const select=form.elements['bath.change'],input=$('#new-change');
  const initial=select.value;
  const custom=new Set((state.changeOptions||[]).filter(value=>!C.changeDefaults.includes(value)));
  const used=new Set(state.residents.map(p=>p.bath.change));
  const refresh=()=>{
   $('#extra-changes').innerHTML=[...custom].map(label=>`<span class="tag">${esc(label)} ${used.has(label)?'（使用中）':`<button type="button" data-remove-change="${esc(label)}" aria-label="${esc(label)}を削除">×</button>`}</span>`).join('');
  };
  $('#add-change').onclick=()=>{
   const value=input.value.trim();
   if(!value||value==='未設定'){input.focus();return;}
   if(![...select.options].some(o=>o.value===value)){
    custom.add(value);
    select.add(new Option(value,value));
   }
   select.value=value;
   input.value='';
   refresh();
  };
  input.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();$('#add-change').click();}};
  $('#extra-changes').onclick=e=>{
   const value=e.target.dataset.removeChange;
   if(!value||used.has(value)||!custom.delete(value))return;
   if(select.value===value)select.value=initial;
   for(const option of [...select.options])if(option.value===value)option.remove();
   refresh();
  };
  refresh();
  return custom;
 }
 function openPerson(id){let p=byId(id);const isNew=!p;if(!p)p={id:'r-'+crypto.randomUUID(),name:'',bed:seed.beds.find(b=>!active().some(p=>p.bed===b))||'',active:true,meal:'',balloon:false,portable:false,toilet:false,bathEligible:true,careEligible:true,bath:{kind:'',sheets:'',outbound:'',change:'',inbound:''},assigned:{nurse:'',rehab:'',care:''},note:'',nameColor:'black',gender:''};
  const dialog=$('#person-dialog');dialog.innerHTML=`<form id="person-form"><div class="dialog-header"><div><span class="eyebrow">PERSONAL CARD</span><h2 id="person-title">${isNew?'患者を追加':esc(p.name)}</h2></div><button type="button" class="quiet" data-close="person-dialog" aria-label="閉じる">✕</button></div><div class="dialog-body"><div class="form-grid">${field('氏名','name',p.name)}${field('部屋・ベッド','bed',p.bed,'text',[['','選択してください'],...seed.beds.map(b=>[b,b+(active().some(x=>x.bed===b&&x.id!==p.id)?'（使用中）':'')])])}${field('食事区分','meal',p.meal,'text',[['','選択してください'],...['談話','A','B','経管','禁食'].map(x=>[x,x])])}${field('状態','status',C.statusOf(p),'text',Object.entries(C.statuses))}${field('性別（女性は赤・男性は青）','gender',p.gender??({red:'female',blue:'male'}[p.nameColor||seed.state.residents.find(x=>x.id===p.id)?.nameColor]||''),'text',[['','未設定（黒）'],['female','女性（赤）'],['male','男性（青）']])}</div><p id="status-hint" class="subtle"></p>
   ${p.statusHistory?.length?`<details class="status-log"><summary>状態の変更履歴（${p.statusHistory.length}件）</summary>${p.statusHistory.slice().reverse().map(h=>`<p>${esc(new Date(h.at).toLocaleDateString('ja-JP'))}　${esc(C.statuses[h.from])} → ${esc(C.statuses[h.to])}</p>`).join('')}</details>`:''}
   <div class="form-section">排泄チェックの個人特性</div><div class="checks">${[['balloon','バルーン'],['portable','P（ポータブル）'],['toilet','TTT（1日3回誘導）']].map(([k,l])=>`<label><input type="checkbox" name="${k}" ${p[k]?'checked':''}>${l}</label>`).join('')}</div><div class="preview-strip"><span>用紙での表示</span><span id="flag-remark">${esc(C.careCells(p).remark)||'備考なし'}</span><div id="flag-preview">${carePreview(p)}</div></div><p class="subtle" style="margin-top:8px">左から6〜10時／10〜15時／15〜19時。PとTTTは独立した設定です。バルーンありの場合、用紙は「なし／グレー／破棄」を優先します。</p><div class="form-section">入浴の設定</div><div class="form-grid">${field('入浴形態','bath.kind',p.bath.kind,'text',[['','未設定'],...['ミスト','リフト','個浴'].map(x=>[x,x]),...(!['','ミスト','リフト','個浴'].includes(p.bath.kind)?[[p.bath.kind,p.bath.kind+'（要確認）']]:[])])}<div class="field">シーツ交換（部屋・ベッドで設定）<output id="sheet-readout"></output></div>${field('行き（移動手段）','bath.outbound',p.bath.outbound,'text',mobilityOptions(p.bath.outbound))}${field('更衣','bath.change',p.bath.change,'text',C.changeChoices(state).map(v=>[v,v||'未設定']))}${field('帰り（移動手段）','bath.inbound',p.bath.inbound,'text',mobilityOptions(p.bath.inbound))}</div>
   <details class="change-editor"><summary>更衣の選択肢を追加・管理</summary>
    <div class="change-add"><input type="text" id="new-change" aria-label="新しい更衣の選択肢" placeholder="新しい選択肢" maxlength="40"><button type="button" id="add-change">追加して選択</button></div>
    <div id="extra-changes"></div><small>カードを保存すると全員の選択肢に反映します。使用中の項目は削除できません。</small>
   </details><div class="checks"><label><input name="bathEligible" type="checkbox" ${p.bathEligible?'checked':''}>入浴配置の対象</label><label><input name="careEligible" type="checkbox" ${p.careEligible?'checked':''}>排泄表の対象</label></div><div class="form-section">あなた用の担当割</div><div class="form-grid">${Object.entries({nurse:'看護',rehab:'リハ',care:'介護'}).map(([k,label])=>field(label,'assigned.'+k,p.assigned[k],'text',[['','未設定'],...Array.from(new Set([p.assigned[k],...state.staff.filter(s=>s.role===k&&s.active).map(s=>s.name)])).filter(Boolean).map(n=>[n,n])])).join('')}<label class="field wide">メモ<textarea name="note" rows="2">${esc(p.note)}</textarea></label></div><p class="form-error" id="person-error"></p></div><div class="dialog-footer"><button type="button" data-close="person-dialog">キャンセル</button><button class="primary" type="submit">カードを保存</button></div></form>`;
  const f=$('#person-form'),custom=changeEditor(f),initialNote=f.elements.note.value;
  function refreshInfo(){
   const n=C.room({bed:f.elements.bed.value});
   const day=state.roomSheetDays[n];
   $('#sheet-readout').textContent=n?n+'号室　'+(day===null?'要確認':day?day+'曜日':'未設定'):'ベッド未選択';
   $('#status-hint').textContent=f.elements.status.value!=='admitted'?'カードは残り、病床と現在の配置・帳票から外れます。':!p.active?'入浴・排泄は未配置から再開します。空いているベッドを選んでください。':'';
  }
  refreshInfo();
  f.onchange=()=>{refreshInfo();const q={balloon:f.elements.balloon.checked,portable:f.elements.portable.checked,toilet:f.elements.toilet.checked};$('#flag-remark').textContent=C.careCells(q).remark||'備考なし';$('#flag-preview').innerHTML=carePreview(q);};
  f.onsubmit=e=>{e.preventDefault();try{
   const d=new FormData(f),next=C.copy(p);for(const key of ['name','bed','meal','gender'])next[key]=String(d.get(key)||'').trim();
   const note=String(d.get('note')??'');
   if(note!==initialNote)next.note=note;
   next.nameColor={female:'red',male:'blue'}[next.gender]||'black';C.setStatus(next,d.get('status'));for(const key of ['balloon','portable','toilet','bathEligible','careEligible'])next[key]=d.has(key);for(const key of ['kind','outbound','change','inbound'])next.bath[key]=String(d.get('bath.'+key)??'');for(const key of ['nurse','rehab','care'])next.assigned[key]=String(d.get('assigned.'+key)||'');
   if(!next.name)throw Error('氏名を入力してください。');if(next.active&&!seed.beds.includes(next.bed))throw Error('ベッドを選択してください。');
   if(next.active&&active().some(x=>x.id!==next.id&&x.bed===next.bed))throw Error('そのベッドは使用中です。部屋移動で交換する場合は「部屋・ベッド」画面の交換機能を使ってください。');
   
   const changed=!isNew&&p.status!==next.status;
   const label=changed?`${next.name}の状態を${C.statuses[next.status]}に変更`:`${next.name}のカードを${isNew?'追加':'更新'}`;
   commit(label,()=>{state.changeOptions=[...custom];if(isNew)state.residents.push(next);else state.residents[state.residents.findIndex(x=>x.id===id)]=next;C.removeFromOrders(state,next);});dialog.close();toast(!next.active?'カードを保存し、現在の配置から外しました。':isNew||!p.active?'カードを保存しました。入浴・排泄の未配置を確認してください。':'カードを保存しました。');
  }catch(e){$('#person-error').textContent=e.message;}};
  dialog.showModal();
 }
 function restoreState(incoming,label){
  if(busy)throw Error('Excel処理が終わるまでお待ちください。');
  incoming=C.validateImport(incoming);const previous=C.copy(state);incoming.revision=(state.revision||0)+1;incoming.updatedAt=new Date().toISOString();incoming.history=incoming.history||[];incoming.history.unshift({at:incoming.updatedAt,label});
  storage.setItem(KEY,JSON.stringify(incoming));state=incoming;blocked=false;undo.push({previous,baseline:snapshot});undo=undo.slice(-25);
  pendingDiff=null;snapshot=incoming.outputBaseline||{};storage.setItem(SNAP,JSON.stringify(snapshot));render();autosave();
 }
 function swapBeds(){
  const options=active().sort(bedSort).map(p=>`<option value="${p.id}">${esc(p.bed+' '+p.name)}</option>`).join('');
  message('2人のベッドを交換',`<p>転室すると、入浴は交換相手の枠、排泄は移動先の部屋の末尾に入ります。洗濯表はベッド順です。</p><div class="form-grid"><label class="field">1人目<select id="swap-one">${options}</select></label><label class="field">2人目<select id="swap-two">${options}</select></label></div><p class="form-error" id="swap-error"></p>`,`<button id="swap-confirm" class="primary">ベッドを交換</button><button data-close="message-dialog">キャンセル</button>`);
  $('#swap-confirm').onclick=()=>{try{const a=byId($('#swap-one').value),b=byId($('#swap-two').value);if(a.id===b.id)throw Error('異なる2人を選んでください。');commit(`${a.name}と${b.name}のベッドを交換`,()=>{[a.bed,b.bed]=[b.bed,a.bed];});$('#message-dialog').close();toast('ベッドを交換しました。');}catch(e){$('#swap-error').textContent=e.message;}};
 }
 function message(title,body,buttons=''){const d=$('#message-dialog');d.innerHTML=`<div class="dialog-header"><h2 id="message-title">${esc(title)}</h2><button class="quiet" data-close="message-dialog">✕</button></div><div class="dialog-body">${body}</div><div class="dialog-footer">${buttons||'<button data-close="message-dialog">閉じる</button>'}</div>`;if(!d.open)d.showModal();}
 function download(name,bytes,type='application/octet-stream'){const url=URL.createObjectURL(new Blob([bytes],{type})),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);}
 async function writeFile(dir,name,bytes){const handle=await dir.getFileHandle(name,{create:true}),stream=await handle.createWritable();try{await stream.write(bytes);await stream.close();}catch(e){try{await stream.abort();}catch{}throw e;}}
 async function readOptional(dir,name){try{return await (await dir.getFileHandle(name)).getFile();}catch(e){if(e.name==='NotFoundError')return null;throw e;}}
 async function connect(){if(!window.showDirectoryPicker){message('フォルダ保存について','<p>このブラウザではフォルダへの直接保存を利用できません。ZIP出力とカードDBのダウンロードは使えます。直接保存にはEdgeまたはChromeで開いてください。</p>');return false;}
  const chosen=await showDirectoryPicker({mode:'readwrite',id:'ward-cards'});const existing=await readOptional(chosen,'カードDB.json');
  if(existing){const incoming=C.validateImport(JSON.parse(await existing.text()));if(!confirm('このフォルダにカードDBがあります。現在のDBをバックアップして、このフォルダのDBを読み込みますか？'))return false;download('切替前カードDB.json',JSON.stringify(state,null,2),'application/json');directory=chosen;restoreState(incoming,'保存フォルダのDBを読込');}
  directory=chosen;status();toast('保存フォルダを接続しました。');return true;
 }
 async function saveDB(){const json=JSON.stringify({...state,outputBaseline:snapshot},null,2);if(window.WARD_WEB_MODE&&directory){await window.WARD_WEB_AUTOSAVE(JSON.parse(json));toast('カードDBをフォルダへ保存しました。');return;}if(directory){const old=await readOptional(directory,'カードDB.json');if(old){const backups=await directory.getDirectoryHandle('DBバックアップ',{create:true});await writeFile(backups,'カードDB_'+new Date().toISOString().replace(/[:.]/g,'-')+'.json',await old.arrayBuffer());}await writeFile(directory,'カードDB.json',json);toast('カードDBをフォルダへ保存しました。');}else{const name=window.WARD_WEB_START!=='existing'&&!exported?'カードDB.json':'カードDB_'+dateLocal()+'.json';download(name,json,'application/json');noteDownload();toast('ダウンロード先のJSONをご確認ください。');}}
 function differences(key,w,baseline){
  const out=[],names=new Map();
  // A displayed name may identify more than one card, even across bath slots.
  if(key==='bath'||key==='care'){
   for(const cells of Object.values(baseline||{}))for(const cell of Object.values(cells)){
    if(cell.binding?.field!=='name')continue;
    if(!names.has(cell.value))names.set(cell.value,new Set());
    names.get(cell.value).add(cell.binding.id);
   }
  }
  for(const [sn,cells] of Object.entries(baseline||{})){
   const current=w.sheets[sn]?.cells||{};
   for(const [ref,expected] of Object.entries(cells)){
    const actual=current[ref]||{value:'',formula:''};
    if(w.sheets[sn]&&String(expected.value??'')===String(actual.value??'')&&
       (expected.formula===undefined||expected.formula.replace(/^=/,'')===actual.formula))continue;
    // An Excel sort or insertion can make an old cell address refer to another person.
    const field=expected.binding?.field||'';
    const bathRow=key==='bath'&&/^(月木|火金)(am|pm)$/.test(sn)&&/^[BEHIJ](?:[3-9]|1\d|2[0-4])$/.test(ref);
    const careRow=key==='care'&&(field.startsWith('assigned.')||field==='bed'||field==='name');
    const nameRef=(careRow&&/^[IJ]/.test(ref)?'J':'B')+ref.slice(1);
    const name=cells[nameRef];
    const moved=!w.sheets[sn]||((bathRow||careRow)&&expected.binding&&(
     !name||name.binding?.id!==expected.binding.id||names.get(name.value)?.size!==1||
     current[nameRef]?.value!==name.value||byId(expected.binding.id)?.name!==name.value));
    out.push({key,sn,ref,expected,actual,moved});
   }
  }
  return out;
 }
 let pendingDiff=null;
 const sheetDiff=d=>d.expected.binding?.field==='bath.sheets'||
  (d.key==='bath'&&/^(月木|火金)(am|pm)$/.test(d.sn)&&/^D(?:[3-9]|1\d|2[0-4])$/.test(d.ref));
 function showDiff(diffs,continuation){pendingDiff={diffs,continuation};message('Excel側の変更が見つかりました',`<p>前回出力後に変わった管理対象セルです。行の入れ替えや同姓同名で本人を特定できない場合は、個人カードで確認・修正してください。</p><div class="table-wrap"><table><thead><tr><th>場所</th><th>前回出力</th><th>現在のExcel</th><th>取り込み</th></tr></thead><tbody>${diffs.slice(0,200).map((d,i)=>{const p=d.expected.binding?byId(d.expected.binding.id):active().find(p=>p.name===d.expected.value);return `<tr><td>${esc(fileLabels[d.key])}<br>${esc(d.sn+'!'+d.ref)}</td><td class="diff-value old">${esc(d.expected.value)}</td><td class="diff-value new">${esc(d.actual.value)}${d.expected.formula!==undefined&&d.expected.formula!==d.actual.formula?'<br><small>数式にも変更あり</small>':''}</td><td>${sheetDiff(d)?'<button data-route="rooms" data-sheet-link>部屋で設定</button>':d.moved?'本人確認が必要':d.expected.binding&&!p?.active?'確認のみ':d.expected.binding?`<button data-import-diff="${i}">カードに反映</button>`:p?`<button data-edit="${p.id}">カードを編集</button>`:'確認のみ'}</td></tr>`;}).join('')}</tbody></table></div>${diffs.length>200?'<p>200件を超えています。元のExcelを確認してください。</p>':''}`,`${continuation?'<button class="primary" id="accept-overwrite">確認済み：カードDBから作り直す</button>':''}<button data-close="message-dialog">戻る</button>`);}
 async function exportFiles(toFolder){
  if(exportProblems($('[data-export-key="bath"]').checked).length)throw Error('出力前の確認を完了してください。');if(!/^\d{4}-\d{2}-\d{2}$/.test(outputDate)||Number.isNaN(Date.parse(outputDate)))throw Error('対象日を選択してください。');
  if(window.WARD_WEB_REFRESH_TEMPLATES)await window.WARD_WEB_REFRESH_TEMPLATES();
  const keys=[...document.querySelectorAll('[data-export-key]:checked')].map(x=>x.dataset.exportKey);if(!keys.length)throw Error('出力する用紙を選んでください。');
  if(toFolder&&!directory){if(window.WARD_WEB_MODE)throw Error('フォルダ保存にはページを開き直し、最初に作業フォルダを選んでください。');if(!await connect())return;render();return toast('フォルダを接続しました。内容を確認して、もう一度出力してください。');}
  let outDir=null;const existingFiles=new Map();if(toFolder){outDir=await directory.getDirectoryHandle('印刷用Excel',{create:true});let diffs=[];for(const key of keys){const f=await readOptional(outDir,seed.meta[key].filename);if(f){existingFiles.set(key,new Uint8Array(await f.arrayBuffer()));if(snapshot[key])diffs.push(...differences(key,await E.read(existingFiles.get(key)),snapshot[key]));else diffs.push({key,sn:'前回出力の記録なし',ref:'ファイル全体',expected:{value:'比較履歴なし'},actual:{value:'既存ファイルを退避して作り直します'}});}}
   if(diffs.length){showDiff(diffs,()=>performExport(keys,outDir,existingFiles));return;}
  }
  await performExport(keys,outDir,existingFiles);
 }
 async function performExport(keys,outDir,existingFiles){
  if(exportProblems(keys.includes('bath')).length)throw Error('カードの確認を完了してから再出力してください。');busy=true;toast('Excelを準備しています…');
  try{
   const files=new Map(),newSnap={};for(const key of keys){const result=await E.generate(key,state,seed,outputDate);files.set(seed.meta[key].filename,result.bytes);newSnap[key]=result.snapshot;}
   files.set('印刷するシート.txt',new TextEncoder().encode(`対象日：${outputDate}\r\n食事：談話・Ａ・Ｂ\r\n病棟マップ：２階\r\n洗濯物確認表：Ａグループ・Ｂグループ\r\n排泄：排泄ケアチェック\r\n入浴：${C.bathDay(outputDate)==='mon'?'月木am・月木pm・月木洗濯表':C.bathDay(outputDate)==='tue'?'火金am・火金pm・火金洗濯表':'この曜日の印刷設定なし'}\r\n出力したExcelはこのフォルダから印刷してください。`));
   if(outDir){const backup=await directory.getDirectoryHandle('Excelバックアップ',{create:true}),stamp=new Date().toISOString().replace(/[:.]/g,'-');const run=await backup.getDirectoryHandle(stamp,{create:true});for(const [key,bytes] of existingFiles)await writeFile(run,seed.meta[key].filename,bytes);
    // Every old file is backed up before any replacement begins.
    for(const [name,bytes] of files)await writeFile(outDir,name,bytes);snapshot={...snapshot,...newSnap};storage.setItem(SNAP,JSON.stringify(snapshot));await saveDB();
   }else{files.set('カードDB.json',new TextEncoder().encode(JSON.stringify({...state,outputBaseline:{...snapshot,...newSnap}},null,2)));download(`2階印刷用紙_${outputDate}.zip`,E.zip(files),'application/zip');}
   snapshot={...snapshot,...newSnap};storage.setItem(SNAP,JSON.stringify(snapshot));if(!directory)noteDownload();toast(outDir?'印刷用Excelを更新しました。':'ExcelとカードDBをZIPで出力しました。');
  }catch(e){throw Error('出力できませんでした。Excelを閉じ、保存先を確認してください。途中まで出力された可能性があります。更新前のファイルはExcelバックアップに残します。詳細：'+e.message);}
  finally{busy=false;status();}
 }
 function move(id,to,index){if(id.startsWith('staff:')){const staff=state.staff.find(s=>s.id===id.slice(6));commit(`${staff?.name||'スタッフ'}の順番を変更`,()=>C.moveStaff(state,id.slice(6),to.slice(6),index));}else commit(`${byId(id)?.name||'空白行'}の配置を変更`,()=>C.move(state,id,to,index));}
 document.addEventListener('click',async e=>{const b=e.target.closest('button');if(!b)return;try{
  if(b.id==='preview-report'){previewReport();return;}
  if(b.id==='download-report'){if(state.issues.some(q=>!q.resolved))throw Error('取込内容の確認を完了してください。');if(reportDownload)download(reportDownload.name,reportDownload.bytes,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');return;}
  if(b.id==='preview-excel'){await previewExcel();return;}
  if(b.dataset.route){if(b.hasAttribute('data-sheet-link'))$('#message-dialog').close();location.hash=b.dataset.route;return;}
  if(b.dataset.edit){openPerson(b.dataset.edit);return;}
  if(b.dataset.addBlank){const k=b.dataset.addBlank;commit('入浴の空白行を追加',()=>{if(state.orders[k].length>=C.GROUPS[k].cap)throw Error('この入浴枠は22行で満杯です。');state.orders[k].push('blank:bath:'+crypto.randomUUID());});return;}
  if(b.dataset.addCareBlank){const k=b.dataset.addCareBlank,room=b.dataset.room;commit('排泄の空白行を追加',()=>{if(state.orders[k].length>=C.GROUPS[k].cap)throw Error('この排泄枠はベッド総数で満杯です。');if(!seed.beds.some(b=>b.startsWith(room+'-')&&C.roomGroup({bed:b})===k.slice(-1)))throw Error('この部屋には空白行を追加できません。');state.orders[k].push('blank:care:'+room+':'+crypto.randomUUID());});return;}
  if(b.dataset.removeBlank){commit('空白行を削除',()=>{for(const k of Object.keys(C.GROUPS))state.orders[k]=state.orders[k].filter(id=>id!==b.dataset.removeBlank);});return;}
  if(b.dataset.close){$('#'+b.dataset.close).close();return;}
  if(b.dataset.mode){mode=b.dataset.mode;render();return;}
  if(b.dataset.resolve){const q=state.issues.find(q=>q.id===b.dataset.resolve);commit('取込内容を確認',()=>C.resolve(state,q.id,$('#target-'+q.id)?.value,$('#adopt-'+q.id)?.checked));toast('確認しました。');return;}
  if(b.dataset.shift){const a=state.orders[b.dataset.group];if(!a)return;const i=a.indexOf(b.dataset.id),delta=Number(b.dataset.shift);if(i+delta<0||i+delta>=a.length)return;move(b.dataset.id,b.dataset.group,delta<0?i-1:i+2);return;}
  if(b.dataset.staffAdd){const name=prompt('追加するスタッフの氏名');if(name?.trim())commit('スタッフを追加',()=>state.staff.push({id:'s-'+crypto.randomUUID(),name:name.trim(),role:b.dataset.staffAdd,active:true}));return;}
  if(b.dataset.staffRemove){const s=state.staff.find(s=>s.id===b.dataset.staffRemove);if(active().some(p=>p.assigned[s.role]===s.name))throw Error('担当割に使用中です。個人カードの担当を変更してから外してください。');commit('スタッフを名簿から外す',()=>s.active=false);return;}
  if(b.dataset.importDiff!==undefined){const d=pendingDiff.diffs[Number(b.dataset.importDiff)],binding=d.expected.binding;
   if(sheetDiff(d))throw Error('シーツ交換は部屋・ベッドで設定してください。');
   if(!binding||d.moved)return;
   if(!['bed','name','meal','bath.kind','bath.outbound','bath.change','bath.inbound','assigned.nurse','assigned.rehab','assigned.care'].includes(binding.field))throw Error('この列は取り込めません。');
   commit('Excel側の修正をカードに反映',()=>{const p=byId(binding.id);if(!p?.active)throw Error('現在の入院中のカードにのみ反映できます。');let v=String(d.actual.value??'');
    if(['bath.outbound','bath.change','bath.inbound'].includes(binding.field)){
     if(v==='スト')v='ストレッチャー';
     if(v==='車')v='車椅子';
    }
    if(binding.field==='bed'&&!seed.beds.includes(v))throw Error('登録済みのベッド番号ではありません。');if(binding.field==='bed'&&active().some(x=>x.id!==p.id&&x.bed===v))throw Error('ベッドが重複します。');if(binding.field==='name'&&!v.trim())throw Error('空の氏名は取り込めません。');if(binding.field==='meal'&&!['談話','A','B','経管','禁食'].includes(v))throw Error('食事区分を確認してください。');const path=binding.field.split('.');if(path.length===2)p[path[0]][path[1]]=v;else p[path[0]]=v;});b.disabled=true;b.textContent='反映済み';toast('カードに取り込みました。');return;}
  if(b.id==='accept-overwrite'){const fn=pendingDiff?.continuation;$('#message-dialog').close();if(fn)await fn();return;}
  if(b.dataset.bathRoom){bathRoomDialog(b.dataset.bathRoom,b.dataset.from);return;}
  if(b.id==='swap-beds'){swapBeds();return;}
  if(b.id==='new-person'||b.hasAttribute('data-add-first')){openPerson();return;}
  if(b.id==='undo'){
   if(busy||!undo.length)return;
   const disk=JSON.parse(storage.getItem(KEY)||'null');
   if(disk&&disk.revision!==state.revision)throw Error('別の画面で変更されています。再読み込みしてください。');
   const {previous,baseline}=undo.pop();
   // Ordinary undo leaves the most recent export intact. Switching DBs also
   // switches the comparison baseline belonging to that particular DB.
   if(baseline!==undefined){
    snapshot=baseline;
    pendingDiff=null;
    storage.setItem(SNAP,JSON.stringify(snapshot));
   }
   previous.revision=(state.revision||0)+1;
   previous.updatedAt=new Date().toISOString();
   state=previous;
   storage.setItem(KEY,JSON.stringify(state));
   render();autosave();toast('ひとつ前の状態に戻しました。');return;
  }
  if(b.id==='connect'){if(window.WARD_WEB_MODE){if(confirm('作業フォルダを選び直すために画面を開き直しますか？ 保存状態を確認してから続けてください。'))location.reload();}else await connect();}
  if(b.id==='db-save'||b.hasAttribute('data-save-db'))await saveDB();
  if(b.id==='db-load')$('#db-file').click();
  if(b.id==='export-folder')await exportFiles(true);
  if(b.id==='export-zip')await exportFiles(false);
  if(b.id==='compare-excel')$('#excel-file').click();
 }catch(err){if(err.name!=='AbortError')message('操作を完了できませんでした',`<p>${esc(err.message)}</p>`);}});
 document.addEventListener('change',async e=>{const t=e.target;try{
  if(t.dataset.sheetRoom){
   const n=t.dataset.sheetRoom;
   if(!seed.beds.some(b=>b.startsWith(n+'-'))||!C.sheetDays.includes(t.value))throw Error('部屋と曜日を確認してください。');
   commit(n+'号室のシーツ交換を'+(t.value?t.value+'曜日':'未設定')+'に変更',()=>{state.roomSheetDays[n]=t.value;if(state.sheetDayCandidates)delete state.sheetDayCandidates[n];});
   return;
  }
  if(t.id==='attach-templates'){
   if(!t.files.length)return;
   const info=$('#attach-status');
   info.textContent='原本を確認しています…';t.disabled=true;
   try{
    seed.templates=await window.WARD_WEB_ATTACH(t.files);
    render();toast('Excel原本5冊を確認しました。');
   }catch(e){info.textContent=e.message;t.value='';t.disabled=false;}
   return;
  }
  if(t.id==='report-kind'){reportKind=t.value;render();return;}
  if(['report-year','report-start','report-reference'].includes(t.id)){const next={...reportOptions,[{'report-year':'year','report-start':'startMonth','report-reference':'referenceMonth'}[t.id]]:t.id==='report-reference'?t.value:Number(t.value)};R.validateOptions(next);reportOptions=next;render();return;}
  if(t.dataset.weight){const p=byId(t.dataset.weight),v=t.value.trim();if(!t.validity.valid||(v!==''&&(!Number.isFinite(Number(v))||Number(v)<=0))){t.value=p.weightReferences?.[reportOptions.referenceMonth]??'';throw Error('体重は正の数値で入力してください。');}commit('参照体重を更新',()=>{p.weightReferences=p.weightReferences||{};if(v==='')delete p.weightReferences[reportOptions.referenceMonth];else p.weightReferences[reportOptions.referenceMonth]=Number(v);},false);return;}
  if(t.id==='theme-select'){commit('カラーパレットを変更',()=>{state.settings=state.settings||{};state.settings.themeId=t.value;});applyTheme(t.value);}
  if(t.id==='filter'){filter=t.value;render();}
  if(t.dataset.move&&t.value)move(t.dataset.move,t.value,(state.orders[t.value]||[]).length);
  if(t.dataset.exportKey==='bath'){
   const updated=document.createElement('div');
   updated.innerHTML=exportPage(t.checked);
   $('#export-checks').replaceWith(updated.querySelector('#export-checks'));
   for(const id of ['#export-folder','#export-zip'])$(id).disabled=updated.querySelector(id).disabled;
  }
  if(t.id==='output-date'){outputDate=t.value;render();}
  if(t.dataset.staff){const s=state.staff.find(s=>s.id===t.dataset.staff),old=s.name,n=t.value.trim();if(!n)throw Error('氏名を入力してください。');commit('スタッフ名を更新',()=>{s.name=n;for(const p of state.residents)if(p.assigned[s.role]===old)p.assigned[s.role]=n;});}
 }catch(err){toast(err.message);render();}});
 document.addEventListener('input',e=>{if(e.target.id==='search'){const start=e.target.selectionStart;query=e.target.value;render();$('#search').focus();$('#search').setSelectionRange(start,start);}});
 function dropIndex(card,e,id){if(!card)return null;const i=Number(card.dataset.index);return id.startsWith('staff:')&&e.clientY>=card.getBoundingClientRect().top+card.getBoundingClientRect().height/2?i+1:i;}
 function markDrop(card,e,id){if(!card)return;card.classList.add(id.startsWith('staff:')&&dropIndex(card,e,id)>Number(card.dataset.index)?'drop-after':'drop-before');}
 document.addEventListener('dragstart',e=>{const c=e.target.closest('.sort-card[data-id]');if(!c||c.draggable===false)return;dragId=c.dataset.id;e.dataTransfer.setData('text/plain',dragId);e.dataTransfer.effectAllowed='move';c.classList.add('dragging');});
 document.addEventListener('dragend',()=>{dragId=null;document.querySelectorAll('.dragging,.drop-before,.drop-after,.drag-over').forEach(el=>el.classList.remove('dragging','drop-before','drop-after','drag-over'));});
 document.addEventListener('dragover',e=>{const lane=e.target.closest('[data-drop]');if(!dragId||!acceptsDrop(dragId,lane))return;e.preventDefault();e.dataTransfer.dropEffect='move';document.querySelectorAll('.drop-before,.drop-after,.drag-over').forEach(el=>el.classList.remove('drop-before','drop-after','drag-over'));const card=e.target.closest('.sort-card,.bath-room-move');if(card)markDrop(card,e,dragId);else lane.classList.add('drag-over');});
 document.addEventListener('drop',e=>{const lane=e.target.closest('[data-drop]');if(!dragId||!acceptsDrop(dragId,lane))return;e.preventDefault();const card=e.target.closest('.sort-card,.bath-room-move'),to=lane.dataset.drop,index=card?dropIndex(card,e,dragId):Number(lane.dataset.end??(state.orders[to]||[]).length);try{move(dragId,to,index);}catch(err){toast(err.message);}dragId=null;});
 // A pointer handle also supports touch and embedded browsers without native HTML drag.
 let pointerDrag=null;
 // Pointer capture prevents the browser's native edge scrolling.
 function placementDrag(p){
  if(pointerDrag!==p||!p.card.isConnected)return;
  const target=document.elementFromPoint(p.cx,p.cy);
  const list=target?.closest('.lane>.lane-list,.unassigned>.lane-list');
  const board=target?.closest('.board');
  function speed(pos,start,end){
   const edge=Math.min(42,(end-start)/4);
   return Math.round(13*(Math.max(0,pos-end+edge)-Math.max(0,start+edge-pos))/edge);
  }
  if(list){
   const r=list.getBoundingClientRect();
   list.scrollTop+=speed(p.cy,r.top,r.bottom);
  }
  if(board&&board.scrollWidth>board.clientWidth){
   const r=board.getBoundingClientRect();
   board.scrollLeft+=speed(p.cx,r.left,r.right);
  }
  p.frame=requestAnimationFrame(()=>placementDrag(p));
 }
 document.addEventListener('pointerdown',e=>{
  const handle=e.target.closest('.handle'),card=handle?.closest('.sort-card[data-id]');if(!card||e.button!==0)return;
  e.preventDefault();pointerDrag={id:card.dataset.id,x:e.clientX,y:e.clientY,card,started:false};handle.setPointerCapture?.(e.pointerId);
 });
 document.addEventListener('pointermove',e=>{
  if(!pointerDrag)return;const p=pointerDrag;if(!p.started&&Math.hypot(e.clientX-p.x,e.clientY-p.y)<5)return;p.started=true;p.card.classList.add('dragging');if(!p.ghost){p.ghost=p.card.cloneNode(true);p.ghost.classList.add('drag-ghost');p.ghost.style.width=p.card.offsetWidth+'px';document.body.appendChild(p.ghost);}p.ghost.style.left=(e.clientX+12)+'px';p.ghost.style.top=(e.clientY+12)+'px';
  document.querySelectorAll('.drop-before,.drop-after,.drag-over').forEach(el=>el.classList.remove('drop-before','drop-after','drag-over'));
  const target=document.elementFromPoint(e.clientX,e.clientY),lane=target?.closest('[data-drop]'),card=target?.closest('.sort-card,.bath-room-move');
  if(acceptsDrop(p.id,lane)){if(card)markDrop(card,e,p.id);else lane.classList.add('drag-over');}
  if($('#main').classList.contains('placement')){
   p.cx=e.clientX;p.cy=e.clientY;
   if(!p.frame)placementDrag(p);
  }else if(e.clientY>window.innerHeight-45)window.scrollBy(0,20);else if(e.clientY<45)window.scrollBy(0,-20);
 });
 document.addEventListener('pointerup',e=>{
  if(!pointerDrag)return;const p=pointerDrag;pointerDrag=null;p.ghost?.remove();p.card.classList.remove('dragging');
  document.querySelectorAll('.drop-before,.drop-after,.drag-over').forEach(el=>el.classList.remove('drop-before','drop-after','drag-over'));
  if(!p.started)return;const target=document.elementFromPoint(e.clientX,e.clientY),lane=target?.closest('[data-drop]'),card=target?.closest('.sort-card,.bath-room-move');if(!acceptsDrop(p.id,lane))return;
  const group=lane.dataset.drop;try{move(p.id,group,card?dropIndex(card,e,p.id):Number(lane.dataset.end??(state.orders[group]||[]).length));}catch(err){toast(err.message);}
 });
 document.addEventListener('pointercancel',()=>{pointerDrag?.ghost?.remove();pointerDrag=null;document.querySelectorAll('.dragging,.drop-before,.drop-after,.drag-over').forEach(el=>el.classList.remove('dragging','drop-before','drop-after','drag-over'));});
 $('#db-file').onchange=async e=>{const f=e.target.files[0];try{if(!f)return;const incoming=C.validateImport(JSON.parse(await f.text()));if(!confirm(`${incoming.residents.length}人分のカードDBを読み込みます。現在のDBをバックアップして切り替えますか？`))return;download('読込前カードDB.json',JSON.stringify({...state,outputBaseline:snapshot},null,2),'application/json');restoreState(incoming,'カードDBを読み込み');toast('カードDBを読み込みました。');}catch(err){message('読み込めませんでした',`<p>${esc(err.message)}</p>`);}finally{e.target.value='';}};
 $('#excel-file').onchange=async e=>{try{let diffs=[],missing=[];for(const f of e.target.files){const key=Object.keys(seed.meta).find(k=>seed.meta[k].filename===f.name);if(!key){missing.push(f.name+'：対象外');continue;}if(!snapshot[key]){missing.push(f.name+'：前回出力の記録なし');continue;}diffs.push(...differences(key,await E.read(new Uint8Array(await f.arrayBuffer())),snapshot[key]));}if(diffs.length)showDiff(diffs);else message('Excelの変更確認',`<p>${missing.length?esc(missing.join(' / ')):'管理対象セルに変更はありませんでした。'}</p>`);}catch(err){message('比較できませんでした',`<p>${esc(err.message)}</p>`);}finally{e.target.value='';}};
 window.addEventListener('hashchange',route);window.addEventListener('storage',e=>{if(e.key===KEY)toast('別の画面で更新されています。再読み込みして最新データを表示してください。');});
 if(window.WARD_WEB_START&&window.WARD_WEB_START!=='existing'&&location.hash)location.replace('#cards');
 route();if(blocked)message('保存データを読み込めませんでした','<p>元データを表示しています。ブラウザ内の既存データは上書きしていません。保存済みのカードDBを読み込んでください。</p>');
 if(document.modelContext?.registerTool){try{document.modelContext.registerTool({name:'show_ward_card',title:'個人カードを開く',description:'指定した管理IDの個人カードを編集画面で開きます。保存はしません。',inputSchema:{type:'object',properties:{id:{type:'string'}},required:['id'],additionalProperties:false},execute:({id})=>{if(!byId(id))throw Error('カードが見つかりません。');openPerson(id);return {opened:true};}});}catch{}}
})();
