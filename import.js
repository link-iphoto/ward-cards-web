// Build a fresh ledger from the selected workbooks. Never write to the sources
// or use their row numbers as persistent card identifiers.
(function(root){
 'use strict';
 const roles=[['nurse','C','A'],['rehab','D','G'],['care','E','D']];
 const lanes=[['bath-mon-am','月木am'],['bath-mon-pm','月木pm'],['bath-tue-am','火金am'],['bath-tue-pm','火金pm']];
 const id=()=>crypto.randomUUID();
 const text=(cells,ref)=>{
  const v=cells[ref]?.value;
  return typeof v==='string'||Number.isFinite(v)?String(v).trim():'';
 };
 const normalizeBed=v=>v.normalize('NFKC').replace(/[‐‑–−]/g,'-').replace(/\s/g,'');
 // Normalization is for detecting ambiguous spellings only. Assignment always
 // requires the unmodified (trimmed) name to match as well.
 const nameKey=name=>name.normalize('NFKC').replace(/\s/g,'');
 const expand=v=>v==='スト'?'ストレッチャー':v==='車'?'車椅子':v==='杖'?'杖歩行':v==='歩行器歩行'?'歩行器':v;

 function fromExcel(books,config){
  const C=root.WardCore;
  function cells(key,sheet){
   const data=books[key]?.sheets?.[sheet]?.cells;
   if(!data)throw Error('「'+sheet+'」シートが見つかりません。Excel原本を確認してください。');
   return data;
  }
  const orders=Object.fromEntries(Object.keys(C.GROUPS).map(key=>[key,[]]));
  const residents=[],staff=[],issues=[],warnings=[];
  const db={schemaVersion:1,revision:1,residents,staff,issues,orders,history:[]};
  const roster=cells('care','患者一覧'),list=cells('care','リスト');
  const byBed=new Map(),byName=new Map(),checks=new Map(),orphans=[],listedBeds=new Set();
  function check(p,reason){
   if(!checks.has(p))checks.set(p,new Set());
   checks.get(p).add(reason);
  }
  // The lightweight Excel reader exposes both missing and empty formula
  // results as ''. Shared formulas can even have an empty formula field.
  // Only a cached string result can explicitly represent a vacant name.
  const formulas=new Set(),emptyStrings=new Set();
  for(const [,attrs,body] of (books.care.sheets['患者一覧'].xml||'').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){
   const ref=attrs.match(/\br="(B\d+)"/)?.[1];
   if(!ref||!/<f\b/.test(body||''))continue;
   formulas.add(ref);
   if(/\bt="str"/.test(attrs)&&/<v\b[^>]*>\s*<\/v>/.test(body))emptyStrings.add(ref);
  }
  for(let r=2;r<=config.beds.length+1;r++){
   const ref='B'+r,name=text(roster,ref),bed=normalizeBed(text(roster,'A'+r));
   if(config.beds.includes(bed)){
    if(listedBeds.has(bed))throw Error('患者一覧の'+r+'行目のベッド番号が重複しています。');
    listedBeds.add(bed);
   }
   if(!name){
    if(Number.isNaN(roster[ref]?.value)||((formulas.has(ref)||roster[ref]?.formula)&&!emptyStrings.has(ref)))
     throw Error('患者一覧の'+ref+'の計算結果を読み取れません。Excelで再計算して保存してください。');
    if(roles.some(([,col])=>text(roster,col+r)))orphans.push('患者一覧 '+ref+' の担当');
    continue;
   }
   if(!config.beds.includes(bed)||typeof roster[ref].value!=='string'||
      /^(?:0|空床|空室|空き|患者名|氏名|[-ー－―]+|#N\/A|#REF!|#VALUE!)$/.test(name))
    throw Error('患者一覧の'+r+'行目のベッド番号・氏名またはベッドの重複を確認してください。');
   const p={id:'r-'+id(),bed,name,active:true,meal:'',nameColor:'black',gender:'',note:'',
    assigned:Object.fromEntries(roles.map(([role,col])=>[role,text(roster,col+r)])),
    bathEligible:true,careEligible:true,balloon:false,portable:false,toilet:false,
    bath:{kind:'',sheets:'',outbound:'',change:'',inbound:''}};
   residents.push(p);
   byBed.set(bed,p);
   const key=nameKey(name);
   if(!byName.has(key))byName.set(key,[]);
   byName.get(key).push(p);
  }
  if(!residents.length)throw Error('排泄チェック表の「患者一覧」に氏名がありません。新規の場合は空の台帳を選んでください。');
  for(const ref of Object.keys(roster)){
   if(/^B\d+$/.test(ref)&&Number(ref.slice(1))>config.beds.length+1&&text(roster,ref))
    throw Error('患者一覧の対応行数を超えています。'+ref+'を確認してください。');
  }
  for(const [role,,col] of roles){
   const names=new Set();
   for(let r=2;r<=16;r++){
    const name=text(list,col+r);
    if(!name)continue;
    if(names.has(name))throw Error('スタッフの「リスト」に同じ職種で重複する名前があります。'+col+r+'を確認してください。');
    names.add(name);
   }
   const listed=new Set(names);
   for(const p of residents){
    const name=p.assigned[role];
    if(name&&!listed.has(name)){
     names.add(name);
     check(p,'担当者がリストにありません');
    }
   }
   if(names.size>15)throw Error('担当者を含めるとスタッフが職種ごとの上限15人を超えます。「リスト」と「患者一覧」を確認してください。');
   for(const name of names)staff.push({id:'s-'+id(),name,role,active:true});
  }

  // A location alone never establishes identity. A disagreement stays visible
  // on the review screen and is never used to populate another card.
  const food=cells('food','元データ'),map=cells('map','２階');
  for(const {bed,cell,mealCell} of config.slots){
   const p=byBed.get(bed),foodName=text(food,cell),mapName=text(map,cell);
   if(!p){
    if(foodName)orphans.push('食事 '+cell);
    if(mapName)orphans.push('マップ '+cell);
    continue;
   }
   if(mapName&&mapName!==p.name)check(p,'病棟マップ '+cell+' の氏名が不一致');
   if(byName.get(nameKey(p.name)).length!==1){
    check(p,'同姓同名のため各用紙との照合が必要');
    continue;
   }
   const meal=text(food,mealCell).normalize('NFKC');
   if(foodName===p.name&&['談話','A','B','経管','禁食'].includes(meal))p.meal=meal;
   else check(p,'食事 '+cell+' の氏名・食事区分を確認');
  }

  function match(name,location){
   const candidates=byName.get(nameKey(name))||[];
   if(candidates.length===1&&candidates[0].name===name)return candidates[0];
   for(const p of candidates)check(p,location+' の氏名を確認');
   if(!candidates.length)orphans.push(location);
   return null;
  }
  // Do not let the first occurrence win if a person appears twice.
  function uniqueRows(rows){
   const counts=new Map();
   for(const {name} of rows){
    const key=nameKey(name);
    counts.set(key,(counts.get(key)||0)+1);
   }
   return rows.filter(row=>{
    if(!row.p)return false;
    if(counts.get(nameKey(row.name))>1){check(row.p,row.location+' の氏名が重複');return false;}
    if(!row.valid){check(row.p,row.location+' の位置・設定が不一致');return false;}
    return true;
   });
  }
  const bathRows=[];
  for(const [group,sn] of lanes){
   const sheet=cells('bath',sn);
   let room='',blanks=0;
   for(let r=3;r<=24;r++){
    const name=text(sheet,'B'+r);
    if(!name){room='';blanks++;continue;}
    const location=sn+' B'+r,p=match(name,location);
    const visible=normalizeBed(text(sheet,'A'+r)),helper=normalizeBed(text(sheet,'M'+r));
    room=visible||helper||room;
    const kind=text(sheet,'E'+r);
    const bath={kind,sheets:text(sheet,'D'+r),outbound:expand(text(sheet,'H'+r)),
     change:expand(text(sheet,'I'+r)),inbound:expand(text(sheet,'J'+r))};
    const valid=(!room||C.room(p)===room)&&(!helper||helper===room)&&kind!=='ストレッチャー'&&
     !['A','M','D','E','H','I','J'].some(col=>Number.isNaN(sheet[col+r]?.value));
    bathRows.push({p,name,group,location,blanks,bath,valid});
   }
  }
  const seenBlanks=new Map();
  for(const {p,group,blanks,bath} of uniqueRows(bathRows)){
   const arr=orders[group];
   // Unmatched entries must not consume another slot as a manual spacer.
   for(let n=seenBlanks.get(group)||0;n<blanks;n++)arr.push('blank:bath:'+id());
   seenBlanks.set(group,blanks);
   arr.push(p.id);
   p.bath=bath;
  }

  const care=cells('care','排泄ケアチェック'),careRows=[];
  for(const [group,cols] of [['care-A','ABCEFG'],['care-B','IJKMNO']]){
   for(let r=11;r<11+C.GROUPS[group].cap;r++){
    const [bed,name,remark,...marks]=[...cols].map(c=>text(care,c+r));
    if(!name)continue;
    const location='排泄 '+cols[1]+r,p=match(name,location);
    const occupant=byBed.get(normalizeBed(bed));
    if(occupant&&occupant!==p)check(occupant,location+' のベッドと氏名が不一致');
    const valid=p&&group==='care-'+C.roomGroup(p)&&occupant===p&&
     ![...cols].some(col=>Number.isNaN(care[col+r]?.value));
    careRows.push({p,name,group,location,r,remark,marks,valid});
   }
  }
  let previous=null;
  for(const row of uniqueRows(careRows)){
   const {p,group,location,r,remark,marks}=row;
   const arr=orders[group];
   // Interior blank rows within one room are unambiguous. Other empty rows
   // can be vacant beds, so the existing export planner fills them itself.
   if(previous&&previous.group===group&&C.room(previous.p)===C.room(p)){
    for(let i=previous.r+1;i<r;i++){
     if(!text(care,(group==='care-A'?'B':'J')+i))arr.push('blank:care:'+C.room(p)+':'+id());
    }
   }
   previous=row;
   arr.push(p.id);
   const flags={balloon:remark.includes('バルーン'),portable:remark.split('・').includes('P'),toilet:marks.every(m=>m==='T')};
   const expected=C.careCells(flags);
   if(expected.remark===remark&&expected.checks.every((m,i)=>m===marks[i]))Object.assign(p,flags);
   else check(p,location+' の備考・チェック欄を手動で設定');
  }
  for(const [key,sn] of [['A','Ａグループ'],['B','Ｂグループ']]){
   const sheet=cells('laundry',sn);
   const expected=residents.filter(p=>C.roomGroup(p)===key).sort((a,b)=>a.bed.localeCompare(b.bed,undefined,{numeric:true}));
   const fixed=config.beds.filter(b=>C.roomGroup({bed:b})===key).sort((a,b)=>a.localeCompare(b,undefined,{numeric:true})).map(b=>byBed.get(b));
   const rows=[];
   for(let i=0;i<30;i++){
    const name=text(sheet,'B'+(i+5));
    if(!name)continue;
    const location='洗濯 '+key+'組 B'+(i+5),p=match(name,location);
    if(p)rows.push({p,i,location});
   }
   // Accept both older compact sheets and the fixed-bed export with vacant rows.
   const matches=layout=>rows.filter(({p,i})=>p===layout[i]).length;
   const layout=matches(fixed)>=matches(expected)?fixed:expected;
   for(const {p,i,location} of rows)if(p!==layout[i])check(p,location+' とベッド順が不一致');
  }
  for(const [p,reasons] of checks){
   issues.push({id:'q-'+id(),kind:'check',residentId:p.id,text:p.bed+' の設定を確認してください。',source:[...reasons].join(' ／ ')});
  }
  if(orphans.length)warnings.push('患者一覧と照合できないため未取込 '+orphans.length+'件（'+orphans.slice(0,3).join('、')+(orphans.length>3?' ほか':'')+'）。');
  if(issues.length)warnings.push('「取込内容の確認」で'+issues.length+'人の設定を確認してください。');
  if(residents.some(p=>p.balloon))warnings.push('バルーンの表示がある行はTTTの併用を判別できません。個人カードで確認してください。');
  const result=C.validateImport(db);
  const missing=C.problems(result,config.beds).filter(q=>q.type==='missing').length;
  if(missing)warnings.push('入浴・排泄の未配置が'+missing+'件あります。対象外の方は個人カードで設定してください。');
  if(C.pendingSheetRooms(result).length)warnings.push('「部屋・ベッド」でシーツ交換曜日の要確認を解消してください。');
  return {db:result,warnings};
 }
 root.WardImport={fromExcel};
})(globalThis);
