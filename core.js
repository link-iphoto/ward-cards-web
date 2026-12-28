(function (root) {
  'use strict';
  const GROUPS = {
    'bath-mon-am': {label:'月・木 午前', family:'bath', cap:22},
    'bath-mon-pm': {label:'月・木 午後', family:'bath', cap:22},
    'bath-tue-am': {label:'火・金 午前', family:'bath', cap:22},
    'bath-tue-pm': {label:'火・金 午後', family:'bath', cap:22},
    'care-A': {label:'Aグループ', family:'care', cap:28},
    'care-B': {label:'Bグループ', family:'care', cap:30},
    'laundry-A': {label:'Aグループ', family:'laundry', cap:30},
    'laundry-B': {label:'Bグループ', family:'laundry', cap:30}
  };
  const copy = x => JSON.parse(JSON.stringify(x));
  const isBathBlank = id => typeof id==='string' && id.startsWith('blank:bath:');
  const isCareBlank = id => typeof id==='string' && /^blank:care:\d+:/.test(id);
  const careBlankRoom = id => isCareBlank(id)?id.split(':')[2]:'';
  function roomGroup(p) {const n=Number(String(p.bed||'').split('-')[0]);return n>=215&&n<=222?'A':(n>=202&&n<=213)||[223,225].includes(n)?'B':'';}
  const bathKeys=Object.keys(GROUPS).filter(key=>GROUPS[key].family==='bath');
  function checkCapacity(key,rows){
    const {cap,label}=GROUPS[key];
    if(rows.length>cap)throw Error(`${label}は空白行を含めて${cap}行までです。空き枠を確認してください。`);
  }
  function moveBathRoom(s,number,from,to){
    if(!bathKeys.includes(from)||!bathKeys.includes(to)||from===to)throw Error('別の入浴枠を選択してください。');
    const members=new Set(s.residents.filter(p=>eligible(p,'bath')&&room(p)===String(number)).map(p=>p.id));
    const rows=s.orders[from].filter(id=>members.has(id));
    if(!rows.length)throw Error('この入浴枠に該当する部屋の方がいません。');
    const moving=new Set(rows);
    const count=bathKeys.flatMap(k=>s.orders[k]).filter(id=>moving.has(id)).length;
    if(count!==moving.size)throw Error('入浴配置に重複があります。個別の配置を確認してください。');
    const target=s.orders[to].slice();
    const last=target.findLastIndex(id=>members.has(id));
    target.splice(last<0?target.length:last+1,0,...rows);
    checkCapacity(to,target);
    s.orders[from]=s.orders[from].filter(id=>!moving.has(id));
    s.orders[to]=target;
  }
  // Decide both sides of a swap against the original slots, never a half-applied move.
  function bedMoves(s,previous){
    const plans=[];
    const prior=new Map(previous.residents.map(p=>[p.id,p]));
    const slots=p=>bathKeys.flatMap(key=>previous.orders[key].filter(id=>id===p.id).map(()=>key));
    for(const p of s.residents){
      const old=prior.get(p.id);
      if(!p.active||!old?.active||room(old)===room(p))continue;
      const warnings=[];
      const plan={id:p.id,number:room(p),warnings};
      plans.push(plan);
      if(eligible(p,'care')){
        if(old.careEligible&&previous.orders['care-'+roomGroup(old)]?.includes(p.id))plan.care='care-'+roomGroup(p);
        else warnings.push(`${p.bed} の排泄は未配置です。`);
      }
      if(!p.bathEligible){
        warnings.push(`${p.bed} は入浴対象外です。`);
        continue;
      }
      const source=slots(old);
      const occupants=previous.residents.filter(q=>q.active&&room(q)===plan.number);
      const other=occupants.find(q=>q.bed===p.bed);
      let reason='';
      if(!old.bathEligible||source.length!==1)reason='元の入浴枠が確定していない';
      else if(other){
        // Even in a split room an occupied bed identifies one specific slot.
        const target=slots(other);
        if(other.bathEligible&&target.length===1){
          plan.bath=target[0];
          plan.partner=other.id;
        }else reason='交換相手の入浴枠が確定していない';
      }else if(!occupants.length)plan.bath=source[0];
      else{
        const targets=new Set(occupants.filter(q=>q.bathEligible).flatMap(slots));
        if(targets.size===1)plan.bath=[...targets][0];
        else reason=targets.size?'同室の入浴枠が分かれている':'同室の入浴枠がない';
      }
      if(reason)warnings.push(`${p.bed} は${reason}ため、入浴を未配置にします。入浴配置で枠を指定してください。`);
    }
    return plans;
  }
  function bedMoveWarnings(s,previous){return bedMoves(s,previous).flatMap(plan=>plan.warnings);}
  function applyBedMoves(s,plans){
    if(!plans.length)return;
    const moving=new Set(plans.map(plan=>plan.id));
    const byId=new Map(s.residents.map(p=>[p.id,p]));
    for(const plan of plans){
      const person=byId.get(plan.id),side=roomGroup(person);
      if(side&&['A','B'].includes(person.meal))person.meal=side;
    }
    const orders={...s.orders};
    for(const key of bathKeys){
      const original=orders[key],rows=[];
      const arrivals=plans.filter(plan=>plan.bath===key).map(plan=>{
        const last=original.findLastIndex(id=>!moving.has(id)&&room(byId.get(id))===plan.number);
        // Keep a vacated group's position if the departing person was its only member.
        const anchor=last>=0?last:original.indexOf(plan.partner);
        return {id:plan.id,after:anchor<0?original.length:anchor};
      });
      for(let i=0;i<=original.length;i++){
        if(i<original.length&&!moving.has(original[i]))rows.push(original[i]);
        for(const arrival of arrivals)if(arrival.after===i)rows.push(arrival.id);
      }
      orders[key]=rows;
      checkCapacity(key,orders[key]);
    }
    for(const key of ['care-A','care-B']){
      const rows=orders[key].filter(id=>!moving.has(id));
      rows.push(...plans.filter(plan=>plan.care===key).map(plan=>plan.id));
      checkCapacity(key,rows);
      orders[key]=rows;
    }
    s.orders=orders;
  }
  // Stable room sort places incoming care rows after existing members and manual blanks.
  function syncRoomGroups(s,previous) {
    if(previous)applyBedMoves(s,bedMoves(s,previous));
    for(const family of ['care','laundry']) {
      const moved={A:[],B:[]};
      for(const side of ['A','B'])s.orders[family+'-'+side]=s.orders[family+'-'+side].filter(id=>{
        const p=s.residents.find(p=>p.id===id),target=p&&roomGroup(p);
        if(target&&target!==side){moved[target].push(id);return false;}return true;
      });
      for(const side of ['A','B'])s.orders[family+'-'+side].push(...moved[side]);
    }
    const byId=id=>s.residents.find(p=>p.id===id);
    for(const p of s.residents)if(p.bath?.kind==='ストレッチャー')p.bath.kind='ミスト';
    for(const side of ['A','B']){
      s.orders['care-'+side].sort((a,b)=>(careBlankRoom(a)||room(byId(a))).localeCompare(careBlankRoom(b)||room(byId(b)),undefined,{numeric:true}));
      const pending=s.orders['laundry-'+side].filter(id=>id.startsWith('?'));
      s.orders['laundry-'+side]=s.residents.filter(p=>eligible(p,'laundry')&&roomGroup(p)===side).sort((a,b)=>a.bed.localeCompare(b.bed,undefined,{numeric:true})).map(p=>p.id).concat(pending);
    }
    // Automatic reordering can add rows alongside unresolved imports.
    for(const key of Object.keys(GROUPS))checkCapacity(key,s.orders[key]);
    return s;
  }
  function room(p){return p?String(p.bed||'').split('-')[0]:'未確認';}
  function eligible(p,family) {return p.active && (family==='bath'?p.bathEligible:family==='care'?p.careEligible:true);}
  function move(state,id,to,index) {
    const p=state.residents.find(p=>p.id===id); const family=GROUPS[to]?.family || to.replace('unassigned-','');
    const blank=isBathBlank(id)||isCareBlank(id), targetRoom=isCareBlank(id)?careBlankRoom(id):room(p);
    if ((!p && !blank) || (isBathBlank(id) && family!=='bath') || (isCareBlank(id) && family!=='care') || !['bath','care','laundry'].includes(family) || (p && !eligible(p,family))) throw Error('この配置の対象者ではありません。');
    if(blank&&!GROUPS[to])throw Error('空白行は未配置に移動できません。削除は行の「×」を使ってください。');
    if(GROUPS[to]&&family==='care'&&!to.endsWith('-'+roomGroup({bed:targetRoom+'-1'})))throw Error('この部屋は別のグループです。');
    if(GROUPS[to]&&family==='laundry'&&!to.endsWith('-'+roomGroup(p)))throw Error('この部屋は別のグループです。');
    if(family==='laundry')throw Error('洗濯表は部屋・ベッド番号の昇順固定です。個人カードでベッドを変更してください。');
    if(family==='care'&&GROUPS[to]){
      const a=state.orders[to],indices=a.map((x,i)=>(careBlankRoom(x)||room(state.residents.find(p=>p.id===x)))===targetRoom?i:-1).filter(i=>i>=0);
      if(indices.length&&(index<indices[0]||index>indices[indices.length-1]+1))throw Error('排泄チェックは同じ部屋の中だけで順番を変更できます。');
    }
    const before=copy(state.orders);
    const old=(state.orders[to]||[]).indexOf(id);
    for (const [key,g] of Object.entries(GROUPS)) if(g.family===family) state.orders[key]=state.orders[key].filter(x=>x!==id);
    if (GROUPS[to]) {
      if(old>=0 && old<index) index--;
      const a=state.orders[to];a.splice(Math.max(0,Math.min(index,a.length)),0,id);
      if(a.length>GROUPS[to].cap){state.orders=before;throw Error(`${GROUPS[to].label}は用紙の上限${GROUPS[to].cap}人です。別の枠へ移動してください。`);}
    }
  }
  function moveStaff(state,id,role,index) {
    const staff=state.staff.find(s=>s.id===id&&s.active);
    if(!staff||staff.role!==role)throw Error('同じ職種の中で並べ替えてください。');
    const members=state.staff.filter(s=>s.active&&s.role===role),old=members.findIndex(s=>s.id===id);
    if(old<index)index--;
    state.staff=state.staff.filter(s=>s.id!==id);
    const remaining=state.staff.filter(s=>s.active&&s.role===role),target=remaining[Math.max(0,Math.min(index,remaining.length))];
    const at=target?state.staff.indexOf(target):(remaining.length?state.staff.indexOf(remaining.at(-1))+1:state.staff.length);
    state.staff.splice(at,0,staff);
  }
  function resolve(state,issueId,targetId,adoptName=false) {
    const q=state.issues.find(x=>x.id===issueId);if(!q || q.resolved)throw Error('確認項目が見つかりません。');
    if(q.kind==='link') {
      const p=state.residents.find(p=>p.id===targetId && p.active);if(!p)throw Error('対応する患者を選んでください。');
      const family=GROUPS[q.group]?.family;
      if(q.group&&(!family||!eligible(p,family)))throw Error('このカードは配置の対象外です。個人カードの設定を確認してください。');
      if(family&&family!=='laundry'&&Object.keys(GROUPS).some(k=>GROUPS[k].family===family&&state.orders[k].includes(p.id)))
        throw Error('この用紙に配置済みです。現在の配置とひも付け先を確認してください。');
      const payload=copy(q.payload||{});
      if(payload.bath){
        const n=room(p);
        if(Object.hasOwn(payload.bath,'sheets')&&/^\d+$/.test(n)){
          migrateRooms(state);
          const day=legacyDay(payload.bath.sheets),existing=state.roomSheetDays[n]??'';
          if(existing!==day){
            state.sheetDayCandidates??={};
            const candidates=state.sheetDayCandidates[n]||[existing];
            state.sheetDayCandidates[n]=[...new Set([...candidates,day].filter(d=>sheetDays.includes(d)))];
            state.roomSheetDays[n]=null;
          }
          if(p.bath.sheets)delete payload.bath.sheets;
        }
        p.bath={...p.bath,...payload.bath};
      }
      if(payload.assigned)p.assigned={...p.assigned,...payload.assigned};
      for(const key of ['nameColor','balloon','portable','toilet','meal']){
        if(Object.hasOwn(payload,key))p[key]=payload[key];
      }
      if(payload.nameColor)p.gender={red:'female',blue:'male',black:''}[payload.nameColor]||'';
      if(adoptName)p.name=q.sourceName;
      if(q.group?.startsWith('laundry-'))state.orders[q.group]=state.orders[q.group].filter(id=>id!==p.id);
      if(q.group)state.orders[q.group]=state.orders[q.group].map(x=>x==='?'+q.id?p.id:x);
      q.targetId=p.id;
    }
    q.resolved=true;
  }
  function problems(state,beds) {
    const out=[];const ids=new Set();const occupied=new Map();
    for(const number of pendingSheetRooms(state)){
      out.push({type:'sheets',text:number+'号室のシーツ交換曜日を確認してください。'});
    }
    for(const p of state.residents) {
      if(ids.has(p.id))out.push({type:'error',text:'カードIDが重複しています。'});ids.add(p.id);
      if(!p.active)continue;
      if(!p.name?.trim())out.push({type:'error',text:'氏名が空のカードがあります。',id:p.id});
      if(!beds.includes(p.bed))out.push({type:'error',text:`${p.name}：ベッドを設定してください。`,id:p.id});
      if(occupied.has(p.bed))out.push({type:'error',text:`${p.bed}：ベッドが重複しています。`,id:p.id});occupied.set(p.bed,p.id);
      if(!['談話','A','B','経管','禁食'].includes(p.meal))out.push({type:'error',text:`${p.name}：食事区分を設定してください。`,id:p.id});
    }
    for(const q of state.issues)if(!q.resolved)out.push({type:'import',text:q.text,issueId:q.id});
    for(const family of ['bath','care','laundry']) {
      const seen=new Set();
      for(const [key,g] of Object.entries(GROUPS))if(g.family===family){
        const a=state.orders[key]||[];
        if(a.length>g.cap)out.push({type:'error',text:`${g.label}：用紙の人数上限を超えています。`});
        for(const id of a){
          if(id.startsWith('?')||isBathBlank(id)||isCareBlank(id))continue;
          if(seen.has(id))out.push({type:'error',text:`${family}：カードが重複しています。`,id});seen.add(id);
          const p=state.residents.find(p=>p.id===id);
          if(!p || !eligible(p,family))out.push({type:'error',text:`${g.label}に対象外のカードがあります。`,id});
        }
      }
      for(const p of state.residents)if(eligible(p,family)&&!seen.has(p.id))out.push({type:'missing',family,text:`${p.name}：${{bath:'入浴',care:'排泄',laundry:'洗濯'}[family]}が未配置です。`,id:p.id});
    }
    return out;
  }
  const statuses={admitted:'入院中',discharged:'退院',deceased:'退院（死亡）',hidden:'非表示'};
  const sheetDays=['','月','火','水','木','金','土','日'];
  const changeDefaults=['','ストレッチャー','車椅子','椅子'];
  function statusOf(p){return p.status??(p.active?'admitted':'hidden');}
  function setStatus(p,status){
    if(!Object.hasOwn(statuses,status))throw Error('状態を選択してください。');
    const before=statusOf(p);
    if(before!==status){
      p.statusHistory??=[];
      p.statusHistory.push({from:before,to:status,at:new Date().toISOString()});
    }
    p.status=status;
    p.active=status==='admitted';
  }
  function changeChoices(s){
    return [...new Set([...changeDefaults,...(s.changeOptions||[]),
      ...s.residents.map(p=>p.bath.change).filter(v=>typeof v==='string'&&v.trim())])];
  }
  function legacyDay(value){
    const v=String(value??'').trim();
    return v.replace(/^([月火水木金土日])曜(日)?$/,'$1');
  }
  // Freeze the legacy consensus before any bed change. null needs a decision,
  // whereas an explicit empty string is a valid room setting.
  function migrateRooms(s){
    if(s.roomSheetDays!==undefined){
      if(!s.roomSheetDays||typeof s.roomSheetDays!=='object'||Array.isArray(s.roomSheetDays)||
        Object.entries(s.roomSheetDays).some(([k,v])=>!/^\d+$/.test(k)||(v!==null&&!sheetDays.includes(v))))
        throw Error('部屋のシーツ交換曜日を確認してください。');
      if(s.sheetDayCandidates!==undefined&&(!s.sheetDayCandidates||typeof s.sheetDayCandidates!=='object'||
        Object.values(s.sheetDayCandidates).some(days=>!Array.isArray(days)||days.some(day=>!sheetDays.includes(day)))))
        throw Error('旧設定の曜日を確認してください。');
      return;
    }
    s.roomSheetDays={};
    delete s.sheetDayCandidates;
    const legacy=new Map();
    for(const p of s.residents){
      const n=room(p);
      if(!p.active||!/^\d+$/.test(n))continue;
      if(!legacy.has(n))legacy.set(n,new Set());
      legacy.get(n).add(legacyDay(p.bath.sheets));
    }
    for(const [n,values] of legacy){
      const [v]=values;
      s.roomSheetDays[n]=values.size===1&&sheetDays.includes(v)?v:null;
      if(s.roomSheetDays[n]===null){
        s.sheetDayCandidates??={};
        s.sheetDayCandidates[n]=[...values].filter(day=>sheetDays.includes(day));
      }
    }
  }
  function pendingSheetRooms(s){
    return [...new Set(s.residents.filter(p=>eligible(p,'bath')&&s.roomSheetDays?.[room(p)]===null).map(room))];
  }
  function sheetDay(s,p){
    if(!p)return '';
    if(s.roomSheetDays===undefined)migrateRooms(s);
    return s.roomSheetDays[room(p)]||'';
  }
  function migrateCards(s){
    if(s.changeOptions!==undefined&&(!Array.isArray(s.changeOptions)||s.changeOptions.some(v=>typeof v!=='string'||!v.trim())))
      throw Error('更衣の選択肢を確認してください。');
    const excluded=new Set();
    for(const p of s.residents){
      const status=statusOf(p);
      if(!Object.hasOwn(statuses,status)||p.active!==(status==='admitted')||
        (p.statusHistory!==undefined&&(!Array.isArray(p.statusHistory)||p.statusHistory.some(h=>!h||
          !Object.hasOwn(statuses,h.from)||!Object.hasOwn(statuses,h.to)||!Number.isFinite(Date.parse(h.at))))))
        throw Error('入院状態とカードの有効設定を確認してください。');
      p.status=status;
      if(!p.active)excluded.add(p.id);
    }
    for(const key of Object.keys(GROUPS))s.orders[key]=s.orders[key].filter(id=>!excluded.has(id));
    migrateRooms(s);
    // Old output baselines can still point at a person's sheet day.
    for(const cells of Object.values(s.outputBaseline?.bath||{})){
      for(const cell of Object.values(cells))if(cell?.binding?.field==='bath.sheets')delete cell.binding;
    }
    return s;
  }
  function validateImport(s) {
    if(!s || s.schemaVersion!==1 || !Array.isArray(s.residents) || !Array.isArray(s.staff) || !s.orders || !Array.isArray(s.issues))throw Error('このアプリのカードDBではありません。');
    if(s.residents.length>500 || s.staff.length>500)throw Error('データ件数が上限を超えています。');
    const ids=new Set();
    for(const p of s.residents){
      if(typeof p.id!=='string'||ids.has(p.id)||typeof p.name!=='string'||typeof p.bed!=='string'||!p.bath||!p.assigned)throw Error('カードの形式が正しくありません。');ids.add(p.id);
      if(p.weightReferences!==undefined&&(p.weightReferences===null||Array.isArray(p.weightReferences)||typeof p.weightReferences!=='object'||Object.entries(p.weightReferences).some(([month,value])=>!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)||typeof value!=='number'||!Number.isFinite(value)||value<=0)))throw Error('参照体重の形式が正しくありません。');
      for(const key of ['active','balloon','portable','toilet','bathEligible','careEligible'])if(typeof p[key]!=='boolean')throw Error('カードの設定形式が正しくありません。');
    }
    for(const key of Object.keys(GROUPS))if(!Array.isArray(s.orders[key]) || s.orders[key].length>GROUPS[key].cap || s.orders[key].some(id=>typeof id!=='string'||(!ids.has(id)&&!(key.startsWith('bath-')&&isBathBlank(id))&&!(key.startsWith('care-')&&isCareBlank(id)&&key.endsWith('-'+roomGroup({bed:careBlankRoom(id)+'-1'})))&&!s.issues.some(q=>'?'+q.id===id&&!q.resolved))))throw Error('配置データが正しくありません。');
    return syncRoomGroups(migrateCards(copy(s)));
  }
  function removeFromOrders(s,p) {
    for(const [key,g] of Object.entries(GROUPS))if(!eligible(p,g.family))s.orders[key]=s.orders[key].filter(id=>id!==p.id);
  }
  function careCells(p) {
    return {remark:[p.balloon?'バルーン':'',p.portable?'P':''].filter(Boolean).join('・'),
      checks:p.balloon?['なし','','破棄']:p.toilet?['T','T','T']:['','',''],gray:!p.toilet||p.balloon};
  }
  function bathDay(date) {const d=new Date(date+'T12:00:00').getDay();return [1,4].includes(d)?'mon':[2,5].includes(d)?'tue':null;}
  root.WardCore={GROUPS,copy,eligible,move,moveStaff,resolve,problems,validateImport,removeFromOrders,careCells,bathDay,roomGroup,syncRoomGroups,room,isBathBlank,isCareBlank,careBlankRoom};
  Object.assign(root.WardCore,{moveBathRoom,bedMoveWarnings,statuses,statusOf,setStatus,sheetDays,sheetDay,pendingSheetRooms,migrateRooms,changeChoices,changeDefaults});
})(globalThis);
