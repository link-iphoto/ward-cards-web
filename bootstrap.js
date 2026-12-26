(function(){
 'use strict';
 const config=window.WARD_PUBLIC_CONFIG,core=window.WardCore,excel=window.WardExcel;
 const $=id=>document.getElementById(id),keys=Object.keys(config.meta),required={
  care:['排泄ケアチェック','患者一覧','リスト'],
  bath:['月木am','月木pm','火金am','火金pm'],
  laundry:['Ａグループ','Ｂグループ'],map:['２階'],food:['元データ','談話','Ａ','Ｂ']
 };
 const modes={existing:'台帳を開く',new:'空の台帳を作成',import:'取り込み内容を確認'};
 const modeButtons=[...document.querySelectorAll('.web-modes button')];
 let mode='existing',dataDir=null,db=null,templateDir=null,templates=null,templateFolderName='';
 let busy=false,reading=0,proposed=null;
 const setStatus=(text,error=false)=>{
  $('web-status').textContent=text;
  $('web-status').toggleAttribute('data-error',error);
 };
 function ready(){
  const locked=busy||reading>0;
  for(const control of document.querySelectorAll('#web-start button,#web-start input'))control.disabled=locked;
  $('web-launch').disabled=locked||(mode==='existing'&&!db)||(mode==='import'&&!templates);
  $('web-launch').textContent=modes[mode];
  $('web-data-name').textContent=db?(dataDir?dataDir.name:'選択したJSONファイル'):'未選択';
  $('web-template-name').textContent=templates?templateFolderName:'未選択';
  $('web-save-hint').textContent=mode==='existing'&&!db?
   '作業フォルダを開くと変更を自動保存します。JSONを直接開く場合は手動で保存してください。':
   mode==='existing'&&dataDir?'選んだ作業フォルダに自動保存します。初回更新前にDBの控えを作ります。':
   '自動保存はありません。終了前に「カードDBをファイル保存」でJSONを保存し、次回は「既存の台帳を開く」で選択してください。';
 }
 function resetTemplates(){
  templates=null;templateDir=null;templateFolderName='';$('web-template-files').value='';
 }
 function resetData(){
  if(dataDir&&dataDir===templateDir)resetTemplates();
  db=null;dataDir=null;$('web-data-file').value='';
 }
 function changeMode(next){
  if(busy||reading||mode===next)return;
  // Never carry a writable directory into a new ledger.
  db=null;dataDir=null;proposed=null;$('web-data-file').value='';
  mode=next;
  for(const button of modeButtons)button.setAttribute('aria-pressed',String(button.dataset.mode===mode));
  $('web-data-step').hidden=mode!=='existing';
  $('web-first-step').hidden=mode!=='new';
  $('web-template-step').hidden=mode==='new';
  $('web-template-mark').textContent=mode==='import'?'必須':'任意';
  $('web-template-hint').textContent=mode==='import'?
   '入力済みの5冊を選択してください。排泄チェック表の「患者一覧」を基準に、取り込める項目を確認します。':
   '5冊が作業フォルダにあれば自動で読み込みます。後から「Excelへ反映」でも選べます。';
  setStatus(mode==='existing'?'作業フォルダかJSONファイルを選んでください。':
   mode==='new'?'既存のカードDBやExcelは変更しません。':
   templates?'選択済みの5冊を使います。元のExcelは変更しません。':'カードDBは不要です。元のExcelは変更しません。');
  ready();
 }
 function errorText(e){
  if(e.name==='NotFoundError')return 'ファイルが見つかりません。保存場所とファイル名を確認して選び直してください。';
  if(e.name==='NotAllowedError'||e.name==='SecurityError')return 'フォルダを開けません。アクセスを許可するか、ファイルを個別に選んでください。';
  if(e.name==='SyntaxError')return 'JSONを読み込めません。保存済みのカードDBを選び直してください。';
  return e.message||'読み込みに失敗しました。ファイルを確認してください。';
 }
 async function select(fn){
  if(busy)return;
  reading++;ready();
  try{await fn();}
  catch(e){
   if(e.name!=='AbortError'){
    if(!db)$('web-data-file').value='';
    if(!templates)$('web-template-files').value='';
    setStatus(errorText(e),true);
   }
  }
  finally{reading--;ready();}
 }
 const emptyDB=()=>core.validateImport({
  schemaVersion:1,revision:0,history:[],issues:[],residents:[],staff:[],
  orders:Object.fromEntries(Object.keys(core.GROUPS).map(key=>[key,[]]))
 });
 async function readDB(file){return core.validateImport(JSON.parse(await file.text()));}
 function toBase64(bytes){let binary='';for(let i=0;i<bytes.length;i+=0x8000)binary+=String.fromCharCode(...bytes.subarray(i,i+0x8000));return btoa(binary);}
 async function readTemplates(files){
  const result={};
  for(const key of keys){
   const name=config.meta[key].filename,file=files.get(name);
   if(!file)throw Error('Excel原本が足りません。必要なファイルは「'+name+'」です。');
   const bytes=new Uint8Array(await file.arrayBuffer()),book=await excel.read(bytes);
   for(const sheet of required[key])if(!Object.hasOwn(book.sheets,sheet))throw Error(name+' に「'+sheet+'」シートがありません。');
   result[key]=toBase64(bytes);
  }
  return result;
 }
 const fromFiles=files=>readTemplates(new Map([...files].map(f=>[f.name,f])));
 async function folderTemplates(dir){
  const files=new Map();
  for(const key of keys){
   const name=config.meta[key].filename;
   try{files.set(name,await(await dir.getFileHandle(name)).getFile());}
   catch(e){if(e.name==='NotFoundError')throw Error('選択したフォルダに「'+name+'」がありません。Excel原本5冊の保存場所を確認してください。');throw e;}
  }
  return readTemplates(files);
 }
 async function chooseData(){
  if(!window.showDirectoryPicker)throw Error('このブラウザではJSONファイルを直接選んでください。');
  const dir=await showDirectoryPicker({mode:'readwrite',id:'ward-cards-web-data'});
  resetData();
  let file;
  try{file=await(await dir.getFileHandle('カードDB.json')).getFile();}
  catch(e){
   if(e.name==='NotFoundError')throw Error('選択したフォルダに「カードDB.json」がありません。別名のJSONはファイルを直接選択してください。初めてなら「空の台帳を作る」か「Excelから作る」を選べます。');
   throw e;
  }
  db=await readDB(file);dataDir=dir;
  try{
   const found=await folderTemplates(dir);
   resetTemplates();templates=found;templateDir=dir;templateFolderName=dir.name;
   setStatus('カードDBとExcel原本5冊を確認しました。');
  }catch{
   setStatus(templates?'カードDBと選択済みのExcel原本を使います。':'カードDBを確認しました。作業フォルダ内の原本5冊はそろっていません。台帳だけでも開けます。');
  }
 }
 async function chooseTemplates(){
  if(!window.showDirectoryPicker)throw Error('このブラウザではExcelファイルを直接選んでください。');
  const dir=await showDirectoryPicker({mode:'read',id:'ward-cards-web-templates'});
  resetTemplates();
  templates=await folderTemplates(dir);templateDir=dir;templateFolderName=dir.name;
  setStatus('Excel原本5冊を確認しました。');
 }
 async function writeFile(dir,name,contents){const handle=await dir.getFileHandle(name,{create:true}),writer=await handle.createWritable();try{await writer.write(contents);await writer.close();}catch(e){try{await writer.abort();}catch{}throw e;}}
 function installAutosave(dir,startingDB){let queue=Promise.resolve(),pending=0,backedUp=false,lastRevision=startingDB.revision;
  window.WARD_WEB_PENDING=false;window.WARD_WEB_SAVE_ERROR='';
  window.WARD_WEB_AUTOSAVE=record=>{const json=JSON.stringify(record,null,2);pending++;window.WARD_WEB_PENDING=true;window.WARD_WEB_STATUS?.();
   const task=queue.catch(()=>{}).then(async()=>{const handle=await dir.getFileHandle('カードDB.json'),oldFile=await handle.getFile(),old=core.validateImport(JSON.parse(await oldFile.text()));if(old.revision!==lastRevision)throw Error('カードDBが別の画面で変更されています。上書きせず、現在のデータをファイル保存してください');
    if(!backedUp){const backup=await dir.getDirectoryHandle('DBバックアップ',{create:true}),stamp=new Date().toISOString().replace(/[:.]/g,'-');await writeFile(backup,'カードDB_'+stamp+'.json',await oldFile.arrayBuffer());backedUp=true;}
    await writeFile(dir,'カードDB.json',json);lastRevision=record.revision;window.WARD_WEB_SAVE_ERROR='';});
   queue=task;return task.catch(e=>{window.WARD_WEB_SAVE_ERROR=e.message;throw e;}).finally(()=>{pending--;window.WARD_WEB_PENDING=pending>0;window.WARD_WEB_STATUS?.();});
  };
  window.addEventListener('beforeunload',e=>{if(pending){e.preventDefault();e.returnValue='';}});
 }
 function previewImport(result){
  proposed=core.validateImport(result.db);
  const problems=core.problems(proposed,config.beds);
  const count=family=>problems.filter(p=>p.type==='missing'&&p.family===family).length;
  $('web-import-summary').textContent='患者 '+proposed.residents.length+'人　スタッフ '+proposed.staff.length+'人　未配置（入浴 '+count('bath')+'人・排泄 '+count('care')+'人）';
  const notes=$('web-import-notes');
  notes.replaceChildren();
  for(const text of result.warnings||[]){
   const li=document.createElement('li');li.textContent=text;notes.appendChild(li);
  }
  $('web-import-dialog').showModal();
 }
 async function launch(){
  if(busy||reading)return;
  busy=true;ready();
  try{
   if(mode==='import'){
    if(!window.WardImport)throw Error('取り込み機能を読み込めません。ページを再読み込みしてください。');
    setStatus('Excelの内容を確認しています…');
    const books={};
    for(const key of keys)books[key]=await excel.read(excel.bytes64(templates[key]));
    previewImport(WardImport.fromExcel(books,config));
    setStatus('Excel原本5冊を確認しました。');
    busy=false;ready();return;
   }
   start(mode==='new'?emptyDB():db,mode==='existing'?dataDir:null);
  }catch(e){busy=false;setStatus(errorText(e),true);ready();}
 }
 function start(record,dir){
  const memory=new Map([['ward-cards-db-v1',JSON.stringify(record)],['ward-cards-output-v1',JSON.stringify(record.outputBaseline||{})]]);
  window.WARD_STORAGE={getItem:key=>memory.get(key)??null,setItem:(key,value)=>memory.set(key,String(value)),removeItem:key=>memory.delete(key)};
  const blank=mode==='new';
  window.WARD_SEED={state:record,beds:config.beds,slots:config.slots,meta:config.meta,templates:blank?null:templates};
  window.WARD_WEB_MODE=true;window.WARD_WEB_DIRECTORY=dir;
  window.WARD_WEB_START=mode;
  window.WARD_WEB_ATTACH=fromFiles;
  window.WARD_WEB_REFRESH_TEMPLATES=!blank&&templateDir?async()=>{window.WARD_SEED.templates=await folderTemplates(templateDir);}:null;
  if(dir)installAutosave(dir,record);
  $('web-start').hidden=true;$('web-app').hidden=false;
  const script=document.createElement('script');
  script.src='app.js';
  script.onerror=()=>{
   setStatus('アプリ本体を読み込めませんでした。再読み込みしてやり直してください。',true);
   $('web-start').hidden=false;$('web-app').hidden=true;busy=false;ready();
  };
  document.body.appendChild(script);
 }
 for(const button of modeButtons)button.onclick=()=>changeMode(button.dataset.mode);
 $('web-data-folder').onclick=()=>select(chooseData);
 $('web-template-folder').onclick=()=>select(chooseTemplates);
 $('web-data-file').onchange=e=>{
  const file=e.target.files?.[0];if(!file)return;
  select(async()=>{
   if(dataDir&&dataDir===templateDir)resetTemplates();
   dataDir=null;db=null;
   db=await readDB(file);
   setStatus('カードDBを確認しました。Excel原本は後から選べます。');
  });
 };
 $('web-template-files').onchange=e=>{
  const files=Array.from(e.target.files||[]);if(!files.length)return;
  select(async()=>{
   templates=null;templateDir=null;templateFolderName='';
   templates=await fromFiles(files);templateFolderName='選択したExcel 5ファイル';
   setStatus('Excel原本5冊を確認しました。');
  });
 };
 $('web-import-dialog').onclose=()=>{if(!$('web-import-dialog').open)proposed=null;};
 $('web-import-cancel').onclick=()=>$('web-import-dialog').close();
 $('web-import-confirm').onclick=()=>{
  if(!proposed||busy||mode!=='import')return;
  busy=true;ready();
  const record=proposed;
  $('web-import-dialog').close();
  start(record,null);
 };
 $('web-launch').onclick=launch;
 setStatus('作業フォルダかJSONファイルを選んでください。');
 ready();
})();
