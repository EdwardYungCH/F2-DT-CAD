/**
 * 中二 DT | Mate 50 第一堂
 * 貼到一份老師私人 Google 試算表的 Apps Script，儲存，重新載入試算表。
 * 只以試算表上方的「DT 課堂」選單做設定。不要共用試算表或資料夾。
 */
const SCHOOL_HTML_ = 'https://raw.githubusercontent.com/EdwardYungCH/F2-DT-CAD/main/lesson1/index.html';
const HTML_HASH_ = '18c10f19393f60d31c30cce30c4347402a2a00c9ea92ef358b589ea2bd753a9b';
const TAB_ = 'DT01 成績';
const props_ = () => PropertiesService.getScriptProperties();
function onOpen(){
  SpreadsheetApp.getUi().createMenu('DT 課堂')
   .addItem('初始化或更新教材','setup_')
   .addItem('開放一班登記 90 分鐘','enroll_')
   .addItem('停止新登記','pause_')
   .addItem('為所選學生重設密碼','recover_')
   .addItem('查看課堂連結','addresses_')
   .addItem('設定學生入口','saveAddress_').addToUi()
}
function hex_(bytes){return bytes.map(function(n){return ('0'+(n&255).toString(16)).slice(-2)}).join('')}
function nonce_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'')}
function sign_(value){return hex_(Utilities.computeHmacSha256Signature(value,props_().getProperty('SECRET'),Utilities.Charset.UTF_8))}
function equal_(a,b){
 if(typeof a!=='string'||typeof b!=='string'||a.length!==b.length||!b)return false;
 let n=0;for(let i=0;i<a.length;i++)n|=a.charCodeAt(i)^b.charCodeAt(i);return n===0
}
function setup_(){
 const db=props_(),ss=SpreadsheetApp.getActiveSpreadsheet(),ui=SpreadsheetApp.getUi();
 if(db.getProperty('SS')&&db.getProperty('SS')!==ss.getId())throw Error('請使用原來的試算表。');
 const res=UrlFetchApp.fetch(SCHOOL_HTML_,{followRedirects:false,muteHttpExceptions:true});
 if(res.getResponseCode()!==200||hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,res.getContent()))!==HTML_HASH_)
  throw Error('教材版本未能核實。請確認 GitHub 上的 Code.gs 與第一堂是同一版本，再試一次。');
 const body=res.getContentText('UTF-8');
 if(!db.getProperty('SS')){
   if(ss.getSheetByName(TAB_))throw Error('請使用全新的私人試算表。');
   const root=DriveApp.createFolder('中二 DT - Mate 50 第一堂');
   const tab=ss.insertSheet(TAB_);tab.appendRow(['課堂編號','班別','學號','姓名','小測 /10','引導 /15','獨立 /5','最近提交 /30','提交時間','進度 JSON','報告 HTML','引導 STL','挑戰 STL']);
   tab.setFrozenRows(1);tab.getRange(1,1,1,13).setBackground('#194488').setFontColor('#ffffff').setFontWeight('bold');
   tab.setColumnWidth(9,165);tab.setColumnWidth(4,130);tab.setColumnWidth(1,115);
   db.setProperties({SS:ss.getId(),ROOT:root.getId(),PROGRESS:root.createFolder('01 學生進度').getId(),REPORTS:root.createFolder('02 成績報告').getId(),MODELS:root.createFolder('03 立體模型').getId(),SECRET:nonce_(),INSTANCE:nonce_().slice(0,32)});
 }
 // A verified, private snapshot prevents silent code changes through a public repository.
 const html=body.replace('<script>','<script>window.DT_INSTANCE="'+db.getProperty('INSTANCE')+'";');
 const id=db.getProperty('APP');
 if(id)DriveApp.getFileById(id).setContent(html);
 else db.setProperty('APP',DriveApp.getFolderById(db.getProperty('ROOT')).createFile('課堂介面.txt',html).getId());
 ui.alert('教材已就緒。請部署網頁應用程式，執行身分選「我」，存取選任何人（不用登入）。只派發 /exec 網址。')
}
function addresses_(){
 const db=props_(),ui=SpreadsheetApp.getUi();
 if(!db.getProperty('ROOT'))return ui.alert('請先初始化。');
 ui.alert('學生入口\n'+(db.getProperty('LIVE_URL')||'請先在「DT 課堂」選「設定學生入口」，貼上正式部署的網址。')+'\n\n老師私人資料夾\n'+DriveApp.getFolderById(db.getProperty('ROOT')).getUrl())
}
function saveAddress_(){
 const ui=SpreadsheetApp.getUi(),db=props_();
 if(!db.getProperty('ROOT'))return ui.alert('請先初始化。');
 const answer=ui.prompt('設定學生入口','請貼上 Apps Script「部署」→「管理部署作業」的網頁應用程式網址，結尾為 /exec。',ui.ButtonSet.OK_CANCEL);
 if(answer.getSelectedButton()!==ui.Button.OK)return;
 const url=answer.getResponseText().trim();
 if(!/^https:\/\/script\.google\.com\/macros\/s\/[a-zA-Z0-9_-]{30,}\/exec$/.test(url))return ui.alert('網址格式不符，原有設定維持不變。請複製正式部署的 /exec 網址。');
 db.setProperty('LIVE_URL',url);
 addresses_()
}
function enroll_(){
 const ui=SpreadsheetApp.getUi();if(!props_().getProperty('APP'))return ui.alert('請先初始化。');
 const prompt=ui.prompt('班別','輸入班別，例如 2A。新登記只向這班開放。',ui.ButtonSet.OK_CANCEL);
 if(prompt.getSelectedButton()!==ui.Button.OK)return;
 const cls=prompt.getResponseText().trim().toUpperCase();if(!/^[A-Z0-9]{1,8}$/.test(cls))return ui.alert('只接受 1 至 8 個英文字母或數字。');
 const code=sign_('join:'+nonce_()).slice(0,8).toUpperCase();
 props_().setProperty('JOIN',JSON.stringify({cls:cls,h:sign_('class:'+code),until:Date.now()+5400000}));
 ui.alert(cls+' 首次登記碼（90 分鐘內有效）\n\n'+code+'\n\n請只向本班公布。已登記同學不用再輸入。')
}
function pause_(){props_().deleteProperty('JOIN');SpreadsheetApp.getUi().alert('已停止新登記。已登記學生可繼續登入。')}
function recover_(){
 const ui=SpreadsheetApp.getUi(),tab=SpreadsheetApp.getActiveSheet(),row=tab.getActiveCell().getRow();
 if(tab.getName()!==TAB_||row<2)return ui.alert('請先在成績工作表選擇一名學生。');
 const id=String(tab.getRange(row,1).getValue());
 if(!/^[A-Z0-9]{1,8}-[1-9]\d?$/.test(id))return ui.alert('找不到課堂編號。');
 if(ui.alert('核對身分','為 '+id+' 重設密碼並登出舊裝置？',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
 const code=sign_('reset:'+nonce_()).slice(0,12).toUpperCase();
 const ok=locked_(function(){
   let a=account_(id);if(!a||a.busy>Date.now())return false;
   a.session=null;a.pw=null;a.reset=sign_('recovery:'+id+':'+code);a.end=Date.now()+900000;a.bad=0;a.wait=0;put_(id,a);return true
 });
 ui.alert(ok?'請私下告知 '+id+' 的一次性重設碼（15 分鐘內有效）\n\n'+code:'未找到學生或正在儲存，請稍後再試。')
}
function doGet(){
 const id=props_().getProperty('APP');
 if(!id)return HtmlService.createHtmlOutput('請老師先在私人試算表初始化教材。');
 return HtmlService.createHtmlOutput(DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8')).setTitle('DT Studio | Mate 50 第一堂').addMetaTag('viewport','width=device-width, initial-scale=1')
}
function locked_(f){
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{return f()}finally{lock.releaseLock()}
}
function tab_(){return SpreadsheetApp.openById(props_().getProperty('SS')).getSheetByName(TAB_)}
function account_(id){return JSON.parse(props_().getProperty('A:'+id)||'null')}
function put_(id,obj){props_().setProperty('A:'+id,JSON.stringify(obj))}
function fail_(s,invalid){return {ok:false,error:s,invalid:!!invalid}}
function file_(folderKey,name,data,existing,type){
 if(existing){DriveApp.getFileById(existing).setContent(data);return existing}
 const folder=DriveApp.getFolderById(props_().getProperty(folderKey));
 return folder.createFile(name,data,type||'text/plain').getId()
}
function safeCell_(s){return /^[\s]*[=+\-@\t\r]/.test(s)?"'"+s:s}
function link_(id){return id?'https://drive.google.com/open?id='+id:''}
function cadAccess(q){
 const deny=fail_('資料不符或未開放登記。請核對班別、學號和密碼，或聯絡老師。');
 try{
  if(!q||!['signup','signin','reset'].includes(q.type)||typeof q.cls!=='string'||!/^[A-Z0-9]{1,8}$/.test(q.cls)||!Number.isInteger(q.num)||q.num<1||q.num>99||typeof q.proof!=='string'||!/^[a-f0-9]{64}$/.test(q.proof)||typeof q.code!=='string'||q.code.length>24||typeof q.name!=='string'||q.name.length>32)return deny;
  const id=q.cls+'-'+q.num,now=Date.now(),pass=sign_('password:'+id+':'+q.proof),code=q.code.toUpperCase();
  const auth=locked_(function(){
   let a=account_(id);
   if(q.type==='signup'){
    const j=JSON.parse(props_().getProperty('JOIN')||'null');
    if(!q.name.trim()||!j||j.cls!==q.cls||j.until<=now||!equal_(j.h,sign_('class:'+code))||a)return deny;
    a={pw:pass,who:{cls:q.cls,num:String(q.num).padStart(2,'0'),name:q.name.trim()},rev:0,bad:0}
   }else{
    if(!a||a.wait>now)return deny;
    if(a.busy>now)return fail_('上次儲存仍在進行，請稍後再試。');
    const correct=q.type==='reset'?a.end>now&&equal_(a.reset,sign_('recovery:'+id+':'+code)):equal_(a.pw,pass);
    if(!correct){
     a.bad=(a.bad||0)+1;if(a.bad>=5){a.wait=now+600000;a.bad=0}
     put_(id,a);return deny
    }
    if(q.type==='reset'){a.pw=pass;delete a.reset;delete a.end}
   }
   const token=sign_('session:'+nonce_());a.session=sign_('active:'+id+':'+token);a.exp=now+2*3600000;a.bad=0;a.wait=0;put_(id,a);
   return {ok:true,who:a.who,token:token,rev:a.rev,progress:a.progress||'',newUser:!a.listed}
  });
  if(!auth.ok)return auth;
  if(auth.newUser){
   tab_().appendRow([id,q.cls,auth.who.num,safeCell_(auth.who.name)]);
   locked_(function(){let a=account_(id);a.listed=true;put_(id,a)})
  }
  auth.data=auth.progress?DriveApp.getFileById(auth.progress).getBlob().getDataAsString('UTF-8'):'';
  delete auth.progress;delete auth.newUser;return auth
 }catch(e){return fail_('暫時未能開啟課堂。若已登記，請稍後用原有密碼登入。')}
}
function valid_(session){
 if(!session||typeof session.id!=='string'||!/^[A-Z0-9]{1,8}-[1-9]\d?$/.test(session.id)||typeof session.token!=='string'||!/^[a-f0-9]{64}$/.test(session.token))return null;
 const a=account_(session.id);
 return a&&a.exp>Date.now()&&equal_(a.session,sign_('active:'+session.id+':'+session.token))?a:null
}
function cadLogout(session){
 return locked_(function(){const a=valid_(session);if(a&&!a.busy){a.session=null;put_(session.id,a)}return true})
}
function recordSheet_(id,a,s,submitted){
 const sh=tab_(),cell=sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
 if(!cell)throw Error('Missing row');
 const n=cell.getRow();
 if(submitted){
  const r=grade_(s);
  sh.getRange(n,5,1,9).setValues([[r.a,r.b,r.d,r.total,new Date(s.time),link_(a.progress),link_(a.report),s.guide.t?link_(a.guide):'',s.test.t?link_(a.test):'']])
 }else sh.getRange(n,10).setValue(link_(a.progress))
}
function cadWrite(session,raw,submit){
 const denied=fail_('登入已失效或另有新版本。',true);
 if(typeof raw!=='string'||raw.length>42000||typeof submit!=='boolean')return fail_('檔案格式錯誤。');
 let lease,a,id;
 try{
  lease=nonce_();
  a=locked_(function(){
   const who=valid_(session);if(!who||session.rev!==who.rev)return null;
   if(who.busy>Date.now()||who.after>Date.now())return false;
   who.busy=Date.now()+120000;who.lease=lease;put_(session.id,who);return who
  });
  if(a===false)return fail_('儲存過於頻密，請稍候再試。');
  if(!a)return denied;
  id=session.id;
  const s=cleanRecord_(JSON.parse(raw));s.who=a.who;s.time=Date.now();
  const first=!a.progress;
  a.progress=file_('PROGRESS',id+'_進度.json',JSON.stringify(s),a.progress,'application/json');
  if(submit){
   a.report=file_('REPORTS',id+'_報告.html',makeReport_(s),a.report,'text/html');
   for(const k of ['guide','test'])if(s[k].t)a[k]=file_('MODELS',id+'_'+k+'.stl',meshFile_(s[k]),a[k],'text/plain')
  }
  if(submit||first)recordSheet_(id,a,s,submit);
  a.rev++;a.exp=Date.now()+7200000;a.after=Date.now()+(submit?3000:600);
  return {ok:true,rev:a.rev,total:grade_(s).total,at:s.time}
 }catch(e){return fail_('未能儲存，請稍後再試。')}
 finally{
  if(id&&a)locked_(function(){
   const b=account_(id);if(b&&b.lease===lease){
    delete a.lease;delete a.busy;
    a.bad=b.bad;a.wait=b.wait;put_(id,a)
   }
  })
 }
}
function makeReport_(s){
 const e=v=>String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 const r=grade_(s),title=e(s.who.cls+' '+s.who.num+' '+s.who.name);
 return '<!doctype html><html lang="zh-HK"><meta charset="utf-8"><title>DT | '+title+'</title><style>body{max-width:760px;margin:6% auto;padding:20px;font:16px/1.8 sans-serif;color:#153456}b{color:#1653ca}section{background:#f1f5fb;padding:18px}</style><body><h3>DT STUDIO　／　第一堂　·　'+title+'</h3><h1>Mate 50 機身設計　'+r.total+' / 30</h1><section><b>讀圖小測 '+r.a+' / 10　·　引導建模 '+r.b+' / 15　·　獨立挑戰 '+r.d+' / 5</b><p>引導模型　'+e(desc_(s.guide))+'</p><p>獨立模型　'+e(desc_(s.test))+'</p><p>提示 '+s.help+' 次　·　錯誤 '+s.errors.length+' 次</p></section><h3>學習反思</h3><p>'+e(s.note)+'</p><p>'+e(new Date(s.time).toISOString())+'</p><script type="application/json" id="dt-data">'+JSON.stringify(s).replace(/</g,'\\u003c')+'</script></body></html>'
}
// Shared validation and geometry helpers below are private to the script.

const clamp=(n,a,b)=>Math.max(a,Math.min(b,n)), pi=Math.PI, cos=Math.cos, sin=Math.sin;
const emptyPart=()=>({plane:false,sketch:false,rect:false,w:0,h:0,dw:false,dh:false,closed:false,t:0,r:0,edges:[]});
const newRecord=()=>({version:'dt-m50-1a',who:{name:'',cls:'',num:''},quiz:[],guide:emptyPart(),test:emptyPart(),help:0,errors:[],note:'',time:0,page:'start'});
const questions=[
 ['華為 Mate 20 系列的三個鏡頭和閃光燈怎樣排列？',['排成一直線','排成 2 × 2 方陣','沿機身四角排列'],1,'三個鏡頭和一個閃光燈佔四個位置。兩行兩列形成方陣。'],
 ['按圖 01 的正視圖，機身草圖的闊和高是多少？',['76 和 162 mm','76 和 8 mm','76.1 和 161.5 mm'],0,'讀藍色尺寸線。實機規格另列作參考，建模採用教學尺寸。'],
 ['要知道機身應該伸長多少，最適合看哪幅圖？',['正視圖','背視圖','右視圖'],2,'正面只能看到闊和高。從側面可直接看見厚度 8 mm。'],
 ['機身圖上的「4 × R10」表示甚麼？',['四角的直徑都是 10 mm','四角的半徑都是 10 mm','機身厚度是 40 mm'],1,'R 表示半徑，Ø 表示直徑。4 × 代表有四個相同的圓角。'],
 ['要把機身四角修圓，應該選哪組邊？',['連接前面和背面的四條短邊','正面的上下兩條邊','正面的四條外框邊'],0,'沿厚度方向的邊加圓角，才會在正視圖看到四個圓角。']
];
function cleanRecord_(raw){
 if(!raw||raw.version!=='dt-m50-1a'||!raw.who||!Array.isArray(raw.quiz)||!Array.isArray(raw.errors))throw Error('這不是第一堂的有效檔案。');
 let s=newRecord();
 for(const key of ['name','cls','num'])s.who[key]=String(raw.who[key]||'').trim().slice(0,40);
 s.note=String(raw.note||'').slice(0,300);
 s.help=clamp(parseInt(raw.help,10)||0,0,9999);
 s.errors=raw.errors.slice(0,500).map(x=>String(x).slice(0,48));
 s.time=Number.isSafeInteger(raw.time)&&raw.time>0&&raw.time<9e13?raw.time:0;
 s.page=['start','learn','quiz','guide','test','report'].includes(raw.page)?raw.page:'start';
 s.quiz=raw.quiz.slice(0,5).map(x=>[0,1,2].includes(x)?x:null);
 for(let key of ['guide','test']){
  let a=raw[key],p=s[key];if(!a||!Array.isArray(a.edges))throw Error('欠缺模型記錄。');
  for(let f of ['plane','sketch','rect','dw','dh','closed'])p[f]=a[f]===true;
  for(let f of ['w','h','t','r']){
   if(typeof a[f]!=='number'||!Number.isFinite(a[f])||a[f]<0||a[f]>300)throw Error('模型尺寸不符。');
   p[f]=a[f]
  }
  p.edges=[...new Set(a.edges.filter(i=>[0,1,2,3].includes(i)))];
  if((p.sketch&&!p.plane)||(p.rect&&(!p.sketch||p.w<5||p.h<5))||(!p.rect&&(p.w||p.h||p.dw||p.dh))||
     (p.closed&&!(p.dw&&p.dh))||(p.t&&(!p.closed||p.t>60||p.t<0.1))||
     (p.r&&(!p.t||p.r<0.1||2*p.r>=Math.min(p.w,p.h)||!p.edges.length))||(!p.r&&p.edges.length))throw Error('模型步驟不完整。');
 }
 return s;
}
const modelTests=p=>[p.plane,p.sketch,p.rect,p.dw&&p.w===76,p.dh&&p.h===162,p.closed,p.t===8,p.r===10&&p.edges.length===4];
const tasks=['選取前基準面','建立草圖','畫中心矩形','闊度 76 mm','高度 162 mm','離開草圖','伸長 8 mm','四角 R10'];
const weights=[1,1,2,2,2,1,3,3];
function grade_(s){
 const q=questions.map((v,i)=>s.quiz[i]===v[2]),g=modelTests(s.guide),z=modelTests(s.test),t=[z[0]&&z[1]&&z[2],z[3],z[4],z[6],z[7]];
 const a=q.filter(Boolean).length*2,b=g.reduce((n,ok,i)=>n+(ok?weights[i]:0),0),d=t.filter(Boolean).length;
 return {q,g,t,a,b,d,total:a+b+d}
}
const testTasks=['前面草圖及中心矩形','正確闊度','正確高度','正確厚度','四個圓角'];
function desc_(p){
 if(!p.rect)return p.sketch?'已開啟草圖':p.plane?'已選前基準面':'尚未建模';
 return (p.dw?'':'約 ')+p.w+' × '+(p.dh?'':'約 ')+p.h+(p.t?' × '+p.t:'')+' mm'+(p.r?'　'+p.edges.length+' × R'+p.r:'');
}
function corners_(w,h){return [[-w/2,-h/2],[w/2,-h/2],[w/2,h/2],[-w/2,h/2]]}
function profile_(p){
 const xy=[];corners_(p.w,p.h).forEach(([x,y],i)=>{
  const r=p.edges.includes(i)?p.r:0;
  if(!r){xy.push([x,y]);return}
  const n=24;
  for(let j=0;j<=n;j++){
   let a=pi+i*pi/2+j*pi/(2*n);
   xy.push([x-Math.sign(x)*r+r*cos(a),y-Math.sign(y)*r+r*sin(a)])
  }
 });return xy
}
function meshFile_(p){
 if(!p.t)return;
 const xy=profile_(p), mesh=[];
 function tri(a,b,c){
  const x=b.map((v,i)=>v-a[i]),y=c.map((v,i)=>v-a[i]);
  const n=x.map((_,i)=>x[(i+1)%3]*y[(i+2)%3]-x[(i+2)%3]*y[(i+1)%3]),l=Math.hypot(...n);
  mesh.push('facet normal '+n.map(v=>v/l).join(' '),'outer loop',...[a,b,c].map(v=>'vertex '+v.join(' ')),'endloop','endfacet');
 }
 for(let i=0;i<xy.length;i++){
  const a=[...xy[i],0],b=[...xy[(i+1)%xy.length],0],A=[a[0],a[1],p.t],B=[b[0],b[1],p.t];
  tri([0,0,p.t],A,B);tri([0,0,0],b,a);tri(a,b,B);tri(a,B,A);
 }
 return ['solid DTBody',...mesh,'endsolid DTBody'].join('\n');
}
