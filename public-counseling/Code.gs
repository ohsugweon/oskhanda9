// Public counseling v1. Only doGet, pcConfig, pcChallenge, pcList, pcSubmit,
// pcStatus, pcFollowup, pcWithdraw and onOpen are public entry points.
// All sensitive helpers and administrator commands have trailing underscores.
const PC = Object.freeze({
  privateTab:'PC_PRIVATE', publicTab:'PC_PUBLIC', maxDaily:25,
  categories:['정서와 마음','성격과 자기이해','대인관계','사랑과 연애','부부관계','가족관계','진로와 직업','중년과 노년','삶과 인생','습관과 행동','기타'],
  crisis:/자살|죽고\s*싶|죽을\s*생각|자해|극단적\s*선택|목숨을\s*끊|살해|죽이겠|폭행|성폭력|학대|suicid|self.harm/i,
  pii:/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}|(?:\+82[- ]?|0)1[016789][ -]?\d{3,4}[ -]?\d{4}|\b\d{6}[- ]?[1-4]\d{6}\b|https?:\/\/|(?:실명|전화번호|주소|학교명|회사명)\s*[:：]/i
});
function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('마음과 운명 사이 | 공개 심리상담');
}
function pcProps_(){return PropertiesService.getScriptProperties();}
function pcConfig(){
  const p=pcProps_(), url=p.getProperty('PC_PRIVACY_URL')||'';
  const version=p.getProperty('PC_POLICY_VERSION')||'';
  const contact=p.getProperty('PC_CONTACT')||'';
  const notice=p.getProperty('PC_NOTICE')||'';
  const transferBasis=p.getProperty('PC_TRANSFER_BASIS')||'',transferNotice=p.getProperty('PC_TRANSFER_NOTICE')||'';
  return {enabled:p.getProperty('PC_ENABLED')==='YES'&&/^https:\/\/[^\s]+$/.test(url)&&!!version&&!!contact&&!!notice&&['CONSENT','OTHER_VERIFIED'].includes(transferBasis)&&!!transferNotice&&!!p.getProperty('PC_DB_ID'),
    policyUrl:/^https:\/\/[^\s]+$/.test(url)?url:'',version:version,contact:contact,notice:notice,transferRequired:transferBasis==='CONSENT',transferNotice:transferNotice,
    ai:p.getProperty('PC_AI_ENABLED')==='YES'&&!!p.getProperty('PC_AI_KEY')&&!!p.getProperty('PC_AI_MODEL')&&!!p.getProperty('PC_AI_NOTICE'),aiNotice:p.getProperty('PC_AI_NOTICE')||'',categories:PC.categories.slice()};
}
function pcRequireOpen_(){const c=pcConfig();if(!c.enabled)throw Error('현재 상담 접수가 준비 중입니다.');return c;}
function pcLock_(fn){const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw Error('처리가 지연되었습니다. 다시 시도해 주세요.');try{return fn();}finally{lock.releaseLock();}}
function pcDB_(){const id=pcProps_().getProperty('PC_DB_ID');if(!id)throw Error('준비 중입니다.');return SpreadsheetApp.openById(id);}
function pcTab_(name){const s=pcDB_().getSheetByName(name);if(!s)throw Error('준비 중입니다.');return s;}
function pcRows_(s,n){const end=s.getLastRow();return end<2?[]:s.getRange(2,1,end-1,n).getValues();}
function pcHash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');}
function pcCode_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function pcId_(){return 'PC-'+Utilities.getUuid().toUpperCase();}
function pcStr_(v,min,max){if(typeof v!=='string')throw Error('입력 형식을 확인해 주세요.');v=v.trim();if(v.length<min||v.length>max||/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(v))throw Error('입력 길이 또는 문자를 확인해 주세요.');return v;}
function pcCategory_(v){if(!PC.categories.includes(v))throw Error('상담 분야를 선택해 주세요.');return v;}
function pcRisk_(title,body){return PC.crisis.test(title+'\n'+body);}
function pcSafeText_(title,body,answer){return !PC.pii.test(title+'\n'+body+'\n'+answer)&&!pcRisk_(title,body+'\n'+answer);}
function pcChallenge(){
  pcRequireOpen_();const a=2+Math.floor(Math.random()*8),b=1+Math.floor(Math.random()*9),token=Utilities.getUuid();
  CacheService.getScriptCache().put('pc-c:'+token,String(a+b),300);
  return {token:token,question:a+' + '+b+' = ?'};
}
function pcUseChallenge_(x){
  if(typeof x.challenge!=='string'||!/^[a-f0-9-]{36}$/i.test(x.challenge)||x.website)throw Error('신청 확인에 실패했습니다.');
  const cache=CacheService.getScriptCache(),key='pc-c:'+x.challenge,expected=cache.get(key);cache.remove(key);
  if(expected===null||String(x.challengeAnswer).trim()!==expected)throw Error('신청 확인에 실패했습니다. 새 확인 문제로 다시 시도해 주세요.');
}
function pcDaily_(){
  const p=pcProps_(),day=Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd'),key='PC_DAILY',raw=p.getProperty(key)||'';
  const [d,c]=raw.split(':'),count=d===day?Number(c)||0:0;
  if(count>=PC.maxDaily)throw Error('오늘 접수가 마감되었습니다. 다음 날 다시 신청해 주세요.');
  p.setProperty(key,day+':'+(count+1));
}
function pcFind_(id){
  if(typeof id!=='string'||!/^PC-[A-F0-9-]{36}$/.test(id))return null;
  const sheet=pcTab_(PC.privateTab),rows=pcRows_(sheet,6),i=rows.findIndex(r=>r[0]===id);
  return i<0?null:{sheet:sheet,row:i+2,id:rows[i][0],state:rows[i][1],created:String(rows[i][2]),updated:String(rows[i][3]),hash:String(rows[i][4]),data:JSON.parse(rows[i][5])};
}
function pcAuth_(id,code){
  if(typeof code!=='string'||!/^[a-f0-9]{64}$/i.test(code))throw Error('상담번호와 확인코드를 확인해 주세요.');
  const r=pcFind_(id);if(!r||r.hash!==pcHash_(code.toLowerCase()))throw Error('상담번호와 확인코드를 확인해 주세요.');return r;
}
function pcSave_(r,state,data){
  r.sheet.getRange(r.row,2,1,5).setValues([[state,r.created,new Date().toISOString(),r.hash,JSON.stringify(data)]]);
}
function pcAppend_(data,hash){
  const id=pcId_(),now=new Date().toISOString(),state=pcRisk_(data.title,data.body)?'HOLD':'PENDING';
  if(!data.group)data.group=id;
  pcTab_(PC.privateTab).appendRow([id,state,now,now,hash,JSON.stringify(data)]);
  return {id:id,state:state};
}
function pcValidate_(x,config){
  if(!x||x.adult!==true||x.publicConsent!==true||x.privacyConsent!==true||x.sensitiveConsent!==true||(config.transferRequired&&x.transferConsent!==true)||x.version!==config.version)throw Error('성인 여부 및 필수 동의를 확인해 주세요.');
  const title=pcStr_(x.title,3,100),body=pcStr_(x.body,20,4000);
  if(PC.pii.test(title+'\n'+body))throw Error('연락처·주소·주민번호 등 식별정보를 제거해 주세요.');
  return {title:title,body:body,category:pcCategory_(x.category),version:config.version,consentAt:new Date().toISOString(),
    adultConfirmed:true,publicConsent:true,privacyConsent:true,sensitiveConsent:true,transferConsent:config.transferRequired&&x.transferConsent===true,aiConsent:config.ai&&x.aiConsent===true,group:'',parent:''};
}
function pcSubmit(x){
  const c=pcRequireOpen_(),d=pcValidate_(x,c);
  return pcLock_(()=>{pcUseChallenge_(x);pcDaily_();const code=pcCode_(),r=pcAppend_(d,pcHash_(code));return {id:r.id,state:r.state,code:code};});
}
function pcStatus(id,code){return pcLock_(()=>{const r=pcAuth_(id,code);return {id:r.id,state:r.state,updated:r.updated};});}
function pcFollowup(id,code,x){
  const c=pcRequireOpen_(),d=pcValidate_(x,c);
  return pcLock_(()=>{pcUseChallenge_(x);const r=pcAuth_(id,code);if(r.state!=='PUBLISHED')throw Error('답변 공개 후 추가 상담을 신청해 주세요.');
    const count=pcRows_(r.sheet,6).filter(z=>JSON.parse(z[5]).group===r.data.group).length;
    if(count>=4)throw Error('추가 상담 횟수를 초과했습니다.');
    pcDaily_();d.group=r.data.group;d.parent=r.id;return pcAppend_(d,r.hash);});
}
function pcList(query,category,page){
  if(!pcProps_().getProperty('PC_DB_ID')||pcProps_().getProperty('PC_PUBLIC_PAUSE')==='YES')return {items:[],total:0};
  query=typeof query==='string'?query.trim().slice(0,100).toLowerCase():'';
  category=PC.categories.includes(category)?category:'';
  page=Math.max(0,Math.min(1000,Number.isInteger(page)?page:0));
  return pcLock_(()=>{const items=pcRows_(pcTab_(PC.publicTab),2).map(r=>JSON.parse(r[1]))
    .filter(r=>(!category||r.category===category)&&(!query||(r.id+' '+r.title+' '+r.question+' '+r.answer).toLowerCase().includes(query)))
    .sort((a,b)=>b.publishedAt.localeCompare(a.publishedAt));
    return {items:items.slice(page*10,page*10+10).map(r=>({id:r.id,category:r.category,title:r.title,question:r.question,answer:r.answer,publishedAt:r.publishedAt,aiAssisted:r.aiAssisted===true})),total:items.length};});
}
function pcDeletePublic_(ids){
  const s=pcTab_(PC.publicTab),rows=pcRows_(s,2);
  for(let i=rows.length-1;i>=0;i--)if(ids.includes(rows[i][0]))s.deleteRow(i+2);
}
function pcEraseGroup_(r){
  const rows=pcRows_(r.sheet,6),matched=rows.map((z,i)=>({z:z,row:i+2})).filter(x=>JSON.parse(x.z[5]).group===r.data.group);
  const ids=matched.map(x=>x.z[0]);pcDeletePublic_(ids);SpreadsheetApp.flush();
  const review=pcTab_('PC_REVIEW'),drafts=pcRows_(review,7);for(let i=drafts.length-1;i>=0;i--)if(ids.includes(drafts[i][0]))review.deleteRow(i+2);
  for(let i=matched.length-1;i>=0;i--)r.sheet.deleteRow(matched[i].row);SpreadsheetApp.flush();
}
function pcWithdraw(id,code){return pcLock_(()=>{const r=pcAuth_(id,code);pcEraseGroup_(r);return {ok:true};});}
