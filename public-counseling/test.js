function runTests(source,admin,html){
  const results=[],assert=(condition,msg)=>{if(!condition)throw Error(msg||'assertion failed');};
  const test=(name,fn)=>{try{fn();results.push({name,ok:true});}catch(e){results.push({name,ok:false,error:String(e.message||e)});}};
  const deny=fn=>{let blocked=false;try{fn();}catch(e){blocked=true;}assert(blocked,'expected rejection');};
  const props=new Map(),cache=new Map(),sheets={};let seq=0,active='PC_PRIVATE',selected=2;
  function sheet(name,width){
    const rows=[Array(width).fill('header')];
    return {rows,getLastRow:()=>rows.length,getName:()=>name,getActiveCell:()=>({getRow:()=>selected}),
      appendRow:r=>rows.push(r.slice()),deleteRow:i=>rows.splice(i-1,1),
      getRange:(r,c,n=1,m=1)=>({getValues:()=>rows.slice(r-1,r-1+n).map(z=>z.slice(c-1,c-1+m)),getValue:()=>rows[r-1][c-1],getFormulas:()=>Array.from({length:n},()=>Array(m).fill('')),
        setValues:v=>{for(let i=0;i<n;i++)for(let j=0;j<m;j++)rows[r+i-1][c+j-1]=v[i][j];}})};
  }
  sheets.PC_PRIVATE=sheet('PC_PRIVATE',6);sheets.PC_PUBLIC=sheet('PC_PUBLIC',2);sheets.PC_REVIEW=sheet('PC_REVIEW',7);
  const db={getSheetByName:n=>sheets[n],getActiveSheet:()=>sheets[active]};
  const ui={ButtonSet:{YES_NO:'yn'},Button:{YES:'yes'},alert:()=> 'yes'};
  const mocks={
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,String(v))})},
    CacheService:{getScriptCache:()=>({get:k=>cache.get(k)??null,put:(k,v)=>cache.set(k,v),remove:k=>cache.delete(k)})},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    SpreadsheetApp:{openById:()=>db,getActiveSpreadsheet:()=>db,flush:()=>{},getUi:()=>ui},
    Utilities:{getUuid:()=>('00000000-0000-4000-a000-'+String(++seq).padStart(12,'0')),formatDate:()=> '2026-12-11',
      DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1},computeDigest:(_a,v)=>Array.from({length:32},(_,i)=>{let n=i;for(let j=0;j<v.length;j++)n=(n*31+v.charCodeAt((j+i)%v.length))%256;return n;})},
    UrlFetchApp:{fetch:()=>{throw Error('NETWORK DISALLOWED IN TEST');}}
  };
  let api;
  test('서버와 관리자 JS 구문',()=>{api=new Function(...Object.keys(mocks),source+'\n'+admin+'\nreturn {pcConfig,pcChallenge,pcSubmit,pcList,pcStatus,pcFollowup,pcWithdraw,pcPrepare_,pcPublish_,pcDraft_,pcSweep_,pcSafeText_};')(...Object.values(mocks));});
  test('브라우저 JS 구문',()=>{const js=html.match(/<script>([\s\S]*?)<\/script>/)[1];new Function(js);});
  if(!api)return results;
  const setup=()=>{props.set('PC_DB_ID','mock-db');props.set('PC_PRIVACY_URL','https://example.invalid/privacy');props.set('PC_POLICY_VERSION','test-v1');props.set('PC_CONTACT','테스트 문의');props.set('PC_NOTICE','테스트 안내');props.set('PC_TRANSFER_BASIS','CONSENT');props.set('PC_TRANSFER_NOTICE','테스트 이전 고지');props.set('PC_ENABLED','YES');};
  const payload=(changes={})=>{const c=api.pcChallenge(),parts=c.question.match(/\d+/g).map(Number);return Object.assign({category:'정서와 마음',title:'고민을 나눕니다',body:'요즘 일상에서 마음이 복잡하고 새로운 생활 습관을 찾고 싶습니다.',adult:true,publicConsent:true,privacyConsent:true,sensitiveConsent:true,transferConsent:true,version:'test-v1',challenge:c.token,challengeAnswer:String(parts[0]+parts[1]),website:''},changes);};
  let first,second,hold;
  test('미설정 상태 접수 차단',()=>{assert(!api.pcConfig().enabled);deny(()=>api.pcChallenge());});
  test('개인정보 안내 설정 후 접수 활성화',()=>{setup();assert(api.pcConfig().enabled&&!api.pcConfig().ai);});
  test('별도 국외 이전 동의 누락 및 미확인 정책 차단',()=>{deny(()=>api.pcSubmit(payload({transferConsent:false})));props.delete('PC_TRANSFER_BASIS');assert(!api.pcConfig().enabled);props.set('PC_TRANSFER_BASIS','CONSENT');});
  test('민감정보/공개 동의 누락 거절',()=>{deny(()=>api.pcSubmit(payload({sensitiveConsent:false})));deny(()=>api.pcSubmit(payload({publicConsent:false})));});
  test('미성년자 및 이전 정책 버전 거절',()=>{deny(()=>api.pcSubmit(payload({adult:false})));deny(()=>api.pcSubmit(payload({version:'old'})));});
  test('이메일·전화 등 식별정보 입력 거절',()=>{deny(()=>api.pcSubmit(payload({body:'이메일 test@example.com 으로 연락해 주세요. 고민이 많습니다.'})));});
  test('정상 접수, 접수 전 비공개, 확인코드 발급',()=>{first=api.pcSubmit(payload());assert(first.state==='PENDING'&&first.code.length===64);assert(api.pcList('','',0).total===0);assert(api.pcStatus(first.id,first.code).state==='PENDING');});
  test('확인 문제 재사용 및 봇 입력 차단',()=>{const p=payload();api.pcSubmit(p);deny(()=>api.pcSubmit(p));deny(()=>api.pcSubmit(payload({website:'spam'})));});
  test('확인코드 오입력 차단',()=>{deny(()=>api.pcStatus(first.id,'0'.repeat(64)));deny(()=>api.pcWithdraw(first.id,'0'.repeat(64)));});
  test('위기 사례 자동 HOLD 및 관리자 공개 준비 차단',()=>{hold=api.pcSubmit(payload({body:'최근 죽고 싶다는 생각이 반복되고 혼자 있기 어렵습니다.'}));assert(hold.state==='HOLD');active='PC_PRIVATE';selected=sheets.PC_PRIVATE.rows.findIndex(z=>z[0]===hold.id)+1;deny(()=>api.pcPrepare_());});
  test('관리자 검토행 생성',()=>{active='PC_PRIVATE';selected=sheets.PC_PRIVATE.rows.findIndex(z=>z[0]===first.id)+1;api.pcPrepare_();assert(sheets.PC_REVIEW.rows[1][0]===first.id);active='PC_REVIEW';selected=2;});
  test('미검수 공개 및 AI 미동의 외부 전송 차단',()=>{const row=sheets.PC_REVIEW.rows[1];row[1]='생활 고민';row[2]='정제된 고민입니다. 새로운 생활 방식이 필요하다고 느낍니다.';row[3]='감정을 정리하고 작은 목표를 한 가지 정해 보는 방법을 제안합니다.';deny(()=>api.pcPublish_());row[4]='YES';deny(()=>api.pcDraft_());deny(()=>api.pcPublish_());});
  test('최종 승인 공개 및 비공개 데이터 제외',()=>{sheets.PC_REVIEW.rows[1][6]='YES';api.pcPublish_();const r=api.pcList('','',0);assert(r.total===1);assert(r.items[0].title==='생활 고민');assert(!('hash' in r.items[0])&&!('data' in r.items[0])&&!('code' in r.items[0]));assert(api.pcStatus(first.id,first.code).state==='PUBLISHED');assert(api.pcList(first.id,'',0).total===1);});
  test('공개 일시 중지',()=>{props.set('PC_PUBLIC_PAUSE','YES');assert(api.pcList('','',0).total===0);props.delete('PC_PUBLIC_PAUSE');});
  test('후속 상담은 독립 접수 및 공개 보류',()=>{second=api.pcFollowup(first.id,first.code,payload());assert(second.state==='PENDING');assert(api.pcStatus(second.id,first.code).state==='PENDING');assert(api.pcList('','',0).total===1);active='PC_PRIVATE';selected=sheets.PC_PRIVATE.rows.findIndex(z=>z[0]===second.id)+1;api.pcPrepare_();});
  test('철회 시 공개·원문·후속·검토 행 일괄 제거',()=>{api.pcWithdraw(first.id,first.code);assert(api.pcList('','',0).total===0);deny(()=>api.pcStatus(first.id,first.code));deny(()=>api.pcStatus(second.id,first.code));assert(!sheets.PC_REVIEW.rows.some(z=>z[0]===second.id));});
  test('90일 경과 기록 정리',()=>{const i=sheets.PC_PRIVATE.rows.findIndex(z=>z[0]===hold.id);sheets.PC_PRIVATE.rows[i][2]='2000-01-01T00:00:00.000Z';api.pcSweep_();deny(()=>api.pcStatus(hold.id,hold.code));});
  test('공개 웹앱 관리자 내부 함수 비노출 이름 검사',()=>{const declared=[...(source+'\n'+admin).matchAll(/^function\s+(\w+)\(/gm)].map(m=>m[1]).filter(n=>!n.endsWith('_')).sort();const allowed=['doGet','onOpen','pcChallenge','pcConfig','pcFollowup','pcList','pcStatus','pcSubmit','pcWithdraw'].sort();assert(JSON.stringify(declared)===JSON.stringify(allowed),declared.join(','));});
  return results;
}
if(typeof require==='function'&&typeof module!=='undefined'&&require.main===module){
 const fs=require('node:fs'),path=require('node:path'),base=__dirname;
 const get=n=>fs.readFileSync(path.join(base,n),'utf8');
 const results=runTests(get('Code.gs'),get('Admin.gs'),get('Index.html'));
 console.log(JSON.stringify(results,null,2));if(results.some(r=>!r.ok))process.exitCode=1;
}