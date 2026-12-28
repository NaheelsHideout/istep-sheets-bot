const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');
const src=fs.readFileSync(require('node:path').join(__dirname, 'index.js'),'utf8').replace(/^import .*$/gm,'').split('main().catch')[0];
function setup({drive=false, old=false, empty=false, html=false, stale=false, changed=false, block=false}={}){
  let now=Date.now(), waits=0, written=[], browserCount=0, opened=0;
  const env = { GOOGLE_SHEET_ID:'dummy', GOOGLE_SERVICE_ACCOUNT_JSON:'{}',
   ...(drive ? {ISTEP_DRIVE_FILE_ID:'test'} : { ISTEP_LOGIN_URL:'https://test.invalid/login', ISTEP_REPORT_URL:'https://test.invalid/report', ISTEP_FILES_URL:'https://test.invalid/files', ISTEP_USERNAME:'test', ISTEP_PASSWORD:'test'})};
  const page = {
    on(event,fn){assert.equal(event,'response'); this.send=fn},
    mainFrame(){return page}, isClosed(){return false},
    async goto(){opened++; this.text=block?'Performing security verification':'Login'; this.respond(block)},
    respond(challenge, type='document', origin='https://test.invalid'){
      this.send({request:()=>({resourceType:()=>type,serviceWorker:()=>null,frame:()=>page}),status:()=>challenge?403:200,
        headers:()=>challenge?{'cf-mitigated':'challenge','cf-ray':'0123456789abcdef-AMS'}:{},url:()=>origin+'/route'})
    },
    locator(s){assert.equal(s,'body'); return {innerText:async()=>this.text}},
    async waitForTimeout(ms){waits++;now+=ms; this.tick?.(waits)},async waitForLoadState(){},
  };
  const writes = { clear:async a=>written.push(a.range),update:async a=>written.push(a.range)};
  const google={auth:{GoogleAuth:class{}}, sheets:()=>({spreadsheets:{values:writes}}), drive:()=>({files:{get:async p=>{
    if(p.alt==='media')return {data:Buffer.from(html?'<!doctype html>':'PK\x03\x04')};
    return {data:{version:changed&&p.fields==='version'?2:1, name:old?'wrong.xlsx':ctx.getMtdRangeForIstep().expectedExportName}};
  }}})};
  const XLSX={read:()=>({SheetNames:['A'],Sheets:{A:{}}}),utils:{sheet_to_json:()=>[['Reference ID','Subject','Ticket Score','Catalogue Date & Time'],...(empty?[]:[['TH-1','Add new item','75%',stale?'2001-02-01':ctx.getMtdRangeForIstep().toDateValue+' 12:00:00']])]}};
  let blob;
  const ctx=vm.createContext({process:{env,argv:drive?['--from-drive']:[]}, console:{log(){}}, URL, Buffer,
    fs:{writeFileSync:(_,b)=>{blob=b},existsSync:()=>!!blob,readFileSync:()=>blob},
    Date:class extends Date{static now(){return now}},google,XLSX,chromium:{launch:async()=>{browserCount++;return {newPage:async()=>page,close:async()=>{}}}}});
  vm.runInContext(src,ctx);
  return {ctx,page,written,get waits(){return waits},get browserCount(){return browserCount},get opened(){return opened}};
}
test('normal login page needs no challenge wait',async()=>{
 const x=setup(); x.ctx.monitorVerification(x.page);await x.ctx.openIstep(x.page,'https://test.invalid','login');assert.equal(x.waits,0);
});
test('temporary verification clears without reload',async()=>{
 const x=setup({block:true});x.ctx.monitorVerification(x.page);
 x.page.tick=n=>{if(n===2){x.page.text='Login';x.page.respond(false)}};
 await x.ctx.openIstep(x.page,'https://test.invalid','login');assert.equal(x.waits,2);assert.equal(x.opened,1);
});
test('permanent challenge reports the ray, waits 60s and makes no writes',async()=>{
 const x=setup({block:true});await assert.rejects(x.ctx.main(),/blocked login.*0123456789abcdef/);assert.equal(x.waits,60);assert.deepEqual(x.written,[]);
});
test('visible human check without header',async()=>{
 const x=setup(); x.ctx.monitorVerification(x.page);x.page.text='Verify you are human';
 await assert.rejects(x.ctx.waitForAccess(x.page,'report',0),/blocked report/);
});
test('challenged iStep API fails closed, third-party fetch ignored',async()=>{
 const x=setup(); x.ctx.monitorVerification(x.page);x.page.text='Normal';x.page.respond(true,'fetch','https://other.invalid');
 await x.ctx.waitForAccess(x.page,'report');x.page.respond(true,'xhr');
 await assert.rejects(x.ctx.waitForAccess(x.page,'export'),/blocked export/);assert.equal(x.waits,0);
});
test('Drive runs independently and refreshes both tabs',async()=>{
 const x=setup({drive:true});await x.ctx.main();assert.equal(x.browserCount,0);assert.deepEqual(x.written,['Raw_iStep!A:Z','Raw_iStep!A1','Summary!A:B','Summary!A1']);
});
for(const [key,re] of [['old',/month-to-date/],['empty',/No rows/],['html',/XLSX/],['stale',/current month/],['changed',/changed during/]]){
 test('no writes for '+key+' Drive file',async()=>{const x=setup({drive:true,[key]:true});await assert.rejects(x.ctx.main(),re);assert.deepEqual(x.written,[])});
}
test('login resumes and submits exactly once when access returns', async()=>{
 const x=setup({block:true});x.ctx.monitorVerification(x.page);
 let submits=0, fields=[];
 x.page.tick=n=>{if(n===1){x.page.text='Login';x.page.respond(false)}};
 const body=x.page.locator.bind(x.page);
 x.page.locator=s=>s==='body'?body(s):{
   first(){return this}, async waitFor(){}, async count(){return submits?0:1},
   async isVisible(){return true}, async fill(){fields.push(s)}, async click(){submits++}
 };
 x.page.waitForLoadState=async()=>{};
 await x.ctx.login(x.page);
 assert.deepEqual(fields,['input[name="email"]','input[name="password"]']);assert.equal(submits,1);
});
