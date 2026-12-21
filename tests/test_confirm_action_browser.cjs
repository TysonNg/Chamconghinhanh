const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const puppeteer = require('../zalo-service/node_modules/puppeteer-core');
const script = name => fs.readFileSync(path.join(__dirname,'../static/js',name),'utf8');
const browsers = [ ['Chrome','Google/Chrome/Application/chrome.exe'], ['Edge','Microsoft/Edge/Application/msedge.exe'] ];
for (const [name,relative] of browsers) {
 const executablePath=[process.env.PROGRAMFILES,process.env['PROGRAMFILES(X86)'],process.env.LOCALAPPDATA].filter(Boolean).map(root=>path.join(root,relative)).find(candidate=>fs.existsSync(candidate));
 test('real '+name+' confirmation lifecycle', {timeout:60000,skip:!executablePath && name+' unavailable'}, async () => {
 const browser = await puppeteer.launch({executablePath,headless:true,args:['--no-sandbox']});
 try {
  const page=await browser.newPage();
  await page.setContent('<button id="trigger">Delete</button><button id="outside">Outside</button>');
  await page.addScriptTag({content:script('confirm-action.js')});
  await page.evaluate(()=>{window.confirm=()=>false;});
  const open=async()=>{await page.evaluate(()=>{document.querySelector('#trigger').focus();document.body.style.overflow='auto';window.result=null;confirmAction('<img src=x> Delete?').then(v=>window.result=v);});};
  for(const mode of ['cancel','escape','outside','accept']) {
   await open();
   assert.equal(await page.$eval('#confirm-action-message',el=>el.textContent),'<img src=x> Delete?');
   assert.equal(await page.$eval('#confirm-action-message',el=>el.children.length),0);
   assert.equal(await page.evaluate(()=>confirmAction('duplicate')),false);
   assert.equal(await page.$$eval('[role=alertdialog]',els=>els.length),1);
   await page.focus('#outside');
   assert.equal(await page.evaluate(()=>document.activeElement.dataset.confirm),'cancel');
   await page.keyboard.press('Tab');
   assert.equal(await page.evaluate(()=>document.activeElement.dataset.confirm),'accept');
   if(mode==='escape') await page.keyboard.press('Escape');
   else if(mode==='outside') await page.click('#confirm-action-backdrop',{offset:{x:2,y:2}});
   else await page.click(`[data-confirm="${mode}"]`);
   assert.equal(await page.evaluate(()=>window.result),mode==='accept');
   assert.equal(await page.$('#confirm-action-backdrop'),null);
   assert.equal(await page.evaluate(()=>document.body.style.overflow),'auto');
   assert.equal(await page.evaluate(()=>document.activeElement.id),'trigger');
  }
  await page.evaluate(()=>{window.confirm=()=>{throw new Error('Native confirmation used');};window.result=null;confirmAction({title:'<b>Title</b>',message:'<img src=x> Message',confirmLabel:'<i>Proceed</i>'}).then(v=>window.result=v);});
  for(const [selector,value] of [['#confirm-action-title','<b>Title</b>'],['#confirm-action-message','<img src=x> Message'],['[data-confirm=accept]','<i>Proceed</i>']]) {
   assert.equal(await page.$eval(selector,el=>el.textContent),value);assert.equal(await page.$eval(selector,el=>el.children.length),0);
  }
  await page.click('[data-confirm=accept]');assert.equal(await page.evaluate(()=>result),true);
  await page.reload();
  await page.setContent('<button id="trigger">Delete</button><button id="outside">Outside</button>');
  await page.addScriptTag({content:script('confirm-action.js')});
  await page.evaluate(()=>{window.confirm=()=>{throw new Error('Native confirmation after reload');};});
  await open();await page.click('[data-confirm=accept]');assert.equal(await page.evaluate(()=>result),true);
  // Exercise an app.js delete handler with its real shared request guard.
  const app=script('app.js');
  const api=app.slice(app.indexOf('async function parseJsonResponse'),app.indexOf('// ==================== Vietnamese'));
  const deletion=app.slice(app.indexOf('async function deleteResultFile'),app.indexOf('\n//',app.indexOf('async function deleteResultFile')));
  const guardStart=app.indexOf('// Keep destructive actions pending');
  const guards=app.slice(guardStart,app.indexOf('})();',guardStart)+5);
  const guardedNames=[...guards.matchAll(/(\w+) = guard\(/g)].map(match=>match[1]);
  await page.addScriptTag({content:guardedNames.filter(name=>name!=='deleteResultFile').map(name=>`function ${name}(){}`).join('\n')});
  await page.addScriptTag({content:api+'\n'+deletion+'\n'+guards});
  await page.evaluate(()=>{window.appCalls=0;window.showToast=()=>{};window.loadResults=()=>{};window.fetch=async()=>{appCalls++;return {ok:false,status:500,text:async()=>JSON.stringify({success:true,error:'mock failure'})};}; document.querySelector('#trigger').onclick=()=>deleteResultFile('test.docx');});
  await page.click('#trigger');
  await page.evaluate(()=>deleteResultFile('test.docx'));
  assert.equal(await page.$eval('#trigger',b=>b.disabled),true);
  await page.click('[data-confirm=accept]');
  await page.waitForFunction(()=>!document.querySelector('#trigger').disabled);
  assert.equal(await page.evaluate(()=>appCalls),1);
  assert.equal(await page.evaluate(()=>document.activeElement.id),'trigger');
 } finally { await browser.close(); }
});

}
