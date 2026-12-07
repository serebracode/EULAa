// Real HTTPS/SDK bootstrap and a separate, explicitly simulated Word API UI test.
const { chromium }=require('playwright');
const fs=require('node:fs'),path=require('node:path'),os=require('node:os'),https=require('node:https'),{spawn,spawnSync}=require('node:child_process'),assert=require('node:assert/strict');
const root=path.resolve(__dirname,'../..'),app=path.join(root,'release/local-panel/License Builder Local Panel.app'),binary=path.join(app,'Contents/MacOS/LocalPanel'),web=path.join(app,'Contents/Resources/web');
const dir=fs.mkdtempSync(path.join(os.tmpdir(),'lb-panel-browser-')),cert=path.join(dir,'credentials'),report={wordRuntimeTested:false,actualSDK:[],mockUITested:false};
function health(){return new Promise(resolve=>{const r=https.get('https://localhost:43127/health',{rejectUnauthorized:false},res=>{res.resume();resolve(res.statusCode===200)});r.on('error',()=>resolve(false));});}
(async()=>{let server,browser;try{
 const prepared=spawnSync(binary,['--certificate',cert],{encoding:'utf8'});assert.equal(prepared.status,0,prepared.stderr);
 server=spawn(binary,['--serve',web,cert],{stdio:['ignore','ignore','pipe']});let error='';server.stderr.on('data',d=>error+=d);
 for(let i=0;i<100&&!await health();i++)await new Promise(r=>setTimeout(r,50));assert(await health(),error);
 browser=await chromium.launch({executablePath:process.env.STF_CHROME||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',headless:true,args:['--disable-background-networking','--disable-component-update','--disable-sync','--no-first-run']});
 for(const platform of ['Mac','Win32']){
  const context=await browser.newContext({ignoreHTTPSErrors:true,serviceWorkers:'block'}),requests=[],external=[];
  await context.route('**/*',route=>{const u=new URL(route.request().url());if(u.origin!=='https://localhost:43127'){external.push(u.origin);return route.abort();}requests.push(u.pathname);return route.continue();});
  const page=await context.newPage();await page.goto('https://localhost:43127/index.html?_host_Info=Word$'+platform+'$'+(platform==='Mac'?'16.00':'16.01')+'$ru-ru',{waitUntil:'domcontentloaded'});await page.waitForTimeout(1500);
  assert(requests.includes('/vendor/office.js'));assert(requests.includes('/vendor/microsoftajax.js'));
  assert(requests.some(p=>p.startsWith('/vendor/word-'+platform.toLowerCase()+'-')),requests.join('\n'));
  assert.equal(external.length,0,'Unexpected external request: '+external.join(','));
  report.actualSDK.push({platform,requestedPaths:requests,externalRequests:external,diagnostics:await page.evaluate(()=>window.probeDiagnostics)});
  await context.close();
 }
 const context=await browser.newContext({ignoreHTTPSErrors:true,serviceWorkers:'block'});
 await context.route('**/*',route=>new URL(route.request().url()).origin==='https://localhost:43127'?route.continue():route.abort());
 await context.route('**/vendor/office.js',route=>route.fulfill({contentType:'text/javascript',body:`window.Office={HostType:{Word:'Word'},context:{requirements:{isSetSupported:()=>true}},onReady:callback=>Promise.resolve().then(()=>callback({host:'Word',platform:'Mac (SIMULATED)'}))};const controls=[{id:1,title:'Клиент',tag:'LBV_one'},{id:2,title:'Дата',tag:'LBV_two'},{id:3,title:'Other',tag:'unrelated'}];window.Word={run:async callback=>callback({sync:async()=>{},document:{getSelection:()=>({text:'Секретное название клиента',load:()=>{}}),contentControls:{items:controls,load:()=>{},getById:id=>({getRange:()=>({select:()=>window.fixtureSelected=id})})}}})};`}));
 const page=await context.newPage();await page.goto('https://localhost:43127/');await page.locator('#read').waitFor({state:'visible'});await page.waitForFunction(()=>!document.getElementById('read').disabled);
 assert.equal(await page.locator('#marks li').count(),2);await page.locator('#read').click();await page.waitForFunction(()=>document.getElementById('selection').textContent.includes('Секретное'));
 await page.locator('#search').fill('клиент');assert.equal(await page.locator('#marks li').count(),1);await page.locator('#marks button').click();assert.equal(await page.evaluate(()=>window.fixtureSelected),1);
 await page.locator('#search').fill('<img src=x onerror=alert(1)>');assert.equal(await page.locator('#marks li').count(),0);assert.equal(await page.locator('#marks img').count(),0);await page.locator('#search').fill('');
 await page.evaluate(async()=>{const script=document.createElement('script');script.src='https://example.invalid/blocked.js?private=SECRET_QUERY';document.head.append(script);await fetch('https://example.invalid/blocked?private=SECRET_QUERY').catch(()=>{});});await page.waitForFunction(()=>window.probeDiagnostics.blocked.length>=2);
 await page.locator('summary').click();const diagnostic=await page.locator('#diagnostics').textContent();assert(!diagnostic.includes('Секретное'));assert(!diagnostic.includes('LBV_one'));assert(!diagnostic.includes('SECRET_QUERY'));assert(diagnostic.includes('example.invalid'));
 await page.locator('#copy-report').click();await page.waitForFunction(()=>document.getElementById('report-status').textContent.length>0);
 const download=page.waitForEvent('download');await page.locator('#report').click();const saved=await download;await saved.saveAs(path.join(dir,'diagnostic.json'));assert(!fs.readFileSync(path.join(dir,'diagnostic.json'),'utf8').includes('Секретное'));
 await page.locator('summary').click();await page.locator('.eyebrow').evaluate(node=>node.textContent='ДЕМОНСТРАЦИЯ · WORD ИМИТИРУЕТСЯ');
 const shots=path.join(root,'release/local-panel/screenshots');fs.mkdirSync(shots,{recursive:true});
 for(const width of [260,320,480]){await page.setViewportSize({width,height:760});assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),'Horizontal overflow '+width);await page.screenshot({path:path.join(shots,'panel-'+width+'.png'),fullPage:true});}
 report.mockUITested=true;await context.close();fs.writeFileSync(path.join(root,'release/local-panel/browser-verification.json'),JSON.stringify(report,null,2));console.log('PASS: real local SDK bootstrap Mac/Win32, zero external requests; simulated Word UI, privacy, search, report and 260/320/480px layouts. Word itself NOT tested.');
}finally{if(browser)await browser.close();if(server){server.kill();await new Promise(r=>server.once('exit',r));}fs.rmSync(dir,{recursive:true,force:true});}})().catch(e=>{console.error(e);process.exit(1)});
