const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),http=require('node:http');
const {chromium}=require('playwright');
(async()=>{
 assert.equal(process.env.FIREBASE_AUTH_EMULATOR_HOST,'127.0.0.1:9099');
 const root=path.join(__dirname,'web002-test');
 const server=http.createServer((req,res)=>{
  const rel=decodeURIComponent(new URL(req.url,'http://127.0.0.1').pathname).replace(/^\/+/, '')||'index.html';
  const file=path.resolve(root,rel);if(!file.startsWith(root+path.sep)||!fs.existsSync(file)||!fs.statSync(file).isFile()){res.writeHead(404);return res.end();}
  const mime={'.html':'text/html','.js':'application/javascript','.css':'text/css'};
  res.writeHead(200,{'Content-Type':mime[path.extname(file)]||'application/octet-stream'});res.end(fs.readFileSync(file));
 });
 await new Promise(resolve=>server.listen(4174,'127.0.0.1',resolve));
 const browser=await chromium.launch({headless:true});
 try{
  const context=await browser.newContext({serviceWorkers:'block'});
  const external=[];await context.route('**/*',route=>{const u=new URL(route.request().url());if(u.hostname==='127.0.0.1'&&['4174','8080','9099'].includes(u.port))return route.continue();if(u.origin==='https://apis.google.com'&&route.request().resourceType()==='script')return route.continue();external.push(u.origin);return route.abort();});
  const page=await context.newPage();page.setDefaultTimeout(25000);page.on('console',m=>{if(m.type()==='error')console.log('SOCIAL_BROWSER_ERROR',m.text().slice(0,350));});
  await page.goto('http://127.0.0.1:4174/');
  for(const [id,provider] of [['google-login','google.com'],['apple-login','apple.com']]){
   const btn=page.locator('#'+id);await btn.waitFor();
   let popup;try{[popup]=await Promise.all([page.waitForEvent('popup'),btn.click()]);}catch(error){console.error('SOCIAL_POPUP_DIAGNOSTIC',provider,await page.locator('#status').textContent(),external);throw error;}
   await popup.waitForURL(u=>u.hostname==='127.0.0.1'&&u.port==='9099'&&u.searchParams.get('providerId')===provider,{timeout:20000});
   assert.equal(await page.locator('#runtime').isHidden(),true);
   await popup.close();
   await page.waitForFunction(()=>!document.getElementById('google-login').disabled&&!document.getElementById('apple-login').disabled,{},{timeout:20000});
   assert.match(await page.locator('#status').textContent(),/annullato/);
   console.log('WEB_002_SOCIAL_POPUP_AND_CANCEL_OK '+provider);
  }
  assert.deepEqual(external,[]);
 }finally{await browser.close();await new Promise(resolve=>server.close(resolve));}
})().catch(e=>{console.error(e);process.exitCode=1;});
