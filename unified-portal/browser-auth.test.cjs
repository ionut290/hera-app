// Real Firebase SDKs, but never real Firebase credentials or network. Fixture-only identity.
const {chromium}=require('playwright');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const http=require('node:http');
const path=require('node:path');
const root=process.env.VARGA_TEST_DIR;
assert(root);
const port=4173;
const origin='http://127.0.0.1:'+port;
const emulator='http://127.0.0.1:9099';
const cfg={apiKey:'fake-varga-unified-key',authDomain:'demo-varga-unified.firebaseapp.com',projectId:'demo-varga-unified',appId:'1:123:web:fixture'};
const versions={office:'10.12.5',field:'12.18.0'};
function fixture(kind){
 const v=versions[kind];
 return '<!doctype html><meta charset="utf-8"><title>isolated auth '+kind+'</title>'+
 '<script src="/sdk/'+v+'/firebase-app-compat.js"></script>'+
 '<script src="/sdk/'+v+'/firebase-auth-compat.js"></script>'+
 '<script>firebase.initializeApp('+JSON.stringify(cfg)+');window.fixtureAuth=firebase.auth();fixtureAuth.useEmulator('+JSON.stringify(emulator)+',{disableWarnings:true});window.readyUser=new Promise(resolve=>{let unsub=fixtureAuth.onAuthStateChanged(u=>{unsub();resolve(u?{uid:u.uid,email:u.email}:null)})});</script>';
}
const server=http.createServer((req,res)=>{
 const url=new URL(req.url,origin);
 const match=url.pathname.match(/^\/sdk\/(10\.12\.5|12\.18\.0)\/(firebase-(?:app|auth)-compat\.js)$/);
 if(match){res.writeHead(200,{'Content-Type':'application/javascript','Cache-Control':'no-store'});return res.end(fs.readFileSync(path.join(root,match[1],match[2])))}
 if(url.pathname==='/office/'||url.pathname==='/field/'){res.writeHead(200,{'Content-Type':'text/html','Cache-Control':'no-store'});return res.end(fixture(url.pathname.slice(1,-1)))}
 res.writeHead(404);res.end();
});
(async()=>{
 await new Promise((ok,fail)=>{server.once('error',fail);server.listen(port,'127.0.0.1',ok)});
 const browser=await chromium.launch({headless:true});
 try {
  for(const persistence of ['LOCAL','SESSION']){
   const context=await browser.newContext({serviceWorkers:'block'});
   const blocked=[];
   await context.route('**/*',route=>{
    const u=new URL(route.request().url());
    if(u.origin===origin||u.origin===emulator)return route.continue();
    blocked.push(u.origin);return route.abort();
   });
   const p=await context.newPage();
   const email='fixture-'+persistence.toLowerCase()+'@example.invalid';
   const password='local-emulator-only-password';
   await p.goto(origin+'/office/');
   assert.equal(await p.evaluate(()=>window.readyUser),null);
   const id=await p.evaluate(async({email,password,persistence})=>{
    await fixtureAuth.setPersistence(firebase.auth.Auth.Persistence[persistence]);
    const result=await fixtureAuth.createUserWithEmailAndPassword(email,password);
    return result.user.uid;
   },{email,password,persistence});
   assert(id);
   await p.goto(origin+'/field/');
   assert.deepEqual(await p.evaluate(()=>window.readyUser),{uid:id,email});
   await p.evaluate(()=>fixtureAuth.signOut());
   await p.goto(origin+'/office/');
   assert.equal(await p.evaluate(()=>window.readyUser),null);
   await p.goto(origin+'/field/');
   const reverse=await p.evaluate(async({email,password,persistence})=>{
    await fixtureAuth.setPersistence(firebase.auth.Auth.Persistence[persistence]);
    return (await fixtureAuth.signInWithEmailAndPassword(email,password)).user.uid;
   },{email,password,persistence});
   assert.equal(reverse,id);
   await p.goto(origin+'/office/');
   assert.deepEqual(await p.evaluate(()=>window.readyUser),{uid:id,email});
   await p.evaluate(()=>fixtureAuth.signOut());
   await p.goto(origin+'/field/');
   assert.equal(await p.evaluate(()=>window.readyUser),null);
   assert.deepEqual(blocked,[]);
   console.log('UNIFIED_AUTH_SESSION_AND_LOGOUT_OK',persistence);
   await context.close();
  }
 } finally {await browser.close();await new Promise(ok=>server.close(ok))}
})().catch(err=>{console.error(err);server.close();process.exitCode=1;});
