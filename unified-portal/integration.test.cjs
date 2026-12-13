const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const root=path.resolve(__dirname,'..','unified-review');
const read=p=>fs.readFileSync(path.join(root,p),'utf8');
test('original auth gate and one Firebase application namespace',()=>{
 const g=read('gestionale/app-cloud.js'), c=read('firebase-config.js'), a=read('app.js');
 assert(g.includes("a.name==='[DEFAULT]')||firebase.initializeApp(cfg)"));
 assert(a.includes('firebase.app()')&&a.includes('firebase.initializeApp(firebaseConfig)'));
 assert(g.includes('window.authorizeCloudUser(u)')&&g.includes('if(allowed)'));
 for(const key of ['projectId','authDomain','appId']){
  const re=new RegExp(key+'\\s*:\\s*["\\\']([^"\\\']+)["\\\']');
  assert.equal(g.match(re)[1],c.match(re)[1]);
 }
});
test('review builds do not route into another site or transfer a token',()=>{
 const s=read('gestionale/desktop-varga-navigation.js');
 assert(!s.includes('httpsCallable')&&!s.includes('signInWith')&&!s.includes('vargaSso'));
 let dest=null, handler,hidden;
 const b={set hidden(v){hidden=v},set onclick(v){handler=v},disabled:false};
 const body={classList:{contains:x=>x==='auth-ready'}};
 const document={readyState:'complete',body,getElementById:id=>id==='openVargaCantieriDesktop'?b:null};
 const window={matchMedia:()=>({matches:true,addEventListener(){}}),confirm:()=>true,location:{assign:p=>dest=p}};
 const cloudAuth={currentUser:{uid:'fixture'}};
 vm.runInNewContext(s,{window,document,cloudAuth});
 assert.equal(hidden,false);handler();assert.equal(dest,'/');
 dest=null;cloudAuth.currentUser=null;handler();assert.equal(dest,null);
});
test('both workspaces and assets exist; SW excludes office path only',()=>{
 assert(read('index.html').includes('20261213-dc1'));
 assert(read('index.html').includes('varga-unified-review'));
 assert(read('gestionale/index.html').includes('openVargaCantieriDesktop'));
 assert(read('unified-cantieri-navigation.js').includes("a.href='/gestionale/'"));
 const sw=read('sw.js');
 const should=sw.slice(sw.indexOf('const shouldHandleRequest'),sw.indexOf('const canCacheResponse'));
 const fn=vm.runInNewContext(should+';shouldHandleRequest',{self:{location:{origin:'https://fixture.invalid'}},CACHEABLE_DESTINATIONS:new Set(['document','script']),hasNoStoreDirective:()=>false,isDynamicEndpoint:()=>false});
 const req={method:'GET',destination:'document',headers:{}};
 assert.equal(fn(req,new URL('https://fixture.invalid/gestionale/')),false);
 assert.equal(fn(req,new URL('https://fixture.invalid/gestionale/app.js')),false);
 assert.equal(fn(req,new URL('https://fixture.invalid/')),true);
 assert.equal(fn(req,new URL('https://fixture.invalid/piano-neve/index.html')),true);
});
