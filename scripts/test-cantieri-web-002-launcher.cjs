const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),http=require('node:http');
const {chromium}=require('playwright');
(async()=>{
 assert.equal(process.env.FIRESTORE_EMULATOR_HOST,'127.0.0.1:8080');
 assert.equal(process.env.FIREBASE_AUTH_EMULATOR_HOST,'127.0.0.1:9099');
 const {initializeApp,deleteApp}=require('firebase-admin/app'),{getAuth}=require('firebase-admin/auth'),{getFirestore}=require('firebase-admin/firestore');
 const app=initializeApp({projectId:'varga-cantieri-v2-staging'}),db=getFirestore(app),auth=getAuth(app);
 const uid='web-002-synthetic-admin',tenant='demo-web-002',email='web002@example.test',password='Synthetic-Test-Only-42';
 await auth.createUser({uid,email,password,emailVerified:true,displayName:'Web test'});
 await db.doc('tenants/'+tenant).set({name:'Web test tenant',demo:true,status:'active',originalCreateEnabled:true,originalManualEnabled:true,originalArchivesEnabled:true,commesseWriteEnabled:true,snowCreateEnabled:true});
 await db.doc('tenants/'+tenant+'/members/'+uid).set({role:'admin',status:'active',demo:true});
 await db.doc('users/'+uid+'/memberships/'+tenant).set({tenantId:tenant,role:'admin',status:'active'});
 await db.doc('tenants/'+tenant+'/commesse/existing').set({nome:'Existing synthetic job',createdAt:new Date(),excelModelVersion:2});
 const root=path.join(__dirname,'web002-test');
 const server=http.createServer((req,res)=>{
  const rel=decodeURIComponent(new URL(req.url,'http://127.0.0.1').pathname).replace(/^\/+/, '')||'index.html';
  const file=path.resolve(root,rel);if(!file.startsWith(root+path.sep)||!fs.existsSync(file)||!fs.statSync(file).isFile()){res.writeHead(404);return res.end();}
  const mime={'.html':'text/html','.js':'application/javascript','.css':'text/css','.png':'image/png','.svg':'image/svg+xml'};
  res.writeHead(200,{'Content-Type':mime[path.extname(file)]||'application/octet-stream'});res.end(fs.readFileSync(file));
 });
 await new Promise(resolve=>server.listen(4173,'127.0.0.1',resolve));
 const browser=await chromium.launch({headless:true});
 try{
  const context=await browser.newContext({viewport:{width:1440,height:1000},serviceWorkers:'block'});
  const external=[];await context.route('**/*',route=>{const u=new URL(route.request().url());if(u.hostname==='127.0.0.1'&&['4173','8080','9099'].includes(u.port))return route.continue();external.push(u.origin);return route.abort();});
  const page=await context.newPage();page.setDefaultTimeout(25000);
  await page.goto('http://127.0.0.1:4173/');
  await page.locator('#submit').waitFor();
  await page.locator('#email').fill(email);await page.locator('#password').fill(password);await page.locator('#submit').click();
  await page.locator('[data-tenant="'+tenant+'"]').click();
  const frame=await (await page.locator('#runtime').elementHandle()).contentFrame();
  await frame.waitForFunction(()=>Boolean(window.__VARGA_ISOLATED_RUNTIME_CANDIDATE__?.isActive()));
  await frame.locator('#menu-toggle-btn').click();
  await frame.locator('#side-menu').waitFor({state:'visible'});
  assert.equal(await frame.locator('#side-menu').evaluate(el=>Math.round(el.getBoundingClientRect().width)),360);
  await frame.locator('#open-panel-commesse').click();
  await frame.locator('#open-new-commessa-btn').click();
  await frame.locator('#commessa-form').waitFor({state:'visible'});
  await frame.locator('#commessa-name').fill('Web 002 synthetic job');
  await frame.locator('#commessa-code').fill('WEB-002');
  await frame.locator('#commessa-form button[type=submit]').click();
  // A local optimistic snapshot is not a committed write. Wait for the
  // authoritative emulator server, without re-submitting the operation.
  const query=db.collection('tenants/'+tenant+'/commesse').where('nome','==','Web 002 synthetic job');
  let committed=null;
  for(let i=0;i<60;i++){
   const snap=await query.get();
   assert.ok(snap.size<=1,'Duplicate commessa created');
   if(snap.size===1){committed=snap.docs[0];break;}
   await new Promise(resolve=>setTimeout(resolve,250));
  }
  assert.ok(committed,'Commessa not committed to authoritative Firestore within 15 seconds');
  const serverRead=await frame.evaluate(async()=>{const s=window.__VARGA_ISOLATED_RUNTIME_CANDIDATE__;const q=await s.session.firestore.collection('commesse').where('nome','==','Web 002 synthetic job').get({source:'server'});return {size:q.size,id:q.docs[0]?.id};});
  assert.deepEqual(serverRead,{size:1,id:committed.id});
  console.log('WEB_002_COMMESSA_SERVER_COMMIT_OK');
  await page.locator('#company-return').click();await page.locator('#logout').click();
  await page.locator('#login').waitFor({state:'visible'});
  assert.equal(await page.locator('#runtime').isHidden(),true);
  assert.deepEqual(external,[]);
  console.log('WEB_002_ONLINE_LAUNCHER_LOCAL_ACCEPTANCE_OK');
 }finally{await browser.close();await new Promise(resolve=>server.close(resolve));await deleteApp(app);}
})().catch(e=>{console.error(e);process.exitCode=1;});
