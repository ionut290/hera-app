const assert=require('node:assert/strict');
const fs=require('node:fs');
const {initializeTestEnvironment,assertFails,assertSucceeds}=require('@firebase/rules-unit-testing');
const {doc,setDoc,getDoc}=require('firebase/firestore');
(async()=>{
 assert.equal(process.env.FIRESTORE_EMULATOR_HOST,'127.0.0.1:8080');
 const env=await initializeTestEnvironment({projectId:'demo-cantieri-web-002',firestore:{host:'127.0.0.1',port:8080,rules:fs.readFileSync('candidate.rules','utf8')}});
 try{
  const tenant='demo-web-002',uid='synthetic-admin',other='synthetic-employee';
  const base='tenants/'+tenant, mirror='users/'+uid+'/memberships/'+tenant;
  const seed=async(value)=>env.withSecurityRulesDisabled(async c=>{
   const db=c.firestore();
   await setDoc(doc(db,base),{demo:true,status:'active',plan:'trial',trialDays:30,trialStartedAt:new Date()});
   await setDoc(doc(db,base+'/members/'+uid),{role:'admin',status:'active'});
   await setDoc(doc(db,base+'/joinRequests/'+other),{uid:other,status:'pending',email:'employee@example.test'});
   await setDoc(doc(db,mirror),value);
  });
  const db=env.authenticatedContext(uid,{email_verified:true,email:'admin@example.test'}).firestore();
  const read=()=>getDoc(doc(db,base+'/joinRequests/'+other));
  await seed({tenantId:tenant,status:'active',role:'admin'});
  await assertSucceeds(read());
  for(const value of [{tenantId:tenant,status:'inactive',role:'admin'},{tenantId:'different',status:'active',role:'admin'},{tenantId:tenant,status:'active',role:'employee'}]){
   await seed(value);await assertFails(read());
  }
  console.log('WEB_002_MIRRORED_ADMIN_GATE_PASS');
 }finally{await env.cleanup();}
})().catch(e=>{console.error(e);process.exitCode=1;});
