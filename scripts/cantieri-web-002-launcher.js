import firebase from 'firebase/compat/app';
import 'firebase/compat/auth';
import 'firebase/compat/firestore';
import {createOriginalWebGoogleLogin} from './web-002-original-google.mjs';
import {connectLocalFirebase,makeStagingWebConfig} from '../firebase-runtime-provider.mjs';
import {createOriginalRuntimeEntry} from '../original-runtime-entry.mjs';
import {createLegacyFirebaseNamespace} from '../legacy-firebase-namespace.mjs';

const $=id=>document.getElementById(id);
const HOST='varga-cantieri-v2-staging--cantieri-web-001-udlq8f99.web.app';
const live=__VC_WEB_ONLINE__;
const expectedPath='/web002/';
function checkOrigin(){
 if(live){
  if(location.protocol!=='https:'||location.hostname!==HOST||location.pathname!==expectedPath)throw Error('Staging Web origin required');
 }else if(location.hostname!=='127.0.0.1'||location.protocol!=='http:')throw Error('Local test origin required');
}
function msg(s){$('status').textContent=s;}
function fail(error){
 const messages={
  'auth/invalid-credential':'Email o password non valide. Se usi Google o Apple, scegli il relativo pulsante.',
  'auth/wrong-password':'Email o password non valide.',
  'auth/user-not-found':'Email o password non valide.',
  'auth/popup-closed-by-user':'Accesso annullato. Puoi riprovare.',
  'auth/cancelled-popup-request':'Accesso annullato. Puoi riprovare.',
  'auth/popup-blocked':'Il browser ha bloccato la finestra di accesso. Consenti i popup e riprova.',
  'auth/unauthorized-domain':'Il dominio Web non è autorizzato da Firebase.',
  'auth/operation-not-allowed':'Il metodo di accesso non è disponibile nello staging.',
  'auth/account-exists-with-different-credential':'Usa il metodo già associato al tuo account. Nessun collegamento automatico viene effettuato da questa app.',
  'auth/network-request-failed':'Connessione non riuscita. Riprova.',
  'auth/too-many-requests':'Troppi tentativi. Riprova più tardi.'
 };
 msg(messages[error?.code]||'Accesso non disponibile. Verifica il metodo di accesso e l’appartenenza a un’azienda di staging.');
}
async function start(){
 checkOrigin();
 const apiKey=live?__VC_WEB_API_KEY__:'demo-local-emulator-key';
 let auth,db,statics;
 if(live){
  const app=firebase.initializeApp(makeStagingWebConfig(apiKey));
  auth=app.auth();db=app.firestore();
  await auth.setPersistence(firebase.auth.Auth.Persistence.NONE);
  statics=Object.freeze({FieldValue:firebase.firestore.FieldValue,FieldPath:firebase.firestore.FieldPath,Timestamp:firebase.firestore.Timestamp,GeoPoint:firebase.firestore.GeoPoint});
 }else ({auth,db,statics}=await connectLocalFirebase({firebase,location}));
 const entry=createOriginalRuntimeEntry({auth,db});
 let prepared=null,revision=0,authBusy=false;
 function setBusy(busy){authBusy=busy;for(const id of ['submit','google-login','apple-login'])$(id).disabled=busy;}
 function closeFrame(){
  revision++;prepared=null;entry.leave();
  const old=$('runtime'),frame=old.cloneNode(false);frame.removeAttribute('src');frame.hidden=true;old.replaceWith(frame);
  document.body.classList.remove('in-company');
  $('company-return').hidden=true;
 }
 Object.defineProperty(window,'__vargaLocalRuntime',{value:()=>{
  if(!prepared?.session.isActive())throw Error('Verified company required');
  return prepared;
 },writable:false,configurable:false});
 Object.defineProperty(window,'__vargaCompanyDocumentsEnabled',{value:()=>false});
 Object.defineProperty(window,'__vargaOpenCompanyDocuments',{value:()=>false});
 function showRuntime(s){
  const namespace=createLegacyFirebaseNamespace({prepared:s,statics});
  const view=Object.freeze({projectId:s.projectId,session:s.session,auth:namespace.auth(),approval:s.approval,localStorage:s.localStorage,sessionStorage:s.sessionStorage,isActive:s.isActive});
  prepared=Object.freeze({session:view,namespace,apiKey});
  $('runtime').src='original.html';$('runtime').hidden=false;
  $('company-return').hidden=false;document.body.classList.add('in-company');
 }
 async function refresh(user){
  closeFrame();const seq=revision;
  $('companies').replaceChildren();$('login').hidden=!!user;$('social-login').hidden=!!user;$('logout').hidden=!user;
  if(!user){msg('Accedi con il tuo account Varga Cantieri di staging.');return;}
  msg('Verifica delle aziende autorizzate…');
  try{
   await user.reload();
   const token=await user.getIdTokenResult(true);
   if(seq!==revision||auth.currentUser?.uid!==user.uid)return;
   if(token.claims.email_verified!==true||token.claims.apple_review===true){msg('È richiesto un account staging con email verificata.');return;}
   const memberships=await db.collection('users/'+user.uid+'/memberships').get({source:'server'});
   const options=[];
   for(const item of memberships.docs){
    if(item.data().status!=='active'||item.data().tenantId!==item.id||!['admin','supervisor','employee'].includes(item.data().role))continue;
    if(seq!==revision||auth.currentUser?.uid!==user.uid)return;
    try{
     const s=await entry.enter(item.id);
     const approval=await s.approval.verify(user);
     if(approval.allowed&&s.session.company.demo===true)options.push({id:item.id,name:s.session.company.name,role:s.session.context.role});
    }catch{}finally{entry.leave();}
   }
   if(seq!==revision||auth.currentUser?.uid!==user.uid)return;
   for(const opt of options){
    const button=document.createElement('button');button.type='button';button.dataset.tenant=opt.id;
    button.textContent=opt.name+' — '+opt.role;
    button.onclick=async()=>{
     closeFrame();const selected=revision;msg('Apertura azienda…');
     try{
      const s=await entry.enter(opt.id);
      if(selected!==revision||auth.currentUser?.uid!==user.uid)return;
      const verified=await s.approval.verify(user);
      if(!verified.allowed||selected!==revision||s.session.company.demo!==true)throw Error('Unauthorized');
      showRuntime(s);
     }catch{if(selected===revision){closeFrame();fail();}}
    };
    $('companies').append(button);
   }
   msg(options.length?'Seleziona un’azienda di staging.':'Nessuna azienda di staging autorizzata.');
  }catch{if(seq===revision)fail();}
 }
 // Federated authentication is a direct browser action, not the native bridge.
 // Firebase validates the provider credentials; the same verified membership gate
 // is mandatory for every sign-in method. No role grants or account linking here.
 async function social(kind){
  if(authBusy||auth.currentUser)return;
  setBusy(true);$('password').value='';msg('Apertura accesso '+(kind==='google'?'Google':'Apple')+'…');
  try{
   if(kind==='google'){
    // Exact browser helper generated from the pinned original auth-login-fix.js.
    await createOriginalWebGoogleLogin(firebase)();
   }else{
    // Original Apple provider identity, adapted to the browser: native plugin
    // credentials cannot be obtained in desktop browsers.
    const provider=new firebase.auth.OAuthProvider('apple.com');
    provider.addScope('email');
    await auth.signInWithPopup(provider);
   }
  }catch(error){fail(error);}finally{setBusy(false);}
 }
 $('google-login').onclick=()=>social('google');
 $('apple-login').onclick=()=>social('apple');
 $('login').addEventListener('submit',async e=>{
  e.preventDefault();if(authBusy||auth.currentUser)return;setBusy(true);
  const password=$('password').value;$('password').value='';msg('Accesso in corso…');
  try{await auth.signInWithEmailAndPassword($('email').value.trim(),password);}catch(error){fail(error);}finally{setBusy(false);}
 });
 $('logout').onclick=async()=>{closeFrame();await auth.signOut();};
 $('company-return').onclick=()=>refresh(auth.currentUser);
 auth.onAuthStateChanged(refresh,fail);
 setBusy(false);
}
start().catch(()=>msg('Configurazione Web staging non disponibile.'));
