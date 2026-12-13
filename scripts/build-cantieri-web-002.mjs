import fs from 'node:fs';
import path from 'node:path';
import assert from 'node:assert/strict';
import {fileURLToPath} from 'node:url';
import {build} from 'vite';
const here=path.dirname(fileURLToPath(import.meta.url)),root=path.resolve(here,'../..');
const live=process.argv[2]==='live';
if(!live&&process.argv[2]!=='test')throw Error('Explicit Web mode required');
const sourceDir=path.resolve(here,'full-runtime-dist'),out=path.resolve(here,live?'web002-live':'web002-test');
const key=live?process.env.VARGA_STAGING_WEB_API_KEY:'';
if(live)assert.match(key||'',/^AIza[0-9A-Za-z_-]{35}$/);
const host='varga-cantieri-v2-staging--cantieri-web-001-udlq8f99.web.app';
fs.rmSync(out,{recursive:true,force:true});fs.mkdirSync(out,{recursive:true});
const read=f=>fs.readFileSync(path.join(sourceDir,f),'utf8');
let html=read('original.html');
const desktop=fs.readFileSync(process.env.VC_WEB_DESKTOP_SOURCE,'utf8');
const css=desktop.match(/<style id="vc-web">[\s\S]*?<\/style>/)[0];
const search=desktop.match(/<script id="vc-navigation">[\s\S]*?<\/script>/)[0].replace(/\\\\u/g,'\\u');
assert.match(html,/connect-src 'none'/);
const blocked=new Set(['snow-castel-maggiore-catalog.js','snow-castel-maggiore-kml-real.js','salatura-strada-routes.js','fuel-stations-national-cache.js','rdi-player.js','varga-session-transfer.js','registry-google-sheet-sync.js','fatto-button-immediate.js','native-android-runtime.js','android-prelogin-permission-gate.js','timbratura-ios-notifications.js','timbratura-ios-geofence.js','android-play-store-install.js','gestionale-desktop-return.js']);
html=html.replace(/<script\b[^>]*\bsrc=["']([^"']+)["'][^>]*><\/script>/gi,(tag,src)=>blocked.has(src.split(/[?#]/)[0].replace(/^\.\//,''))?'':tag);
html=html.replace(/<link\b[^>]*\brel=["']manifest["'][^>]*>/gi,'');
const title=html.match(/<title>.*?<\/title>/)[0];
html=html.replace(title,'<title>VARGA CANTIERI · Web 0.02</title>');
const restrictedStyle='<style>body #side-menu .menu-title-btn:not(#open-panel-commesse):not(#open-panel-personale):not(#open-panel-mezzi):not(#open-panel-squadre){display:none!important}.navigation-preference-setting{display:none!important}.menu-section:not(:has(.menu-title-btn:is(#open-panel-commesse,#open-panel-personale,#open-panel-mezzi,#open-panel-squadre))){display:none!important}</style>';
html=html.replace('</head>',css+restrictedStyle+'</head>').replace('</body>',search+'</body>');
// Publish only original resources actually referenced by the integrated HTML; no recursive
// data/catalog exports, native packages, manifests, hidden files or independently booting pages.
const assets=new Set(['app.js','runtime-bootstrap.js']);
for(const match of html.matchAll(/<(?:script|link|img)\b[^>]*?\b(?:src|href)=["']([^"']+)["']/gi)){
 const name=match[1].split(/[?#]/)[0].replace(/^\.\//,'');
 if(!name||/^(?:https?:|\/|data:|#)/i.test(name))continue;
 if(!/^(?:[a-zA-Z0-9_-]+\.(?:js|css)|(?:vendor|icons)\/[a-zA-Z0-9_.-]+\.(?:js|css|png|svg|ico|webp))$/.test(name))continue;
 if(!blocked.has(name))assets.add(name);
}
for(const name of assets){
 const from=path.join(sourceDir,name),to=path.join(out,name);
 assert.ok(fs.statSync(from).isFile(),name);fs.mkdirSync(path.dirname(to),{recursive:true});fs.copyFileSync(from,to);
}
let bootstrap=read('runtime-bootstrap.js');
const old="if(window.parent===window||!['localhost','127.0.0.1'].includes(location.hostname))throw Error('Local company launcher required');";
assert.equal(bootstrap.split(old).length,2);
const guard=live?"if(window.parent===window||location.protocol!=='https:'||location.hostname!=="+JSON.stringify(host)+"||location.pathname!=='/web002/original.html'||window.parent.location.pathname!=='/web002/')throw Error('Verified Web launcher required');":old;
bootstrap=bootstrap.replace(old,guard);
bootstrap=bootstrap.replace(" const {session,namespace,apiKey}=window.parent.__vargaLocalRuntime();"," const {session,namespace,apiKey}=window.parent.__vargaLocalRuntime();\n window.open=()=>null;\n document.addEventListener('click',event=>{const a=event.target?.closest?.('a[href]');if(a&&!a.getAttribute('href').startsWith('#')){event.preventDefault();event.stopImmediatePropagation();}},true);");
fs.writeFileSync(path.join(out,'runtime-bootstrap.js'),bootstrap);
fs.writeFileSync(path.join(out,'original.html'),html);
const connect=live?'https://identitytoolkit.googleapis.com https://securetoken.googleapis.com https://firestore.googleapis.com https://varga-cantieri-v2-staging.firebaseapp.com https://apis.google.com':'http://127.0.0.1:9099 http://127.0.0.1:8080';
const authFrame=live?'https://varga-cantieri-v2-staging.firebaseapp.com':'http://127.0.0.1:9099';
const authScript=' https://apis.google.com';
const entry=`<!doctype html><html lang="it"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'self'${authScript}; style-src 'unsafe-inline'; frame-src 'self' ${authFrame}; img-src 'self' data:; connect-src ${connect}; base-uri 'none'; form-action 'none'; worker-src 'none'"><title>VARGA CANTIERI Web 0.02</title><style>
*{box-sizing:border-box}body{margin:0;background:#f0f5f4;color:#16364c;font:16px system-ui,sans-serif}header{background:#16364c;color:white;padding:18px 26px;display:flex;justify-content:space-between;align-items:center}header h1{font-size:20px;margin:0}header small{display:block;color:#bcd8dc;margin-top:3px}main{max-width:580px;margin:50px auto;padding:24px}section{padding:24px;border:1px solid #d5e0df;background:white;border-radius:12px}label{display:block;margin:14px 0 6px}input,button{font:inherit;border:1px solid #b8cbd0;border-radius:8px;padding:12px}input{width:100%}button{background:white;color:#16364c;cursor:pointer}#submit{background:#176d62;color:white;width:100%;margin-top:16px}#companies{display:grid;gap:12px}#companies button{text-align:left}#status{line-height:1.55}#runtime{position:fixed;inset:56px 0 0;width:100%;height:calc(100% - 56px);border:0;background:white}body.in-company main{display:none}body.in-company header{height:56px;padding:8px 18px}[hidden]{display:none!important}.notice{font-size:13px;color:#516b74}#social-login{display:grid;gap:12px;margin:20px 0}#social-login button{display:flex;align-items:center;justify-content:center;gap:10px;font-weight:650;min-height:48px}#apple-login{background:#161616;color:white;border-color:#161616}.provider-mark{font-size:19px;font-weight:800}.separator{display:flex;align-items:center;gap:10px;color:#516b74;font-size:13px}.separator:before,.separator:after{content:'';height:1px;background:#d5e0df;flex:1}button:disabled{opacity:.55;cursor:default}
</style></head><body><header><div><h1>VARGA CANTIERI</h1><small>Web 0.02 · Staging operativo limitato</small></div><div><button id="company-return" hidden>Esci dall’azienda</button> <button id="logout" hidden>Esci</button></div></header><main><section><h2>Accesso aziendale</h2><p class="notice">Solo account e aziende di prova autorizzati. Commesse, personale, mezzi e squadre. Servizi esterni, documenti cloud e funzioni native non disponibili.</p><div id="social-login"><button id="google-login" type="button" disabled><svg aria-hidden="true" width="20" height="20" viewBox="0 0 48 48"><path fill="#4285F4" d="M43.6 24.5c0-1.4-.1-2.7-.4-4H24v7.6h11a9.4 9.4 0 0 1-4.1 6.2v5h6.6c3.9-3.6 6.1-8.8 6.1-14.8Z"/><path fill="#34A853" d="M24 44c5.5 0 10.1-1.8 13.5-4.7l-6.6-5a12.3 12.3 0 0 1-18.3-6.4H5.8V33A20 20 0 0 0 24 44Z"/><path fill="#FBBC05" d="M12.6 27.9a12 12 0 0 1 0-7.8V15H5.8a20 20 0 0 0 0 18l6.8-5.1Z"/><path fill="#EA4335" d="M24 12c3 0 5.7 1 7.8 3.1l5.8-5.8A19.2 19.2 0 0 0 24 4 20 20 0 0 0 5.8 15l6.8 5.1A12 12 0 0 1 24 12Z"/></svg>Continua con Google</button><button id="apple-login" type="button" disabled><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="currentColor"><path d="M17.1 12.2c0-2 1.1-3.2 2.5-4.1-.9-1.4-2.4-2.1-4-2.2-1.6-.2-3.1.9-3.7.9-.7 0-2-.9-3.3-.9C5.8 5.9 3 8.1 3 12.5c0 2.7 1 5.5 2.3 7.3 1 1.3 1.8 2.2 3 2.2 1.3 0 1.8-.8 3.6-.8 1.7 0 2.2.8 3.6.8 1.3 0 2.2-1 3.2-2.4a15 15 0 0 0 1.8-3.6 4.3 4.3 0 0 1-3.4-3.8ZM14.8 4.3A5.2 5.2 0 0 0 16 1a5.1 5.1 0 0 0-3.4 1.8 4.8 4.8 0 0 0-1.2 3.1c1.3.1 2.5-.6 3.4-1.6Z"/></svg>Continua con Apple</button><div class="separator">oppure accedi con email</div></div><form id="login"><label for="email">Email</label><input id="email" type="email" autocomplete="username" required><label for="password">Password</label><input id="password" type="password" autocomplete="current-password" required><button id="submit" disabled>Accedi</button></form><p id="status" role="status">Avvio…</p><div id="companies"></div></section></main><iframe id="runtime" title="Varga Cantieri originale" sandbox="allow-scripts allow-same-origin allow-forms" hidden></iframe><script src="launcher.js"></script></body></html>`;
fs.writeFileSync(path.join(out,'index.html'),entry);
// Reuse the exact original browser login helper instead of maintaining a copy.
const originalAuth=fs.readFileSync(path.join(root,'auth-login-fix.js'),'utf8');
const google=originalAuth.match(/  function signInWithWebGoogle\(\) \{\r?\n[\s\S]*?\r?\n  \}/g);
assert.equal(google?.length,1,'Original Google browser helper changed; review required');
assert.match(google[0],/new firebase\.auth\.GoogleAuthProvider\(\)/);
assert.match(google[0],/firebase\.auth\(\)\.signInWithPopup\(provider\)/);
assert.match(google[0],/userinfo\.email/);
fs.writeFileSync(path.join(here,'web-002-original-google.mjs'),'export function createOriginalWebGoogleLogin(firebase){\n'+google[0]+'\nreturn signInWithWebGoogle;\n}\n');
console.log('WEB_002_REUSED_ORIGINAL_GOOGLE_HELPER');
await build({root:here,configFile:false,define:{__VC_WEB_ONLINE__:JSON.stringify(live),__VC_WEB_API_KEY__:JSON.stringify(key)},build:{outDir:out,emptyOutDir:false,lib:{entry:path.join(here,'web-002-launcher.js'),name:'CantieriWeb002',formats:['iife'],fileName:()=> 'launcher.js'},minify:true}});
assert.ok(fs.existsSync(path.join(out,'launcher.js')));
assert.ok(!fs.existsSync(path.join(out,'sw.js')));
console.log('WEB_002_RESTRICTED_PACKAGE_READY '+(live?'live':'test')+' '+assets.size+' original assets');
