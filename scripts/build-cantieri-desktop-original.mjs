import fs from 'node:fs';
import path from 'node:path';
import assert from 'node:assert/strict';
const root=process.cwd();
const file=path.join(root,'www','index.html');
const original=fs.readFileSync(file,'utf8');
for(const marker of ['</head>','id="home-page"','id="side-menu"','id="auth-gate"','id="today-summary-card"']){
 assert.equal(original.split(marker).length,2,'Unexpected original shell: '+marker);
}
const css=`<style id="varga-desktop-original">
/* Desktop presentation only. No scripts, new controls, auth or data access. */
@media (min-width:1024px) and (hover:hover) and (pointer:fine) {
 main.container {width:100%;max-width:1600px!important;margin-inline:auto;box-sizing:border-box;padding-inline:clamp(24px,3vw,56px)!important}
 #home-page .home-top-grid {grid-template-columns:minmax(0,1.6fr) minmax(0,1fr)!important;gap:18px}
 #home-page .home-top-grid > * {min-width:0}
 #home-page .home-quick-access {display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}
 #home-page .home-quick-access-btn {min-width:0;min-height:44px}
 #home-page .today-summary-grid {display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px}
 #home-page .today-summary-item {min-width:0;min-height:72px}
 body #side-menu.side-menu, body.menu-fullscreen-open #side-menu.side-menu {width:360px!important;min-width:0!important;max-width:360px!important;right:auto!important;box-sizing:border-box!important;box-shadow:0 0 0 100vmax #10253b55}
 #side-menu .side-menu-body {padding:16px!important}
 #side-menu .menu-section {grid-template-columns:minmax(0,1fr)!important;gap:7px!important}
 #side-menu .menu-section .menu-title-btn {flex-direction:row!important;justify-content:flex-start!important;text-align:left!important;min-height:48px!important;height:auto!important;white-space:normal;overflow-wrap:anywhere;padding:8px 12px!important}
 #side-menu .menu-item-icon {width:34px!important;height:34px!important;flex:0 0 34px}
 #side-menu .menu-title-btn:focus-visible {outline:3px solid #168778;outline-offset:2px}
}
</style>`;
const patched=original.replace('</head>',css+'\n</head>');
assert.equal(patched.replace(css+'\n',''),original);
assert.equal((patched.match(/<script\b/g)||[]).length,(original.match(/<script\b/g)||[]).length);
fs.writeFileSync(file,patched);
for(const rel of ['app.js','firebase-config.js','auth-login-fix.js','fatto-button-immediate.js','native-android-runtime.js','approval-access.js']){
 assert.deepEqual(fs.readFileSync(path.join(root,'www',rel)),fs.readFileSync(path.join(root,rel)),'Original runtime differs: '+rel);
}
console.log('CANTIERI_REAL_WEB_ORIGINAL_RUNTIME_UNCHANGED');
