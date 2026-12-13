/* Review-only same-origin integration. Original Gestionale authorization remains authoritative. */
(function(){
'use strict';
const q=window.matchMedia('(min-width: 900px) and (pointer: fine)');
function init(){
  const b=document.getElementById('openVargaCantieriDesktop');
  if(!b)return;
  const visibility=()=>{b.hidden=!q.matches||Boolean(window.Capacitor?.isNativePlatform?.())};
  b.textContent='Gestione operativa · Cantieri';
  b.onclick=()=>{
    if(!q.matches||window.Capacitor?.isNativePlatform?.())return;
    if(!document.body.classList.contains('auth-ready')||typeof cloudAuth==='undefined'||!cloudAuth?.currentUser)return;
    if(b.disabled)return;
    // Do not cancel a pending write or perform a new write. The original sync continues until navigation.
    if(!window.confirm('Passare alla gestione operativa? Verifica di aver salvato e sincronizzato le modifiche in corso.'))return;
    window.location.assign('/');
  };
  visibility();q.addEventListener?.('change',visibility);
}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init,{once:true});else init();
})();
