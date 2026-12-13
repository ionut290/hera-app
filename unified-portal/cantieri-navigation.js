/* Review-only switch to the existing Gestionale module. No auth or data operations. */
(function(){
'use strict';
if(window.Capacitor?.isNativePlatform?.()||!window.matchMedia)return;
const q=window.matchMedia('(min-width:1024px) and (hover:hover) and (pointer:fine)');
function install(){
  const brand=document.getElementById('vdc-brand');
  if(!brand||!q.matches||!document.documentElement.classList.contains('vdc-on'))return;
  if(document.getElementById('varga-unified-office'))return;
  const a=document.createElement('a');
  a.id='varga-unified-office';a.href='/gestionale/';a.textContent='Amministrazione · Gestionale';
  a.style.cssText='display:block;margin:8px 0;padding:10px 12px;border:1px solid currentColor;border-radius:6px;color:inherit;text-decoration:none;font:inherit';
  a.addEventListener('click',e=>{
    if(!document.documentElement.classList.contains('vdc-on')){e.preventDefault();return;}
    if(!window.confirm('Passare all’amministrazione? Verifica di aver salvato le modifiche in corso.'))e.preventDefault();
  });
  brand.appendChild(a);
}
const observer=new MutationObserver(install);
observer.observe(document.documentElement,{subtree:true,childList:true,attributes:true,attributeFilter:['class']});
install();
})();
