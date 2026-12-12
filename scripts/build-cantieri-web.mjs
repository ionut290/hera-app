// Run node scripts/build-cantieri-web.mjs in the repository root.
// Serve web.html alongside the original public assets on a dedicated preview origin.
import {readFileSync,writeFileSync} from 'node:fs';
const source=readFileSync('index.html','utf8');
for(const marker of ['</head>','</body>','id="side-menu"','id="home-page"','class="side-menu-body"']){
  if(source.split(marker).length!==2) throw Error('Check template: '+marker);
}
const styles=`<style id="vc-web">
main.container {width:100%;max-width:1480px!important;box-sizing:border-box}
#side-menu .vc-search {display:block;width:100%;box-sizing:border-box;padding:12px 14px;
border:1px solid #9ab6cd;border-radius:10px;background:white;color:#142d44;margin-bottom:18px}
#side-menu [data-vc-filtered] {display:none!important}
@media(min-width:900px){
 main.container {padding-inline:clamp(20px,3vw,54px)!important}
 #home-page .home-top-grid {display:grid!important;grid-template-columns:repeat(2,minmax(0,1fr))!important;gap:18px}
 body #side-menu.side-menu, body.menu-fullscreen-open #side-menu.side-menu {width:360px!important;min-width:0!important;max-width:360px!important;right:auto!important;box-sizing:border-box!important;box-shadow:0 0 0 100vmax #10253b55}
 #side-menu .menu-section {grid-template-columns:minmax(0,1fr);gap:7px}
 #side-menu .menu-title-btn {flex-direction:row;justify-content:flex-start;text-align:left;min-height:48px;height:auto;white-space:normal;overflow-wrap:anywhere}
 #side-menu .menu-title-btn:hover {outline:2px solid #168778}
}
</style>`;
const search=`<script id="vc-navigation">
(()=>{
 const body=document.querySelector('#side-menu .side-menu-body');
 const field=document.createElement('input');
 field.type='search';
 field.className='vc-search';
 field.placeholder='Cerca nel menu';
 field.setAttribute('aria-label',field.placeholder);
 body.prepend(field);
 const normalize=s=>s.normalize('NFD').replace(/[\\u0300-\\u036f]/g,'').toLowerCase().trim();
 function filter(){
   const term=normalize(field.value);
   body.querySelectorAll('.menu-section').forEach(section=>{
     const title=normalize(section.querySelector('h3')?.textContent||'');
     const buttons=[...section.querySelectorAll('.menu-title-btn')];
     buttons.forEach(btn=>btn.toggleAttribute('data-vc-filtered',!normalize(title+' '+btn.textContent).includes(term)));
     section.toggleAttribute('data-vc-filtered',buttons.length>0 && buttons.every(btn=>btn.hasAttribute('data-vc-filtered')));
   });
   body.scrollTop=0;
 }
 field.addEventListener('input',filter);
 body.addEventListener('click',event=>{
   if(event.target.closest('button') && field.value){field.value='';filter()}
 });
})();
</script>`;
writeFileSync('web.html',source.replace(/<title>.*?<\/title>/,'<title>VARGA CANTIERI · Web 0.01</title>')
 .replace('</head>',styles+'</head>').replace('</body>',search+'</body>'));
