const $=id=>document.getElementById(id);
const instance=Math.random().toString(36).slice(2,7);
const ids=['left','right','high'];
const totals={pointerdown:0,pointerup:0,click:0};
let activeView='不明',frameStatus='接続待ち';
const refreshMode=()=>{$('mode').textContent='表示インスタンス '+instance+' / '+activeView+' / '+(document.hidden?'非表示':'表示中')+' / '+innerWidth+'×'+innerHeight;};
refreshMode();
document.addEventListener('visibilitychange',refreshMode);
window.addEventListener('resize',refreshMode);
const updateLog=(type,target,x,y)=>{
  $('log').textContent='最後の入力：'+type+' → '+target+(Number.isFinite(x)?' ('+Math.round(x)+', '+Math.round(y)+')':'');
};
for(const type of Object.keys(totals)){
  document.addEventListener(type,e=>{
    totals[type]++;
    $('totals').textContent='親：down '+totals.pointerdown+' / up '+totals.pointerup+' / click '+totals.click;
    updateLog(type,e.target.closest?.('button')?.id||e.target.tagName,e.clientX,e.clientY);
  },true);
}
for(const id of ids){
  let count=0;
  $(id).addEventListener('click',()=>{$('count-'+id).textContent=String(++count)});
}
for(const type of Object.keys(totals))$('high').addEventListener(type,e=>e.stopPropagation());
window.addEventListener('message',event=>{
  if(event.source!==$('frame').contentWindow||event.origin!==location.origin)return;
  const d=event.data;
  if(d?.source!=='lecture-click-test-frame'||!['ready','pointerdown','pointerup','click'].includes(d.type)||!Number.isInteger(d.clicks)||d.clicks<0)return;
  frameStatus='接続あり / click '+d.clicks;
  $('frame-state').textContent='フレーム：'+frameStatus;
  if(d.type!=='ready')updateLog(d.type,'iframe',NaN,NaN);
});
function pingFrame(){try{$('frame').contentWindow.postMessage({source:'lecture-click-test-parent',type:'ping'},location.origin)}catch{}}
$('frame').addEventListener('load',pingFrame);
pingFrame();
async function boot(){
  if(!window.Office?.onReady){activeView='ブラウザ単独';refreshMode();return;}
  try{
    const info=await Promise.race([Office.onReady(),new Promise(resolve=>setTimeout(()=>resolve(null),5000))]);
    const doc=Office.context?.document;
    if(!info?.host||!doc?.getActiveViewAsync){activeView='ブラウザ単独 / Office未接続';refreshMode();return;}
    doc.getActiveViewAsync(r=>{activeView=r.status===Office.AsyncResultStatus.Succeeded?String(r.value):'Office view不明';refreshMode()});
    try{doc.addHandlerAsync(Office.EventType.ActiveViewChanged,e=>{activeView=String(e.activeView);refreshMode()},()=>{})}catch{}
  }catch{activeView='Office接続不可';refreshMode()}
}
boot();
