const target=document.getElementById('target'), count=document.getElementById('count');
let clicks=0;
function send(type){parent.postMessage({source:'lecture-click-test-frame',type,clicks},location.origin);}
target.addEventListener('pointerdown',()=>send('pointerdown'));
target.addEventListener('pointerup',()=>send('pointerup'));
target.addEventListener('click',()=>{count.textContent=String(++clicks);send('click')});
send('ready');
window.addEventListener('load',()=>send('ready'));

window.addEventListener('message',e=>{if(e.source===parent&&e.origin===location.origin&&e.data?.source==='lecture-click-test-parent'&&e.data?.type==='ping')send('ready')});
