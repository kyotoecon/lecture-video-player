import {CaptionLayout} from './caption-layout.mjs?v=0.4.1';
const $=id=>document.getElementById(id);
const samples={
 short:['翻訳字幕は映像の内容を理解する助けになります。','Translated captions help viewers understand the video.'],
 long:['映像の中で語られる内容を理解するために、原語と日本語の字幕を同時に表示します。文章が長くなった場合も、文字が途中で欠けないように自動的に大きさを調整します。','The original English and Japanese translation appear together. Longer passages automatically wrap and adjust to fit the available space.'],
 verylong:['これは非常に長い字幕を想定した検証です。'.repeat(8),'This unusually long subtitle simulates a transcript with several overlapping captions. '.repeat(5)]
};
const cfg=()=>({font:$('font').value,layout:$('layout').value});
const layout=new CaptionLayout({stage:$('stage'),band:$('captions'),host:$('player-host'),primary:$('primary-caption'),secondary:$('secondary-caption'),status:[],getConfig:cfg});
function measure(){
  const a=document.querySelector('.sample-frame').getBoundingClientRect();
  const b=$('captions').getBoundingClientRect();
  const overflow=$('captions').scrollHeight>$('captions').clientHeight+1;
  $('measure').textContent='映像 '+Math.round(a.width)+' × '+Math.round(a.height)+' px / 字幕 '+Math.round(b.height)+' px / '+(a.bottom>b.top+1?'領域重複':'領域重複なし')+' / 英語 '+Math.round(100*parseFloat(getComputedStyle($('secondary-caption')).fontSize)/parseFloat(getComputedStyle($('primary-caption')).fontSize))+'% / '+(overflow?'長文スクロールあり':'字幕の欠けなし');
}
function refresh(){
  const [ja,en]=samples[$('cue').value];
  $('primary-caption').textContent=ja;
  $('secondary-caption').textContent=en;
  $('secondary-caption').hidden=!$('english').checked;
  $('captions').className='secondary-'+$('secondary-scale').value+' opacity-'+$('opacity').value;
  layout.request();requestAnimationFrame(()=>requestAnimationFrame(measure));
}
document.querySelectorAll('.controls input,.controls select').forEach(x=>x.addEventListener('change',refresh));
window.addEventListener('resize',()=>requestAnimationFrame(()=>requestAnimationFrame(measure)));
refresh();
