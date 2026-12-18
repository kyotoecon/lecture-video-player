import {parseVideo} from './subtitles.mjs?v=0.3';
const $=id=>document.getElementById(id);
function load(){
  try{
    const {id,start}=parseVideo($('video').value);
    const url=new URL('https://www.youtube.com/embed/'+id);
    url.searchParams.set('cc_load_policy','1');
    url.searchParams.set('cc_lang_pref','en');
    url.searchParams.set('playsinline','1');
    if(start)url.searchParams.set('start',String(start));
    const iframe=document.createElement('iframe');
    iframe.title='YouTube 埋め込みプレーヤー';iframe.src=url.href;
    iframe.referrerPolicy='strict-origin-when-cross-origin';
    iframe.allow='accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share; fullscreen';
    iframe.allowFullscreen=true;
    $('watch').href='https://www.youtube.com/watch?v='+id;
    $('frame').replaceChildren(iframe);$('error').textContent='';
  }catch(e){$('error').textContent=e.message;}
}
$('form').addEventListener('submit',event=>{event.preventDefault();load();});
load();
