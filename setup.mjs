import {generateManifest,normalizeBase} from './manifest.mjs?v=0.3.1';
const $=id=>document.getElementById(id);
if(location.protocol==='https:')$('base').value=new URL('./',location.href).href;
$('setup').addEventListener('submit',e=>{
  e.preventDefault();
  try{
    const kind=e.submitter?.value==='click-test'?'click-test':'player';
    const base=normalizeBase($('base').value),xml=generateManifest(base,kind);
    $('xml').value=xml;$('xml').hidden=false;
    const url=URL.createObjectURL(new Blob([xml],{type:'application/xml;charset=utf-8'}));
    const a=document.createElement('a');a.href=url;a.download=kind==='click-test'?'LectureVideoClickTest.xml':'LectureVideoPlayer.xml';document.body.append(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(url),1000);
    $('status').textContent='登録ファイルを生成しました。ダウンロードを確認してください。';
  }catch(err){$('status').textContent=err.message}
});
