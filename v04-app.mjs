import {parseVideo,parseStart,parseSubtitles,makeIndex,cueTextAt,validateConfig,buildEmbedURL,resolveTracks} from './v04-subtitles.mjs?v=0.4.1';
import {CaptionLayout} from './caption-layout.mjs?v=0.4.1';
import {PresentationPlayback} from './playback.mjs?v=0.4.1';
const $=id=>document.getElementById(id);
const query=new URLSearchParams(location.search);
const standalone=query.get('standalone')==='1';
const nativeExperiment=!standalone&&query.get('native')==='1';
const simulatedRead=standalone&&query.get('presentation')==='1';
const KEY=standalone?'lectureVideoPlayer.v04preview':'lectureVideoPlayer.v1';
const emptyTrack=()=>({name:'',cues:[]});
let mode='edit', config=null, editing=false, fileLoads=0;
let primary=emptyTrack(),secondary=emptyTrack(), trackRequest={primary:0,secondary:0};
let player=null, playerGeneration=0, poll=null, apiPromise=null;
let primaryIndex=makeIndex(),secondaryIndex=makeIndex(),hasStarted=false;
let initialized=false, intersectionVisible=false, secondaryVisible=false, visibilityObserver=null;
let captionLayout=null,nativeBridge=null,nativeReady=false;
function nativeStatus(msg){const el=$('native-status');if(!nativeExperiment||!el)return;el.textContent=msg;el.hidden=!msg;reflow()}
async function configureNativeBridge(){
  if(!nativeExperiment)return;
  nativeStatus('ネイティブ操作実験：再生準備中');
  if(!Office.context.requirements?.isSetSupported('PowerPointApi','1.3')){
    nativeStatus('PowerPointApi 1.3 が利用できません');return;
  }
  const {NativeActionBridge,readNativeAction}=await import('./native-action-bridge.mjs?v=0.4.1');
  nativeBridge=new NativeActionBridge({
    read:readNativeAction,
    canRun:()=>nativeReady&&mode==='read'&&!editing&&!document.hidden&&!$('viewer').hidden,
    onCommand:command=>{if(command==='PLAY')player?.playVideo();else pausePlayer()},
    onStatus:nativeStatus
  });
  nativeBridge.start();
}
function reflow(){captionLayout?.request()}
const gate=new PresentationPlayback({
  play:()=>player?.playVideo(),
  pause:()=>pausePlayer(),
  blocked:()=>playbackNote('自動再生が制限されています。投影側で動画の再生を試してください。')
});
function playbackNote(msg=''){$('playback-note').textContent=msg;$('playback-note').hidden=!msg;reflow()}
function refreshPlayback(){
  gate.update({read:mode==='read'&&!editing,enabled:!!config?.autoplay,visible:intersectionVisible&&!document.hidden&&!$('viewer').hidden});
}
function observeVisibility(){
  // Fail closed if visibility cannot be measured; never autoplay a hidden slide.
  if(typeof window.IntersectionObserver!=='function')return;
  visibilityObserver=new window.IntersectionObserver(entries=>{
    const e=entries.at(-1);
    if(!e)return;
    intersectionVisible=e.isIntersecting&&e.intersectionRatio>.5&&e.boundingClientRect.width>=200&&e.boundingClientRect.height>=200;
    refreshPlayback();
  },{threshold:[0,.5,.51,1]});
  visibilityObserver.observe($('player-area'));
}
function statusText(track){return track.cues.length?track.name+' — '+track.cues.length+'件':'未選択'}
function refreshTracks(){
  $('primary-status').textContent=statusText(primary);$('secondary-status').textContent=statusText(secondary);
  $('clear-primary').disabled=!primary.cues.length;$('clear-secondary').disabled=!secondary.cues.length;
}
function showError(msg=''){$('editor-error').textContent=msg;}
function viewerError(msg=''){$('viewer-error').textContent=msg;$('viewer-error').hidden=!msg;reflow()}
function playerEmpty(msg=''){$('player-empty').textContent=msg;$('player-empty').hidden=!msg;}
function toggleLoadState(isBusy){$('save').disabled=isBusy||fileLoads>0;}
function loadConfig(){
  if(standalone){let raw=localStorage.getItem(KEY);return raw?validateConfig(JSON.parse(raw)):null;}
  const raw=Office.context.document.settings.get(KEY);
  return raw?validateConfig(typeof raw==='string'?JSON.parse(raw):raw):null;
}
function saveConfig(c){
  if(standalone){localStorage.setItem(KEY,JSON.stringify(c));return Promise.resolve();}
  return new Promise((resolve,reject)=>{
    const settings=Office.context.document.settings;
    settings.set(KEY,c);
    let done=false;
    const timeout=setTimeout(()=>{if(!done){done=true;reject(Error('PowerPointへの保存応答がありません。再度お試しください。'))}},10000);
    settings.saveAsync(result=>{
      if(done)return;
      done=true;clearTimeout(timeout);
      if(result.status===Office.AsyncResultStatus.Succeeded)resolve();
      else reject(Error('PowerPointへの保存に失敗しました：'+(result.error?.message||result.status)));
    });
  });
}
function syncEditUI(){
  $('edit-bar').hidden=mode!=='edit';
  $('view-info').textContent=standalone?'ブラウザ単独テスト（PowerPoint未接続）':'PowerPoint 編集画面';
  $('cancel').hidden=!config;
  $('context-label').textContent=standalone?'ブラウザ単独テスト・設定はこのブラウザのみに保存':'スライドごとの動画を設定';
}
function pausePlayer(){try{player?.pauseVideo?.()}catch{}}
function destroyPlayer(){
  playerGeneration++;
  nativeReady=false;nativeBridge?.reset();
  gate.reset();
  playbackNote();
  if(poll!==null){clearInterval(poll);poll=null}
  try{player?.destroy?.()}catch{}
  player=null;hasStarted=false;
  $('player-host').replaceChildren();
  updateCaption('');
}
function updateCaption(a='',b=''){
  let changed=false;
  if($('primary-caption').textContent!==a){$('primary-caption').textContent=a;changed=true;}
  if(!secondaryVisible)b='';
  if($('secondary-caption').textContent!==b){$('secondary-caption').textContent=b;changed=true;}
  if(changed)reflow();
}
function applyCaptionLayout(c){
  const tracks=resolveTracks(c);
  const hasPrimary=tracks.primary.cues.length>0;
  const hasSecondary=c.showSecondary&&tracks.secondary.cues.length>0;
  secondaryVisible=hasSecondary;
  $('captions').hidden=!(hasPrimary||hasSecondary);
  $('captions').className=[c.font,c.layout,hasPrimary&&hasSecondary?'dual':'','secondary-'+c.secondaryScale,'color-'+c.captionColor,'opacity-'+c.captionOpacity].filter(Boolean).join(' ');
  $('primary-caption').hidden=!hasPrimary;$('secondary-caption').hidden=!hasSecondary;
  primaryIndex=makeIndex(tracks.primary.cues);secondaryIndex=makeIndex(hasSecondary?tracks.secondary.cues:[]);
  updateCaption();reflow();
}
function tick(){
  if(!player||!config)return;
  try{
    const state=player.getPlayerState();
    if(state===1||state===2||state===3)hasStarted=true;
    if(!hasStarted||state===0||state===-1||state===5){updateCaption();return;}
    const t=Number(player.getCurrentTime())-config.offset;
    updateCaption(cueTextAt(primaryIndex,t),cueTextAt(secondaryIndex,t));
  }catch{}
}
function youtubeAPI(){
  if(window.YT?.Player)return Promise.resolve(window.YT);
  if(apiPromise)return apiPromise;
  apiPromise=new Promise((resolve,reject)=>{
    const script=document.createElement('script');let done=false;
    function finish(err){
      if(done)return;done=true;clearTimeout(timeout);
      if(err){script.remove();apiPromise=null;reject(err)}else resolve(window.YT);
    }
    const timeout=setTimeout(()=>finish(Error('YouTube IFrame APIの読み込みに失敗しました。ネット接続を確認してください。')),18000);
    window.onYouTubeIframeAPIReady=()=>window.YT?.Player?finish():finish(Error('YouTube API初期化エラー'));
    script.src='https://www.youtube.com/iframe_api';
    script.onerror=()=>finish(Error('YouTube IFrame APIへ接続できませんでした。'));
    document.head.append(script);
  });
  return apiPromise;
}
const playerErrors={
  2:'動画IDまたはプレイヤーのパラメーターが無効です。',
  5:'HTML5プレイヤーで再生できません。',
  100:'動画が非公開・削除済み、またはアクセスできません。',
  101:'この動画は外部サイトへの埋め込みを許可していません。',
  150:'この動画は外部サイトへの埋め込みを許可していません。',
  153:'YouTube側が埋め込み元を識別できませんでした（Referer / エラー153）。同じURLをブラウザ単独テストで確認してください。'
};
async function mountPlayer(){
  const generation=playerGeneration;
  playerEmpty('YouTubeプレイヤーを読み込み中…');viewerError();
  try{
    const YT=await youtubeAPI();
    if(generation!==playerGeneration||!config||editing)return;
    const iframe=document.createElement('iframe');
    iframe.id='youtube-player-'+generation;
    iframe.title='YouTube 埋め込み動画';
    iframe.width='900';iframe.height='506';
    iframe.referrerPolicy='strict-origin-when-cross-origin';
    iframe.allow='accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share; fullscreen';
    iframe.allowFullscreen=true;
    iframe.src=buildEmbedURL(config,location.origin);
    $('player-host').replaceChildren(iframe);
    playerEmpty();
    player=new YT.Player(iframe,{
      events:{
        onReady:()=>{
          if(generation!==playerGeneration)return;
          if(poll!==null)clearInterval(poll);
          poll=setInterval(tick,200);
          tick();
          nativeReady=true;nativeBridge?.reset();nativeBridge?.tick();
          gate.update({ready:true});refreshPlayback();
        },
        onAutoplayBlocked:()=>{
          if(generation===playerGeneration&&nativeExperiment)nativeStatus('再生指示は受け取りましたが、ブラウザが再生を制限しています');
          if(generation===playerGeneration&&mode==='read'&&config?.autoplay)
            playbackNote('自動再生が制限されています。投影側で動画の再生を試してください。');
        },
        onStateChange:e=>{
          if(generation!==playerGeneration)return;
          if(e?.data===1){playbackNote();if(nativeExperiment)nativeStatus('動画再生中');}
          if(e?.data===2&&nativeExperiment)nativeStatus('動画一時停止中');
          tick();
        },
        onError:e=>{
          if(generation!==playerGeneration)return;
          viewerError((playerErrors[e.data]||'YouTubeの再生に失敗しました。')+'（'+e.data+'）');
          updateCaption();
        }
      }
    });
  }catch(e){if(generation===playerGeneration){playerEmpty('動画プレイヤーを表示できません');viewerError(e.message);}}
}
function showViewer(){
  editing=false;
  $('editor').hidden=true;$('loading').hidden=true;$('viewer').hidden=false;
  reflow();syncEditUI();destroyPlayer();viewerError();
  if(!config){$('captions').hidden=true;playerEmpty('動画がまだ設定されていません。編集モードで設定してください。');return;}
  applyCaptionLayout(config);
  refreshPlayback();
  mountPlayer();
}
function showEditor(){
  if(mode!=='edit')return;
  editing=true;pausePlayer();destroyPlayer();
  $('loading').hidden=true;$('viewer').hidden=true;$('editor').hidden=false;
  syncEditUI();showError();
  if(config){
    $('video-url').value='https://www.youtube.com/watch?v='+config.videoId;
    $('start').value=String(config.start);
    $('end').value=config.end??'';
    $('offset').value=String(config.offset);
    $('font').value=config.font;
    $('layout').value=config.layout;
    $('native-cc').checked=config.nativeCC;
    $('show-secondary').checked=config.showSecondary;
    $('split-bilingual').checked=config.splitBilingual;
    $('secondary-scale').value=config.secondaryScale;
    $('caption-color').value=config.captionColor;
    $('caption-opacity').value=config.captionOpacity;
    $('autoplay').checked=config.autoplay;
    $('cc-lang').value=config.captionLanguage;
    primary=JSON.parse(JSON.stringify(config.primary));secondary=JSON.parse(JSON.stringify(config.secondary));
  }else{
    $('config-form').reset();primary=emptyTrack();secondary=emptyTrack();
  }
  $('primary-file').value='';$('secondary-file').value='';
  trackRequest.primary++;trackRequest.secondary++;refreshTracks();refreshPlayback();
}
async function readTrack(kind,file){
  if(!file)return;
  const request=++trackRequest[kind];fileLoads++;toggleLoadState(false);showError();
  try{
    if(file.size>850000)throw Error('字幕ファイルが大きすぎます（850KBまで）。');
    const bytes=new Uint8Array(await file.arrayBuffer());
    let codec='utf-8';if(bytes[0]===0xff&&bytes[1]===0xfe)codec='utf-16le';else if(bytes[0]===0xfe&&bytes[1]===0xff)codec='utf-16be';
    const track={name:file.name,cues:parseSubtitles(new TextDecoder(codec).decode(bytes))};
    if(request!==trackRequest[kind]||!editing)return;
    if(kind==='primary')primary=track;else secondary=track;
    refreshTracks();
  }catch(e){if(request===trackRequest[kind])showError(e.message)}
  finally{fileLoads--;toggleLoadState(false)}
}
for(const kind of ['primary','secondary']){
  $(kind+'-file').addEventListener('change',e=>readTrack(kind,e.target.files[0]));
  $('clear-'+kind).addEventListener('click',()=>{
    trackRequest[kind]++;
    if(kind==='primary')primary=emptyTrack();else secondary=emptyTrack();
    $(kind+'-file').value='';refreshTracks();
  });
}
$('demo').addEventListener('click',()=>{
  trackRequest.primary++;trackRequest.secondary++;
  primary={name:'テスト字幕（動画内容とは無関係）',cues:[
    {start:0,end:3,text:'字幕同期のテスト：0〜3秒'},
    {start:3,end:6,text:'次の字幕：3〜6秒'},
    {start:6,end:10,text:'再生・一時停止・シークを確認：6〜10秒'},
    {start:10,end:15,text:'長い字幕の自動調整テストです。映像の下に、長い日本語の文章が複数行にわたって表示される場合でも、行が欠けないことを確認してください。'}
  ]};
  secondary={name:'Original test captions',cues:[
    {start:0,end:3,text:'Subtitle sync test: 0–3 s'},
    {start:3,end:6,text:'Next cue: 3–6 s'},
    {start:6,end:10,text:'Check pause and seek: 6–10 s'},
    {start:10,end:15,text:'This longer example checks the bilingual caption layout, including wrapping and automatic sizing, without obscuring the video or its controls.'}
  ]};
  $('start').value='0';$('end').value='';$('offset').value='0';refreshTracks();showError('テスト字幕は動画の実際の翻訳ではありません。時刻同期を確認するための字幕です。');
});
$('config-form').addEventListener('submit',async(e)=>{
  e.preventDefault();if(fileLoads)return;
  toggleLoadState(true);showError();
  try{
    const parsed=parseVideo($('video-url').value);
    const val=$('start').value.trim()?parseStart($('start').value):parsed.start;
    const candidate=validateConfig({version:3,videoId:parsed.id,start:val,end:parseStart($('end').value,true),offset:Number($('offset').value||0),primary,secondary,
      font:$('font').value,layout:$('layout').value,nativeCC:$('native-cc').checked,captionLanguage:$('cc-lang').value,
      showSecondary:$('show-secondary').checked,splitBilingual:$('split-bilingual').checked,
      secondaryScale:$('secondary-scale').value,captionColor:$('caption-color').value,captionOpacity:$('caption-opacity').value,autoplay:$('autoplay').checked});
    await saveConfig(candidate);
    config=candidate;
    showViewer();
  }catch(e){showError(e.message)}
  finally{toggleLoadState(false)}
});
$('edit').addEventListener('click',showEditor);$('cancel').addEventListener('click',showViewer);
function activateView(value){
  const next=String(value).toLowerCase()==='read'?'read':'edit';
  if(next===mode)return;
  mode=next;
  nativeBridge?.reset();
  pausePlayer();syncEditUI();
  if(mode==='read'&&editing)showViewer();
  else if(mode==='edit'&&!config)showEditor();
  refreshPlayback();
}
function getOfficeView(){
  return new Promise(resolve=>{
    let settled=false;
    const finish=v=>{if(!settled){settled=true;clearTimeout(timeout);resolve(v)}};
    const timeout=setTimeout(()=>finish('edit'),3000);
    try{Office.context.document.getActiveViewAsync(r=>finish(r.status===Office.AsyncResultStatus.Succeeded?r.value:'edit'))}catch{finish('edit')}
  });
}
async function boot(){
  if(initialized)return;initialized=true;
  if(!standalone){
    if(!window.Office?.onReady){$('loading').textContent='Office.jsを読み込めません。ネット接続とPowerPointを確認してください。';return;}
    let timeout;
    const info=await Promise.race([Office.onReady(),new Promise((_,reject)=>{timeout=setTimeout(()=>reject(Error('PowerPointとの接続がタイムアウトしました。')),12000)})]).finally(()=>clearTimeout(timeout));
    if(!info?.host||!Office.context?.document?.settings)throw Error('PowerPointに接続できません。通常のブラウザでは ?standalone=1 を付けてテストしてください。');
    mode=String(await getOfficeView()).toLowerCase()==='read'?'read':'edit';
    try{Office.context.document.addHandlerAsync(Office.EventType.ActiveViewChanged,args=>activateView(args.activeView),r=>{
      if(r.status!==Office.AsyncResultStatus.Succeeded)console.warn('ActiveViewChanged event unavailable:',r.error?.message)
    })}catch(e){console.warn('ActiveViewChanged unavailable',e)}
  }
  if(simulatedRead)mode='read';
  observeVisibility();
  captionLayout=new CaptionLayout({stage:$('stage'),band:$('captions'),host:$('player-host'),primary:$('primary-caption'),secondary:$('secondary-caption'),status:[$('playback-note'),$('viewer-error'),...(nativeExperiment?[$('native-status')]:[])],getConfig:()=>config});
  let readError='';
  try{config=loadConfig()}catch(e){readError='保存済み設定を読み込めません：'+e.message}
  $('app').setAttribute('aria-busy','false');
  if(mode==='edit'&&!config){showEditor();if(readError)showError(readError)}else{showViewer();if(readError)viewerError(readError)}
  configureNativeBridge().catch(e=>nativeStatus('接続エラー：'+e.message));
}
document.addEventListener('visibilitychange',()=>{if(document.hidden){pausePlayer();nativeBridge?.reset()}refreshPlayback()});
window.addEventListener('pagehide',()=>{pausePlayer();nativeBridge?.stop();gate.update({visible:false})});
boot().catch(e=>{$('loading').textContent=e.message;$('app').setAttribute('aria-busy','false')});
