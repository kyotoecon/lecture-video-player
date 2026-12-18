const ID=/^[A-Za-z0-9_-]{11}$/;
const MAX_CUES=12000;
const MAX_TEXT=1200;
const MAX_BYTES=850000;
export function parseStart(value,optional=false){
  const s=String(value??'').trim().toLowerCase();
  if(!s)return optional?null:0;
  let n;
  if(/^\d+(?:\.\d+)?$/.test(s))n=Number(s);
  else if(/^\d+:\d{2}(?::\d{2})?(?:\.\d+)?$/.test(s)){
    const a=s.split(':').map(Number);if(a.slice(1).some(x=>x>=60))throw Error('時刻は分・秒を00〜59で指定してください。');
    n=a.reduce((x,y)=>x*60+y,0);
  }else if(/^(?:\d+h)?(?:\d+m)?(?:\d+s)?$/.test(s)&&/[hms]/.test(s)){
    n=Number(s.match(/(\d+)h/)?.[1]||0)*3600+Number(s.match(/(\d+)m/)?.[1]||0)*60+Number(s.match(/(\d+)s/)?.[1]||0);
  }else throw Error('時刻は 90、1:30、1m30s のように入力してください。');
  if(!Number.isFinite(n)||n<0||n>86400)throw Error('時刻は24時間以内にしてください。');
  return n;
}
export function parseVideo(input){
  let val=String(input??'').trim();
  if(ID.test(val))return {id:val,start:0};
  if(/^(?:www\.|m\.)?youtube\.com\//i.test(val)||/^youtu\.be\//i.test(val))val='https://'+val;
  let u;try{u=new URL(val)}catch{throw Error('YouTubeの動画URLを入力してください。')}
  if(!['https:','http:'].includes(u.protocol)||u.username||u.password||u.port)throw Error('通常のYouTube URLを指定してください。');
  let id;
  if(u.hostname==='youtu.be')id=u.pathname.split('/')[1];
  else if(['youtube.com','www.youtube.com','m.youtube.com'].includes(u.hostname))id=u.pathname==='/watch'?u.searchParams.get('v'):u.pathname.match(/^\/(?:shorts|embed|live)\/([^/]+)/)?.[1];
  if(!ID.test(id??''))throw Error('有効なYouTube動画IDが見つかりません。');
  let start=0;try{start=parseStart(u.searchParams.get('t')||u.searchParams.get('start')||new URLSearchParams(u.hash.slice(1)).get('t')||'0')}catch{}
  return {id,start};
}
function decodeEntities(s){
  return s.replace(/&(?:amp|lt|gt|quot|apos|nbsp|#\d+|#x[0-9a-f]+);/gi,x=>{
    const val=x.toLowerCase();
    const known={'&amp;':'&','&lt;':'<','&gt;':'>','&quot;':'"','&apos;':"'",'&nbsp;':' '};
    if(val in known)return known[val];
    const n=val.startsWith('&#x')?parseInt(val.slice(3,-1),16):parseInt(val.slice(2,-1),10);
    try{return n>0&&n<=0x10ffff?String.fromCodePoint(n):''}catch{return ''}
  });
}
function cleanText(s){
  // Subtitle markup is interpreted as plain text, never HTML.
  return decodeEntities(String(s).replace(/<br\s*\/?\s*>/gi,'\n').replace(/<[^>]*>/g,'')).replace(/[\u0000-\u0008\u000b-\u001f]/g,'').replace(/[\u200e\u200f]/g,'').trim().slice(0,MAX_TEXT);
}
export function timestamp(s){
  const a=String(s).trim().replace(',','.').split(':');
  if(a.length!==2&&a.length!==3)return NaN;
  if(!a.every((x,i)=>i===a.length-1?/^\d{1,2}(?:\.\d{1,3})?$/.test(x):/^\d{1,4}$/.test(x)))return NaN;
  const n=a.map(Number);if(n.slice(1).some(x=>x>=60)||n[n.length-1]>=60)return NaN;
  return n.reduce((x,y)=>x*60+y,0);
}
function validCue(start,end,text){
  return Number.isFinite(start)&&Number.isFinite(end)&&start>=0&&end>start&&end<=86400&&!!text;
}
function parseASS(raw){
  let inEvents=false,format=[];
  const out=[];
  for(const line of raw.split('\n')){
    if(/^\s*\[/.test(line)){inEvents=/^\s*\[Events\]\s*$/i.test(line);continue}
    if(!inEvents)continue;
    if(/^\s*Format:/i.test(line)){format=line.split(':').slice(1).join(':').split(',').map(x=>x.trim().toLowerCase());continue}
    if(!/^\s*Dialogue:/i.test(line)||!format.length)continue;
    const body=line.slice(line.indexOf(':')+1).trimStart(), parts=body.split(',');
    if(parts.length<format.length||format.at(-1)!=='text')continue;
    const values=[...parts.slice(0,format.length-1),parts.slice(format.length-1).join(',')];
    const start=timestamp(values[format.indexOf('start')]),end=timestamp(values[format.indexOf('end')]);
    const text=cleanText((values[format.indexOf('text')]||'').replace(/\{[^}]*\}/g,'').replace(/\\[Nn]/g,'\n').replace(/\\h/g,' '));
    if(validCue(start,end,text))out.push({start,end,text});
  }
  return out;
}
export function parseSubtitles(raw){
  const input=String(raw??'').replace(/^\uFEFF/,'').replace(/\r\n?/g,'\n');
  if(new TextEncoder().encode(input).length>MAX_BYTES)throw Error('字幕ファイルが大きすぎます（850KBまで）。');
  let cues=[];
  if(/^\s*\[Script Info\]/im.test(input)||/^\s*\[Events\]/im.test(input))cues=parseASS(input);
  else{
    const line=input.split('\n');let i=0;
    while(i<line.length){
      if(/^\s*(NOTE(?:\s|$)|STYLE\s*$|REGION\s*$|WEBVTT(?:\s|$))/.test(line[i])){
        i++;while(i<line.length&&line[i].trim())i++;continue;
      }
      const m=line[i].match(/^\s*(\S+)\s*-->\s*(\S+)(?:\s.*)?$/);
      if(!m){i++;continue}
      const start=timestamp(m[1]),end=timestamp(m[2]);i++;
      const parts=[];
      while(i<line.length&&line[i].trim()&&!/-->/.test(line[i])){
        // A few SRT exports omit blank separators; don't show the following cue number.
        if(/^\s*\d+\s*$/.test(line[i])&&i+1<line.length&&/-->/.test(line[i+1]))break;
        parts.push(line[i++]);
      }
      const text=cleanText(parts.join('\n'));
      if(validCue(start,end,text))cues.push({start,end,text});
    }
  }
  cues.sort((a,b)=>a.start-b.start||a.end-b.end);
  if(!cues.length)throw Error('読み取れる字幕がありません。SRT、WebVTT、またはASS形式を確認してください。');
  if(cues.length>MAX_CUES)throw Error('字幕が多すぎます。12,000件以下にしてください。');
  return cues;
}
export function makeIndex(cues=[]){
  const sorted=[...cues].sort((a,b)=>a.start-b.start||a.end-b.end);
  let max=0;
  const maxEnds=sorted.map(c=>max=Math.max(max,c.end));
  return {cues:sorted,maxEnds};
}
export function cueTextAt(index,time){
  if(!Number.isFinite(time)||time<0||!index.cues.length)return '';
  let lo=0,hi=index.cues.length;
  while(lo<hi){let mid=(lo+hi)>>1;if(index.cues[mid].start<=time)lo=mid+1;else hi=mid}
  const texts=[];
  for(let i=lo-1;i>=0&&index.maxEnds[i]>time;i--){
    const c=index.cues[i];if(c.start<=time&&time<c.end)texts.unshift(c.text);
  }
  return [...new Set(texts)].join('\n');
}
function normalizeTrack(track){
  if(!track)return {name:'',cues:[]};
  if(!Array.isArray(track.cues)||track.cues.length>MAX_CUES)throw Error('字幕データが不正です。');
  const cues=track.cues.map(c=>({start:Number(c.start),end:Number(c.end),text:String(c.text??'').slice(0,MAX_TEXT)}));
  if(cues.some(c=>!validCue(c.start,c.end,c.text)))throw Error('字幕データに無効な時刻が含まれます。');
  return {name:String(track.name??'').slice(0,200),cues:cues.sort((a,b)=>a.start-b.start||a.end-b.end)};
}
export function validateConfig(c){
  if(!c||!ID.test(c.videoId??''))throw Error('動画が設定されていません。');
  const start=parseStart(c.start),end=parseStart(c.end,true);
  if(end!==null&&end<=start)throw Error('終了時刻は開始時刻より後にしてください。');
  const offset=Number(c.offset??0);
  if(!Number.isFinite(offset)||Math.abs(offset)>60)throw Error('字幕補正は-60〜60秒で指定してください。');
  const config={version:3,videoId:c.videoId,start:Math.floor(start),end:end===null?null:Math.ceil(end),
    offset,primary:normalizeTrack(c.primary),secondary:normalizeTrack(c.secondary),font:['small','normal','large'].includes(c.font)?c.font:'normal',
    nativeCC:!!c.nativeCC,captionLanguage:['en','ja','default'].includes(c.captionLanguage)?c.captionLanguage:'default',
    layout:['thin','normal','roomy'].includes(c.layout)?c.layout:'normal',
    showSecondary:c.showSecondary!==false,
    secondaryScale:c.version===3&&['small','medium','large'].includes(c.secondaryScale)?c.secondaryScale:'medium',
    splitBilingual:c.version===3?c.splitBilingual!==false:true,
    captionColor:['white','warm','yellow'].includes(c.captionColor)?c.captionColor:'white',
    captionOpacity:['light','medium','dark'].includes(c.captionOpacity)?c.captionOpacity:'medium',
    autoplay:c.autoplay===true};
  if(new TextEncoder().encode(JSON.stringify(config)).length>MAX_BYTES)throw Error('字幕の合計が大きすぎます（850KBまで）。短い範囲に分けてください。');
  return config;
}
export function buildEmbedURL(config,origin){
  const u=new URL('https://www.youtube.com/embed/'+config.videoId);
  u.searchParams.set('enablejsapi','1');
  u.searchParams.set('origin',origin);
  u.searchParams.set('playsinline','1');
  if(config.start)u.searchParams.set('start',String(config.start));
  if(config.end!==null)u.searchParams.set('end',String(config.end));
  if(config.nativeCC){
    u.searchParams.set('cc_load_policy','1');
    if(config.captionLanguage!=='default')u.searchParams.set('cc_lang_pref',config.captionLanguage);
  }
  return u.toString();
}

// Detect clearly separated Japanese and English lines. Do not treat a
// single-language English file as a secondary track; preserve mixed lines.
const japanese=/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
const englishLine=line=>!japanese.test(line)&&/[A-Za-z]/.test(line);
export function resolveTracks(config){
  if(!config.splitBilingual) return {primary:config.primary,secondary:config.secondary};
  const groups=new Map();
  for(const cue of config.primary.cues){
    const key=cue.start+':'+cue.end;
    const lines=groups.get(key)||[];
    lines.push(...cue.text.split('\n').filter(line=>line.trim()));
    groups.set(key,lines);
  }
  const bilingual=[...groups.values()].some(lines=>lines.some(line=>japanese.test(line))&&lines.some(englishLine));
  if(!bilingual) return {primary:config.primary,secondary:config.secondary};
  const primary=[],secondary=[];
  for(const cue of config.primary.cues){
    const ja=[],en=[];
    for(const line of cue.text.split('\n')){
      if(!line.trim())continue;
      if(englishLine(line))en.push(line);
      else ja.push(line);
    }
    if(ja.length)primary.push({...cue,text:ja.join('\n')});
    if(en.length)secondary.push({...cue,text:en.join('\n')});
  }
  return {primary:{name:config.primary.name,cues:primary},
    secondary:config.secondary.cues.length?config.secondary:{name:config.primary.name,cues:secondary}};
}
