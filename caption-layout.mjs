/** Pure layout helpers. All dimensions are CSS pixels. */
export function preferredCaptionSize(width,height,setting='normal'){
  const scale={small:.82,normal:1,large:1.22}[setting]??1;
  return Math.max(9,Math.min(30,Math.min(width*.019,height*.036)*scale));
}
export function playerFit(width,height){
  if(width<=0||height<=0)return {width:0,height:0};
  const w=Math.min(width,height*16/9);
  return {width:Math.floor(w),height:Math.floor(w*9/16)};
}
export function captionBand(width,height,layout,dual){
  const ratio={thin:.115,normal:.16,roomy:.23}[layout]??.16;
  const room=Math.max(0,height-200);
  // Preserve a usable 200px-tall player when space allows.
  const max=Math.min(height*.4,room>=24?room:height*.3);
  const spare=Math.max(0,height-width*9/16);
  const nominal=Math.max(dual?34:25,height*(dual?ratio:ratio*.77),Math.min(spare,height*.24));
  return {base:Math.max(0,Math.min(max,nominal)),max:Math.max(0,max)};
}
function visible(el){return !el.hidden&&!!el.textContent.trim()}
/** Fit whole text, measuring actual wrapping rather than estimating character count.
 *  Exceptional oversized cues expand the band; if even that is insufficient,
 *  preserve scroll access rather than silently clipping any text. */
export class CaptionLayout {
  constructor({stage,band,host,primary,secondary,status,getConfig}){
    Object.assign(this,{stage,band,host,primary,secondary,status,getConfig});
    this.pending=false;
    if(typeof window.ResizeObserver==='function'){
      this.observer=new window.ResizeObserver(()=>this.request());
      this.observer.observe(stage);
    }
    window.addEventListener('resize',()=>this.request());
  }
  request(){
    if(this.pending)return;
    this.pending=true;
    if(typeof window.requestAnimationFrame!=='function'){this.pending=false;return;}
    window.requestAnimationFrame(()=>{this.pending=false;this.fit()});
  }
  fit(){
    const w=this.stage.clientWidth,h=this.stage.clientHeight;
    if(!w||!h)return;
    const config=this.getConfig();
    const available=Math.max(0,h-this.status.reduce((sum,x)=>sum+(x.hidden?0:x.offsetHeight),0));
    if(!this.band.hidden&&config){
      const dual=!this.primary.hidden&&!this.secondary.hidden;
      const {base,max}=captionBand(w,available,config.layout,dual);
      const preferred=preferredCaptionSize(w,available,config.font);
      this.band.classList.remove('overflowing');
      const size=x=>this.band.style.setProperty('--caption-size',x+'px');
      const height=x=>this.band.style.height=Math.floor(x)+'px';
      // Measure child boxes independently of scroll height; flex centering can
      // otherwise hide overflow above the container.
      const used=()=>{
        const cs=window.getComputedStyle(this.band);
        const rows=[this.primary,this.secondary].filter(visible);
        return rows.reduce((sum,x)=>sum+x.getBoundingClientRect().height,0)
          + parseFloat(cs.paddingTop)+parseFloat(cs.paddingBottom)
          + Math.max(0,rows.length-1)*(parseFloat(cs.rowGap)||0);
      };
      const fits=()=>used()<=this.band.clientHeight+.5;
      function searchSize(min,hi){
        size(min);
        if(!fits())return false;
        for(let i=0;i<8;i++){
          const mid=(min+hi)/2;size(mid);
          if(fits())min=mid;else hi=mid;
        }
        size(Math.floor(min*10)/10);return true;
      }
      height(base);size(preferred);
      if(!fits()&&!searchSize(Math.min(10,preferred),preferred)){
        height(max);size(preferred);
        if(!fits()&&!searchSize(Math.min(8,preferred),preferred)){
          // Huge imported cues are still available, via scrolling if needed.
          this.band.classList.add('overflowing');
        }
      }
      this.band.scrollTop=0;
    }
    // Only size the actual iframe, never cover or internally alter it.
    const fit=playerFit(this.host.clientWidth,this.host.clientHeight);
    this.host.style.setProperty('--player-width',fit.width+'px');
    this.host.style.setProperty('--player-height',fit.height+'px');
  }
}
