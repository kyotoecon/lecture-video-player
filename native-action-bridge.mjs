// Experimental single-slide native action bridge. Opt-in only; reads one tag.
// No network access, document writes, automatic playback, or external windows.
export class NativeActionBridge {
  constructor({read,canRun,onCommand,onStatus,interval=700}){
    Object.assign(this,{read,canRun,onCommand,onStatus,interval});
    this.timer=null;this.busy=false;this.baseline=null;this.epoch=0;
  }
  start(){
    if(this.timer!==null)return;
    this.timer=setInterval(()=>this.tick(),this.interval);
    this.tick();
  }
  reset(){
    this.epoch++;this.baseline=null;
  }
  stop(){
    if(this.timer!==null)clearInterval(this.timer);
    this.timer=null;this.reset();
  }
  async tick(){
    if(this.busy||!this.canRun())return;
    this.busy=true;const epoch=this.epoch;
    try{
      const value=String(await this.read()??'');
      if(epoch!==this.epoch||!this.canRun())return;
      if(this.baseline===null){
        this.baseline=value;
        this.onStatus('接続済み：PowerPoint標準ボタンをクリックしてください');
      }else if(value!==this.baseline){
        this.baseline=value;
        const command=value.split('|')[0];
        if(command==='PLAY'||command==='PAUSE'){
          this.onCommand(command);
          this.onStatus('クリック受信：'+(command==='PLAY'?'再生':'停止')+' 指示を送信しました');
        }else this.onStatus('接続済み：ボタンをクリックしてください');
      }
    }catch(e){
      if(epoch===this.epoch)this.onStatus('PowerPoint API エラー：'+(e?.code||e?.message||String(e)));
    }finally{this.busy=false;}
  }
}
export async function readNativeAction(){
  if(!globalThis.PowerPoint?.run)throw Error('PowerPoint.run が利用できません');
  return PowerPoint.run(async context=>{
    const tags=context.presentation.tags;
    const tag=tags.getItemOrNullObject('LVP_NATIVE_ACTION');
    tag.load('value');
    await context.sync();
    return tag.isNullObject?'':tag.value;
  });
}
