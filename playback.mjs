// Autoplay is opt-in; act once per visible read-mode activation.
// No muted fallback: audio is essential in a lecture.
export class PresentationPlayback {
  constructor({play,pause,blocked}) {
    this.play=play; this.pause=pause; this.blocked=blocked;
    this.state={read:false,enabled:false,ready:false,visible:false};
    this.attempted=false;
  }
  update(patch) {
    const old=this.state;
    const active=old.read&&old.visible;
    this.state={...old,...patch};
    const s=this.state;
    const now=s.read&&s.visible;
    if((active&&!now)||(old.visible&&!s.visible)||(old.read&&!s.read)){
      this.pause();
      this.attempted=false;
    }
    if(now&&s.enabled&&s.ready&&!this.attempted){
      this.attempted=true;
      try{this.play()}catch(e){this.blocked(e)}
    }
  }
  reset(){
    this.attempted=false;
    this.state={...this.state,ready:false};
  }
}
