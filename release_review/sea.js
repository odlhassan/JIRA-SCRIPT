import { WebGLRenderer, Scene, OrthographicCamera, PlaneGeometry, ShaderMaterial, Mesh, DoubleSide, Points, Vector2 } from "three";

const hero = document.querySelector(".hero");
const motion = matchMedia("(prefers-reduced-motion: reduce)");
const canvas = document.createElement("canvas");
canvas.className = "release-sea";
canvas.setAttribute("aria-hidden","true");
canvas.style.pointerEvents = "none";
const context = motion.matches ? null : canvas.getContext("webgl2",{alpha:true, antialias:true});
if (context) start();

function start(){
  const renderer = new WebGLRenderer({canvas,context,alpha:true,antialias:true});
  const scene = new Scene(), camera = new OrthographicCamera(-1,1,1,-1,.1,10);
  camera.position.z = 4;
  const shared = {
    t:{value:0}, age:{value:5}, aspect:{value:1}, pixel:{value:1},
    origin:{value:new Vector2()}, pointer:{value:new Vector2(.8,.4)}, hover:{value:0}
  };
  const target=new Vector2(), particles=[];
  const duration=3.25;
  // Both surfaces and particles use identical moving coordinates, including the hover wake.
  const surface = `
    uniform float t,layer,age,aspect,hover,pixel;
    uniform vec2 pointer,origin;
    vec2 metric(vec2 v){return vec2(v.x*aspect,v.y);}
    float hash(vec2 p){return fract(sin(dot(p,vec2(127.1,311.7)))*43758.5453);}
    vec2 wave(float x,float z){
      float phase=t*.44+layer*1.46;
      float swell=smoothstep(.03,1.05,x+.065*sin(phase+3.*z));
      float y=.04+.78*swell-.106*layer-.84*z;
      y+=.095*sin(6.*x-3.6*z+phase)+.047*sin(9.*x+4.*z-t*.32+layer);
      float r=length(metric(vec2(x,y)-pointer));
      y+=hover*exp(-6.*r*r)*(.034*cos(13.*r-3.*t)+.028);
      return vec2(x,y);
    }
    float elapsed(vec2 p){
      return age-.57*length(metric(p-origin))/length(vec2(aspect,1.));
    }
    float breakup(float a){
      return smoothstep(0.,.19,a)*(1.-smoothstep(2.18,2.62,a));
    }
  `;
  const fog = new PlaneGeometry(1,1,174,76);
  fog.setIndex(null);
  const geometry = new PlaneGeometry(2,2,150,70);
  for (let layer=0;layer<3;layer++){
    const material = new ShaderMaterial({
      transparent:true,depthWrite:false,side:DoubleSide,
      uniforms:{...shared,layer:{value:layer}},
      vertexShader:surface+`
        varying vec2 st;
        varying float light,delay;
        void main(){
          float x=uv.x,z=1.-uv.y;
          vec2 p=wave(x,z);
          delay=elapsed(p);
          light=.5+.5*sin(5.*x-3.*z+t*.44+layer*1.46);
          st=vec2(x,z);
          gl_Position=projectionMatrix*modelViewMatrix*vec4(2.*p-1.,z*.8+layer*.5,1.);
        }`,
      fragmentShader:surface+`
        varying vec2 st;
        varying float light,delay;
        void main(){
          float z=st.y, x=st.x;
          vec3 col=mix(vec3(.41,.77,.97),vec3(.09,.83,.85),layer);
          if(layer>1.5) col=mix(vec3(.013,.145,.265),vec3(.008,.44,.72),clamp(.77-z*.8+light*.33,0.,1.));
          float f=(z+.016*sin(x*9.+t*.38+z*7.))*43.;
          float d=abs(fract(f+.5)-.5);
          float line=1.-smoothstep(.0,max(.045,fwidth(f)*.82),d);
          float gleam=pow(max(0.,cos(x*7.-t*.64+z*3.)),8.);
          col=mix(col,vec3(.65,.99,1.),line*(.19+.35*gleam));
          float opacity=layer>1.5 ? .99 : .18+.12*layer+.43*line;
          float edge=exp(-85.*abs(delay-.035));
          col=mix(col,vec3(.56,1.,1.),edge);
          gl_FragColor=vec4(col,opacity*smoothstep(0.,.37,x)*(1.-breakup(delay)));
        }`
    });
    const band = new Mesh(geometry,material);
    band.renderOrder=layer; scene.add(band);
    const dust=new Points(fog,new ShaderMaterial({
      uniforms:material.uniforms, transparent:true, depthWrite:false,
      vertexShader:surface+`
        varying vec4 tint;
        void main(){
          float seed=hash(uv+layer),speed=hash(uv.yx+layer+.25);
          float z=1.-uv.y+seed*.012;
          vec2 p=wave(uv.x+speed*.005,z);
          float a=elapsed(p)-.09*seed;
          float alpha=breakup(a+.06)*smoothstep(.0,.37,p.x)*smoothstep(-.025,.02,p.y);
          vec2 delta=metric(p-origin);
          float angle=atan(delta.y,delta.x+.00001)+(seed-.5)*1.95;
          float outbound=1.-pow(1.-clamp(a/1.24,0.,1.),3.);
          float away=outbound*(1.-smoothstep(1.15+seed*.3,2.53,a));
          float travel=away*(.32+1.46*speed);
          angle+=away*(.65+seed)*sin(a*1.7+seed*6.28);
          vec2 drift=vec2(cos(angle),sin(angle))*travel;
          drift.y+=away*(.42-.32*speed);
          drift.x-=away*.34;
          p+=drift/vec2(aspect,1.);
          float depth=away*(seed-.5)*2.;
          vec3 color=mix(vec3(.012,.17,.34),vec3(.01,.56,.77),seed);
          if(layer<1.5) color=mix(vec3(.01,.55,.79),vec3(.12,.87,.87),speed);
          tint=vec4(color,alpha*(layer>1.5?.96:.59)*smoothstep(.01,.24,p.x));
          gl_Position=projectionMatrix*modelViewMatrix*vec4(2.*p-1.,depth,1.);
          gl_PointSize=pixel*(1.45+2.35*speed)*(1.+depth*.48);
        }`,
      fragmentShader:`
        varying vec4 tint;
        void main(){
          float r=length(gl_PointCoord-.5);
          gl_FragColor=vec4(tint.rgb,tint.a*(1.-smoothstep(.27,.5,r)));
        }`
    }));
    dust.renderOrder=layer+3; dust.frustumCulled=false; dust.visible=false;
    particles.push(dust);scene.add(dust);
  }
  hero.prepend(canvas);
  let visible=true, frame=0, last=0, lost=false, over=false, burst=-Infinity;
  function paint(now){
    frame=requestAnimationFrame(paint);
    if(now-last<16) return;
    const dt=Math.min(.06,(now-last)/1000);last=now;
    shared.t.value+=dt;
    shared.age.value=Math.min(5,(now-burst)/1000);
    const active=shared.age.value<duration;
    particles.forEach(d=>d.visible=active);
    hero.classList.toggle("sea-burst",active);
    shared.pointer.value.lerp(target,1-Math.exp(-dt*12));
    shared.hover.value+=((over?1:0)-shared.hover.value)*(1-Math.exp(-dt*7));
    renderer.render(scene,camera);
    hero.classList.add("sea-ready");
  }
  function sync(){
    cancelAnimationFrame(frame);
    const w=canvas.clientWidth,h=canvas.clientHeight;
    if (!w||!h||lost||motion.matches||document.hidden||!visible) {
      hero.classList.remove("sea-ready");return;
    }
    renderer.setPixelRatio(Math.min(devicePixelRatio,1.8));
    renderer.setSize(w,h,false);
    shared.aspect.value=w/h;
    shared.pixel.value=renderer.getPixelRatio()*Math.min(1,Math.max(.55,h/210));
    frame=requestAnimationFrame(paint);
  }
  function locate(e){
    const r=canvas.getBoundingClientRect();
    if(!r.width||!r.height||motion.matches||lost||e.target.closest("button,a,input")) return false;
    const x=(e.clientX-r.left)/r.width,y=(r.bottom-e.clientY)/r.height;
    if(x<.04||x>1||y<0||y>1) return false;
    // Match the crests of the three rendered ribbons, with a small touch allowance.
    for(let k=0;k<3;k++){
      const phase=shared.t.value*.44+k*1.46;
      const u=Math.min(1,Math.max(0,(x+.065*Math.sin(phase)-.03)/1.02));
      const crest=.04+.78*u*u*(3-2*u)-.106*k+.095*Math.sin(6*x+phase)+.047*Math.sin(9*x-shared.t.value*.32+k);
      if(y<=crest+.04){target.set(x,y);return true}
    }
    return false;
  }
  function hover(on){
    over=on;
    hero.classList.toggle("sea-hover",on);
  }
  hero.addEventListener("pointermove",e=>hover(e.pointerType!=="touch"&&locate(e)));
  hero.addEventListener("pointerleave",()=>hover(false));
  hero.addEventListener("click",e=>{
    if(!locate(e)||performance.now()-burst<duration*1000) return;
    shared.origin.value.copy(target);
    burst=performance.now();
  });
  canvas.addEventListener("webglcontextlost",()=>{lost=true;sync()});
  canvas.addEventListener("webglcontextrestored",()=>{lost=false;sync()});
  new ResizeObserver(sync).observe(canvas);
  new IntersectionObserver(([entry])=>{visible=entry.isIntersecting;sync()}).observe(hero);
  motion.addEventListener("change",sync);
  document.addEventListener("visibilitychange",sync);
  sync();
}
