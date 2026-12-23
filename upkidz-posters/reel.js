// Shared helpers and preview player for reel2 and reel3. Each page sets VO, DUR, AUDIO and window.seek(seconds).
const cl=(v,a=0,b=1)=>Math.min(b,Math.max(a,v)),prog=(t,a,d)=>cl((t-a)/d),out=p=>1-(1-p)**3,
  back=p=>p<=0?0:p>=1?1:1+2.7*(p-1)**3+1.7*(p-1)**2,$=q=>document.querySelector(q),$$=q=>[...document.querySelectorAll(q)];
// pop in at a, and out again at z when given
const pop=(e,t,a,z,rot=0)=>{const s=back(prog(t,a,.36))*(z?1-out(prog(t,z,.2)):1);e.style.opacity=s>0?1:0;e.style.transform=`rotate(${rot}deg) scale(${s})`};
const beat=(t,a,k=.05)=>t>a?1+k*Math.max(0,Math.sin((t-a)*5)):1;
$$('.w').forEach(w=>{const r=+w.dataset.r,x=+w.dataset.x;w.innerHTML+=`<path d="M${x-r*.5} ${-r}H${x+r*.5}M${x} ${-r*1.5}V${-r*.5}" stroke="#14213d" stroke-width="5"/>`});
const spin=d=>$$('.w').forEach(w=>w.setAttribute('transform',`rotate(${d/w.dataset.r*57.3} ${w.dataset.x} ${-w.dataset.r})`));
// smoke rises from the chimney at (cx,cy); trainX(t) is the train's offset
const smoke=(t,cx,cy,trainX,k=1,from=-.4,every=.5)=>{let s='';for(let b=from;b<t;b+=every){const a=t-b;if(a<1.5)s+=`<circle cx="${cx+trainX(b)-a*34}" cy="${cy-a*62*k}" r="${(10+a*20)*k}" opacity="${.95*(1-a/1.5)}"/>`}$('#smoke').innerHTML=s};
const swing=t=>$('#bunt').setAttribute('transform',`rotate(${Math.sin(t*2)*.5} 540 0)`);
window.start=()=>{const q=new URLSearchParams(location.search);if(q.has('t'))return seek(+q.get('t'));
  document.documentElement.style.background='#0e1628';document.body.style.cssText='width:auto;height:100vh';
  const fit=()=>{const k=Math.min(innerWidth/1080,innerHeight/(window.H||1080));$('#poster').style.cssText=`transform-origin:0 0;transform:scale(${k});margin-left:${(innerWidth-1080*k)/2}px`};fit();addEventListener('resize',fit);
  const au=new Audio(AUDIO),h=document.createElement('div');h.textContent='TAP TO PLAY WITH SOUND';h.style.cssText='position:fixed;left:50%;top:45%;transform:translateX(-50%);background:#14213d;color:#fff;font:700 16px Pop;padding:14px 22px;border-radius:30px;white-space:nowrap;pointer-events:none';document.body.append(h);
  let s0=null;document.onclick=()=>{h.remove();au.pause();au.currentTime=0;s0=performance.now();setTimeout(()=>au.play(),VO*1000)};
  (function f(n){let t=s0===null?DUR:Math.min((n-s0)/1000,DUR);if(s0!==null&&!au.paused&&au.currentTime>0)t=au.currentTime+VO;seek(t);requestAnimationFrame(f)})(performance.now())};
