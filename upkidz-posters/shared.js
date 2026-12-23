// Draws the parts every square poster shares: bunting, rails, torn footer, and the train pieces.
const C=['#FF6410','#ffc926','#139fd4','#14213d'];
const by=x=>6+46*(1-((x-540)/540)**2);
function bunting(){let b='',p='M-20 '+by(-20);
  for(let i=0;i<14;i++){const x=i*80-14,m=x+34;b+=`<path d="M${x} ${by(x)}L${x+68} ${by(x+68)}L${m} ${by(m)+52}Z" fill="${C[i%4]}" stroke="#fff" stroke-width="5" stroke-linejoin="round"/>`}
  for(let x=0;x<=1100;x+=20)p+=`L${x} ${by(x)}`;return b+`<path d="${p}" fill="none" stroke="#14213d" stroke-width="5"/>`}
function rails(){let t='';for(let x=-10;x<1080;x+=58)t+=`<rect x="${x}" y="842" width="34" height="18" rx="4" fill="#b9793f"/>`;return t+'<rect x="0" y="836" width="1080" height="11" fill="#14213d"/>'}
function footer(){const e=(o,k)=>{let d='';for(let x=0;x<=1080;x+=18)d+=`L${x} ${o+Math.sin(x*k)*5+Math.sin(x*.21+k*90)*5}`;return d};
  return`<path d="M0 1100${e(876,.047)}L1080 1100Z" fill="#fff"/><path d="M0 1100${e(890,.061)}L1080 1100Z" fill="#139fd4"/>`}
const defs=`<defs><pattern id="ht" width="12" height="12" patternUnits="userSpaceOnUse"><circle cx="4" cy="4" r="2.4" fill="#14213d" opacity=".12"/></pattern>
<filter id="stk" x="-10%" y="-10%" width="120%" height="125%"><feMorphology in="SourceAlpha" operator="dilate" radius="9" result="d"/><feFlood flood-color="#fff"/><feComposite in2="d" operator="in" result="w"/><feDropShadow in="w" dx="0" dy="7" stdDeviation="5" flood-color="#14213d" flood-opacity=".28" result="ws"/><feMerge><feMergeNode in="ws"/><feMergeNode in="SourceGraphic"/></feMerge></filter></defs>`;
const wheel=(x,r)=>`<g class="w" data-x="${x}" data-r="${r}"><circle cx="${x}" cy="${-r}" r="${r}" fill="#14213d"/><circle cx="${x}" cy="${-r}" r="${r*.55}" fill="#ffc926"/><circle cx="${x}" cy="${-r}" r="${r*.2}" fill="#14213d"/></g>`;
// Both pieces stand on y=0 with their left edge at x=0.
const wagon=(x,s,w=280)=>`<g transform="translate(${x} 836) scale(${s})"><rect x="${w-20}" y="-66" width="70" height="14" fill="#14213d"/><path d="M10-138H${w-10}L${w-28}-40H28Z" fill="#139fd4"/><path d="M10-138H${w-10}L${w-28}-40H28Z" fill="url(#ht)"/><rect y="-150" width="${w}" height="24" rx="12" fill="#0e7fab"/>${wheel(70,28)}${wheel(w-70,28)}</g>`;
const engine=(x,s)=>`<g transform="translate(${x} 836) scale(${s}) translate(-678 0)"><rect x="696" y="-264" width="150" height="216" rx="16" fill="#FF6410"/><rect x="678" y="-280" width="186" height="32" rx="16" fill="#14213d"/><rect x="720" y="-224" width="100" height="78" rx="14" fill="#d9f0fa"/><path d="M730-156L770-216H790L750-156Z" fill="#fff"/><rect x="830" y="-182" width="164" height="134" rx="40" fill="#FF6410"/><rect x="830" y="-182" width="80" height="134" fill="#FF6410"/><rect x="884" y="-182" width="18" height="134" fill="#ffc926"/><path d="M912-180L904-240H966L958-180Z" fill="#14213d"/><rect x="894" y="-256" width="82" height="24" rx="12" fill="#ffc926"/><circle cx="990" cy="-134" r="21" fill="#ffc926"/><circle cx="990" cy="-134" r="11" fill="#fff"/><path d="M984-74H1008L1038-14H984Z" fill="#14213d"/><rect x="690" y="-64" width="306" height="28" rx="10" fill="#14213d"/><rect x="696" y="-248" width="150" height="184" fill="url(#ht)"/>${wheel(738,34)}${wheel(828,34)}${wheel(922,28)}</g>`;
document.querySelector('#back').innerHTML=defs+`<g id="bunt">${bunting()}</g>`+rails();
document.querySelector('#front').innerHTML=footer();
