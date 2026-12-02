const all=[...document.querySelectorAll('svg[aria-label]')];
const ci=all.findIndex(s=>s.getAttribute('aria-label')==='Comment');
if(ci<1) return null;
const icons=[all[ci-1],all[ci],all[ci+1],all[ci+2]].filter(Boolean)
  .filter(s=>['Like','Comment','Repost','Share'].includes(s.getAttribute('aria-label')));
// container = smallest ancestor holding all icons
let box=icons[0]; while(box && !icons.every(i=>box.contains(i))) box=box.parentElement;
const ir=icons.map(s=>({lab:s.getAttribute('aria-label'),x:s.getBoundingClientRect().left,y:s.getBoundingClientRect().top}));
const out={Like:null,Comment:null,Repost:null,Share:null};
const walker=document.createTreeWalker(box,NodeFilter.SHOW_TEXT);
let n; while(n=walker.nextNode()){
  const t=n.textContent.trim(); if(!/^\d[\d,.]*[KMB]?$/.test(t)) continue;
  const r=n.parentElement.getBoundingClientRect();
  let best=null; for(const i of ir){ if(i.x<=r.left && Math.abs(i.y-r.top)<40 && (!best||i.x>best.x)) best=i; }
  if(best && out[best.lab]===null) out[best.lab]=t;
}
return out;
