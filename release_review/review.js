(async () => {
'use strict';
const el = id => document.getElementById(id);
const film = el('overview-video');
const filmStatus = el('film-status');
film.addEventListener('error', () => {
  filmStatus.hidden = false;
  filmStatus.textContent = 'The achievements film could not load. Reload to try again.';
});
let data;
try {
  const response = await fetch('/api/release-review');
  if (!response.ok) throw new Error('Inventory unavailable');
  data = await response.json();
} catch {
  el('results').textContent = 'The feature inventory could not load. Reload to try again.';
  return;
}
const rows = data.features.map(row => ({...row, name: row.title, dates: row.recorded_date_ranges}));
const products = data.products;
el('manage-review').hidden = !data.can_manage;
if (!data.public_view) {
  el('achievements').hidden = false;
  if (data.overview_url) {
    film.poster = '/release-review-assets/poster.jpg';
    film.src = data.overview_url;
  } else {
    film.removeAttribute('controls');
    filmStatus.hidden = false;
    filmStatus.textContent = 'The achievements film is awaiting upload.';
  }
} else {
  el('achievements').style.display = 'none';
  const intro = document.querySelector('.hero-intro');
  if (intro) intro.replaceChildren(Object.assign(document.createElement('p'), {
    textContent: 'Explore the latest feature demos from Octopus Digital.'
  }));
}
const pauseOtherVideos = event => {
  document.querySelectorAll('video').forEach(video => {
    if (video !== event.currentTarget) video.pause();
  });
};
film.addEventListener('play', pauseOtherVideos);
const productReleases = document.body.dataset.productReleases === 'true';
const routePrefix = location.pathname.startsWith('/product-releases') ? '/product-releases' : '';
let current = document.body.dataset.product || '';
const search=el('search'), from=el('from'), to=el('to'), undated=el('undated');
const recorded = rows.flatMap(row => row.dates.flat());
const first = recorded.reduce((earliest, value) => value < earliest ? value : earliest, '2026-09-01');
const last = recorded.reduce((latest, value) => value > latest ? value : latest, '2026-12-04');
from.min = from.value = first;
to.max = to.value = last;
const months=[['Sep','2026-09-01','2026-09-30'],['Oct','2026-10-01','2026-10-31'],['Nov','2026-11-01','2026-11-30'],['Dec','2026-12-01',last < '2026-12-31' ? last : '2026-12-31']];
const create=(tag,txt,cl)=>{const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cl)e.className=cl;return e};
const norm=s=>s.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g,' ').trim();
const fmt=new Intl.DateTimeFormat('en-GB',{day:'numeric',month:'short',timeZone:'UTC'});
const format=d=>fmt.format(new Date(d+'T00:00:00Z'));
el('total').textContent=rows.length;
const playable = row => Boolean(row.video_url);
el('product-count').textContent = new Set(rows.map(row => row.product)).size;
function selectProduct(product) {
  current = product;
  if (productReleases) {
    const slug = product.toLowerCase().replaceAll(' ', '-');
    history.replaceState(null, '', (routePrefix + (slug ? '/' + slug : '')) || '/');
  }
}
const availableProducts = new Set(products);
if (current) availableProducts.add(current);
const tabs=new Map();for(const p of ['',...availableProducts]){const b=create('button');b.type='button';b.append(create('span',p||'All products'),create('span',p?rows.filter(x=>x.product===p).length:rows.length));b.addEventListener('click',()=>{selectProduct(p);render()});tabs.set(p,b);el('products').append(b)}
const ticks=months.map(([name,start,end])=>{const b=create('button',name);b.type='button';b.setAttribute('aria-label',name+' 2026');b.addEventListener('click',()=>setDates(start,end,false));el('months').append(b);return b});
function setDates(a,b,u){from.value=a;to.value=b;undated.checked=u;render()}
function render(){el('democount').textContent=rows.filter(playable).length;const terms=norm(search.value).split(' ').filter(Boolean), a=from.value||first,b=to.value||last;
from.max=b;to.min=a;
const valid=a>=first&&b<=last&&a<=b;
el('range-label').textContent=valid?format(a)+' to '+format(b):'Choose a valid date range';
ticks.forEach((t,i)=>{const [,s,e]=months[i];t.setAttribute('aria-pressed',String(a===s&&b===e));t.classList.toggle('in-range',valid&&a<=e&&b>=s)});
for(const [p,button] of tabs)button.setAttribute('aria-pressed',String(current===p));
el('inventory-title').textContent=current||'All products';
const shown=valid?rows.filter(x=>{const ds=x.dates;return (!current||x.product===current)&&terms.every(t=>norm(x.name+' '+x.product+' '+x.brief).includes(t))&&(ds.length?ds.some(d=>a<=(d[1]||d[0])&&b>=d[0]):undated.checked)}):[];
el('summary').textContent=shown.length+' of '+rows.length+' features';
const root=el('results');root.replaceChildren();if(!shown.length){root.append(create('p','No features match these filters. Try another range or clear the filters.','empty'));return}
const demos=shown.filter(playable), others=shown.filter(x=>!playable(x));
function dateLabel(x){
 const hits=x.dates.filter(d=>a<=(d[1]||d[0])&&b>=d[0]);
 return hits.map(d=>d[1] ? format(d[0]) + ' to ' + format(d[1]) : format(d[0])).join(' / ');
}
function grouping(items, withVideo){
 if(!items.length)return;
 const block=create('section',undefined,'showcase-section');
 const intro=create('div',undefined,'showcase-intro');
 intro.append(create('h3',withVideo?'Feature videos':'More features'));
 if(withVideo)intro.append(create('p','Watch individual feature videos by product.'));
 block.append(intro);
 for(const product of products){
  const group=items.filter(x=>x.product===product);
  if(!group.length)continue;
  const section=create('section',undefined,'showcase-product');
  const heading=create('h4',undefined,'group-title');
  heading.append(create('span',product),create('span',group.length));
  section.append(heading);
  const grid=create('div',undefined,'feature-grid');
  for(const x of group){
   const card=create('article',undefined,'feature-card'+(withVideo?' demo-card':''));
   card.id = 'feature-' + x.id;
   const body=create('div',undefined,'feature-card-body');
   const title=create('h5',x.name,'feature-card-title');
   const date=dateLabel(x);
   if(date)body.append(create('p',date,'card-date'));
   body.append(title,create('p',x.brief,'feature-card-copy'));
   if(withVideo){
    const video=create('video');
    video.controls=true; video.playsInline=true; video.preload='none';
    video.src = x.video_url;
    video.setAttribute('aria-label', x.name + ' video');
    video.addEventListener('play', pauseOtherVideos);
    video.addEventListener('error', () => {
      if (!card.querySelector('.video-status')) {
        card.insertBefore(create('p', 'This video could not load. Reload to try again.', 'video-status'), body);
      }
    });
    card.append(video);
   }
   card.append(body);grid.append(card);
  }
  section.append(grid);
  block.append(section);
 }
 root.append(block);
}
grouping(demos,true); grouping(others,false);
}
search.addEventListener('input',render);from.addEventListener('change',()=>{if(from.value&&to.value&&from.value>to.value)to.value=from.value;undated.checked=false;render()});to.addEventListener('change',()=>{if(from.value&&to.value&&to.value<from.value)from.value=to.value;undated.checked=false;render()});undated.addEventListener('change',render);el('all-dates').addEventListener('click',()=>setDates(first,last,true));el('reset').addEventListener('click',()=>{search.value='';selectProduct('');setDates(first,last,true);search.focus()});render();
if (/^#feature-[a-f0-9]{32}$/.test(location.hash)) {
  const targetCard = el(location.hash.slice(1));
  if (targetCard) targetCard.scrollIntoView({block: 'start'});
}
})();
