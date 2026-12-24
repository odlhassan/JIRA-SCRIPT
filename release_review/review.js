(async () => {
'use strict';
const el = id => document.getElementById(id);
const productReleases = document.body.dataset.productReleases === 'true';
const film = el('overview-video');
const filmStatus = el('film-status');
film.addEventListener('error', () => {
  filmStatus.hidden = false;
  filmStatus.textContent = 'The achievements film could not load. Reload to try again.';
});
let data;
try {
  const response = await fetch(productReleases ? '/api/release-review' : '/api/release-review/showcase');
  if (!response.ok) throw new Error('Inventory unavailable');
  data = await response.json();
} catch {
  el('results').textContent = 'The feature inventory could not load. Reload to try again.';
  return;
}
const rows = data.features.map(row => ({...row, name: row.title, dates: row.recorded_date_ranges}));
const products = data.products;
el('manage-review').hidden = !data.can_manage;
if (!productReleases) {
  el('achievements').hidden = false;
  if (data.overview_url) {
    film.poster = '/release-review-assets/showcase-poster.jpg';
    film.src = data.overview_url;
  } else {
    film.removeAttribute('controls');
    filmStatus.hidden = false;
    filmStatus.textContent = 'The achievements film is awaiting upload.';
  }
} else {
  el('achievements').style.display = 'none';
}
const pauseOtherVideos = event => {
  document.querySelectorAll('video').forEach(video => {
    if (video !== event.currentTarget) video.pause();
  });
};
film.addEventListener('play', pauseOtherVideos);
const create=(tag,txt,cl)=>{const e=document.createElement(tag);if(txt!==undefined)e.textContent=txt;if(cl)e.className=cl;return e};
const norm=s=>s.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g,' ').trim();
function featureCard(x, date, titleTag) {
  const withVideo = Boolean(x.video_url);
  const card=create('article',undefined,'feature-card'+(withVideo?' demo-card':''));
  card.id = 'feature-' + x.id;
  const body=create('div',undefined,'feature-card-body');
  const title=create(titleTag,x.name,'feature-card-title');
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
   const actions = create('div', undefined, 'video-action');
   const copy = create('button', 'Copy video link', 'video-copy');
   copy.type = 'button';
   const feedback = create('span', undefined, 'video-copy-feedback');
   feedback.setAttribute('role', 'status');
   const link = create('input', undefined, 'video-copy-url');
   link.type = 'url';
   link.readOnly = true;
   link.hidden = true;
   const watchUrl = productReleases ? video.src : new URL('/release-review/watch/' + x.id, location.origin).href;
   link.setAttribute('aria-label', 'Video link');
   copy.addEventListener('click', async () => {
     feedback.textContent = '';
     try {
       await navigator.clipboard.writeText(watchUrl);
       link.hidden = true;
       feedback.textContent = 'Video link copied.';
     } catch {
       link.value = watchUrl;
       link.hidden = false;
       link.focus();
       link.select();
       feedback.textContent = 'Copy the selected video URL.';
     }
   });
   actions.append(copy, feedback, link);
   body.append(actions);
   card.append(video);
  }
  card.append(body);
  return card;
}

if (productReleases) {
  renderProductReleases();
  return;
}

function renderProductReleases() {
  const product = document.body.dataset.product;
  const date = document.body.dataset.releaseDate;
  const prefix = location.pathname.startsWith('/product-releases') ? '/product-releases' : '';
  const slug = name => name.toLowerCase().replaceAll(' ', '-');
  const productPath = name => name ? prefix + '/' + slug(name) : prefix || '/';
  const dateFormat = new Intl.DateTimeFormat('en-GB', {
    day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC'
  });
  const formatDate = value => dateFormat.format(new Date(value + 'T00:00:00Z'));
  const datedRows = rows.filter(row => row.release_date);
  const selected = datedRows.filter(row => (!product || row.product === product) && (!date || row.release_date === date));
  const marks = new Map([['','all'],['Fintech Fuel','fintech-fuel'],['Digital Log','digital-log'],
    ['OmniChat','omnichat'],['OmniConnect','omniconnect'],['OmniDocs','omnidocs'],['OmniProcess','omniprocess']]);
  function mark(name) {
    const box = create('span', undefined, 'product-mark ' + (marks.get(name) || 'all'));
    box.setAttribute('aria-hidden','true');
    const image = create('img');
    image.alt = '';
    box.append(image);
    return box;
  }
  const available = new Set([...marks.keys(), ...products]);
  available.delete('');
  if (product) available.add(product);
  for (const name of ['', ...available]) {
    const link = create('a', undefined, 'release-product-link');
    link.href = productPath(name);
    if (name === product) link.setAttribute('aria-current', date ? 'location' : 'page');
    const count = datedRows.filter(row => !name || row.product === name).length;
    link.append(mark(name), create('span', name || 'All products', 'product-name'), create('span', count, 'product-total'));
    el('products').append(link);
  }
  el('total').textContent = selected.length;
  el('democount').textContent = selected.filter(row => row.video_url).length;
  el('product-count').textContent = product ? 1 : available.size;
  if (product) el('product-count').nextElementSibling.textContent = 'Product';
  el('inventory-title').textContent = date ? product + ' · ' + formatDate(date) : product || 'All products';
  if (date) {
    const back = create('a', 'All ' + product + ' releases', 'release-back');
    back.href = productPath(product);
    el('inventory-title').before(back);
  }
  const search = el('search');
  const result = el('results');
  function renderReleases() {
    const tokens = norm(search.value).split(' ').filter(Boolean);
    const groups = new Map();
    const matches = selected.filter(row => tokens.every(token =>
      norm(row.title + ' ' + row.product + ' ' + row.brief + ' ' + row.release_date).includes(token)
    ));
    for (const row of matches) {
      const key = row.release_date + '/' + row.product;
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(row);
    }
    el('summary').textContent = matches.length + ' of ' + selected.length + ' features';
    result.replaceChildren();
    if (!matches.length) {
      result.append(create('p', search.value ? 'No releases match this search.' : 'No dated releases are available.', 'empty'));
      return;
    }
    for (const [, items] of [...groups].sort(([a], [b]) => b.localeCompare(a))) {
      const release = items[0];
      const section = create('section', undefined, 'showcase-product dated-release');
      if (!date) {
        const heading = create('h3', undefined, 'group-title');
        const link = create('a', (product ? '' : release.product + ' · ') + formatDate(release.release_date));
        link.href = productPath(release.product) + '/' + release.release_date;
        link.prepend(mark(release.product));
        heading.append(link);
        section.append(heading);
      }
      const grid = create('div', undefined, 'feature-grid');
      grid.append(...items.map(row => featureCard(row, '', date ? 'h3' : 'h4')));
      section.append(grid);
      result.append(section);
    }
  }
  search.addEventListener('input', renderReleases);
  el('reset').addEventListener('click', () => {
    search.value = '';
    renderReleases();
    search.focus();
  });
  renderReleases();
  if (/^#feature-[a-f0-9]{32}$/.test(location.hash)) {
    el(location.hash.slice(1))?.scrollIntoView({block: 'start'});
  }
}

let current = document.body.dataset.product || '';
const search=el('search'), from=el('from'), to=el('to'), undated=el('undated');
const recorded = rows.flatMap(row => row.dates.flat());
const first = recorded.reduce((earliest, value) => value < earliest ? value : earliest, '2026-09-01');
const last = recorded.reduce((latest, value) => value > latest ? value : latest, '2026-12-04');
from.min = from.value = first;
to.max = to.value = last;
const months=[['Sep','2026-09-01','2026-09-30'],['Oct','2026-10-01','2026-10-31'],['Nov','2026-11-01','2026-11-30'],['Dec','2026-12-01',last < '2026-12-31' ? last : '2026-12-31']];
const fmt=new Intl.DateTimeFormat('en-GB',{day:'numeric',month:'short',timeZone:'UTC'});
const toUtcDate = date => new Date(date + 'T00:00:00Z');
const format = date => fmt.format(toUtcDate(date));
const showcaseFormat = new Intl.DateTimeFormat('en-GB', {
  day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC',
});
el('showcase-range').textContent = showcaseFormat.formatRange(toUtcDate(first), toUtcDate(last)).toUpperCase();
el('total').textContent=rows.length;
const playable = row => Boolean(row.video_url);
el('product-count').textContent = new Set(rows.map(row => row.product)).size;
function selectProduct(product) {
  current = product;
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
   grid.append(featureCard(x, dateLabel(x), 'h5'));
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
