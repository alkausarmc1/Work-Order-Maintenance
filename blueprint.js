(()=>{const d=document;d.body.classList.add('bp');
const bar=d.createElement('div');bar.className='bp-top';
bar.innerHTML='<span class="bp-ok"><i></i>SYSTEM ONLINE</span><span class="bp-clock"><span id="bp-date"></span><b id="bp-time"></b></span>';d.body.prepend(bar);
const g=d.createElement('div');g.className='bp-gear';g.setAttribute('aria-hidden','true');
g.innerHTML='<svg viewBox="0 0 100 100" fill="none" stroke="currentColor" stroke-width=".8"><circle cx="50" cy="50" r="22"/><circle cx="50" cy="50" r="32" stroke-dasharray="2 2"/><path d="M50 8V14M50 86V92M8 50H14M86 50H92M20.3 20.3L24.5 24.5M75.5 75.5L79.7 79.7M79.7 20.3L75.5 24.5M24.5 75.5L20.3 79.7" stroke-width="4"/><circle cx="50" cy="50" r="40" stroke-dasharray="6 4"/></svg>';d.body.prepend(g);
const f=d.createElement('footer');f.className='bp-foot';f.innerHTML='\u00a9 2026 <b>PT Kharisma Alam Persada 2</b> \u2014 Divisi Maintenance & Plant Engineering';d.body.append(f);
const tf=new Intl.DateTimeFormat('id-ID',{timeZone:'Asia/Makassar',hour:'2-digit',minute:'2-digit',second:'2-digit',hour12:false}),
df=new Intl.DateTimeFormat('id-ID',{timeZone:'Asia/Makassar',weekday:'long',day:'numeric',month:'long',year:'numeric'});
const t=()=>{const n=new Date();d.getElementById('bp-date').textContent=df.format(n);d.getElementById('bp-time').textContent=tf.format(n).replace(/\./g,':')+' WITA'};t();setInterval(t,1000)})();
