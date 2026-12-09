/* Template logsheet + P2H (dari Log_Sheet_Alat_Berat.xlsx) dan penyusun halaman cetak.
   Dipakai oleh operator.html, cetak_logsheet.html. */
(function(){
const TPL={"wl": {"A": ["Periksa Level / Batas & Kondisi Oli Mesin", "Periksa Level / Batas & Kondisi Oli Hydraulic", "Periksa Level / Batas & Kondisi Oli Transmisi", "Periksa Level / Batas & Kondisi Air Radiator", "Periksa Level / Batas & Kondisi Batttery", "Periksa Level / Batas & Kondisi Bahan Bakar", "Periksa Kondisi Bagian Tali Kipas", "Periksa Kebersihan Saringan Udara", "Buang Sendimen Air Water Separator & Tank Solar", "Periksa Tekanan Ban & Baut Roda", "Periksa Kebocoran Oli, Solar & Air Radiator", "Periksa Kebocoran Bagian Bawah Mesin", "Periksa Kerusakan Hose - Hose & Cyl Hydraulic", "Periksa Bagian Bucket Depan ( Cutting Edge & End Bit)", "Greasing Bagian Nipple Grease ( Semua )", "Periksa Kondisi Sabuk Pengaman", "Periksa Kondisi Bunyi Klakson Dan Lampu Kerja", "Periksa Kondisi Jok Operator", "Periksa Kodisi Kaca Kaca Cabin ,Tangga & Pegangan", "Pemeriksaan Alarm Mundur & Pendingin Ac", "Self Test Monitor Mesin"], "B": ["Pompa Grease ( Grease Gun )", "Pile ( Ember) Grease", "Alat Pemadam Api Ringan"], "C": ["Melakukan Pemanasan Mesin ± 5 Menit", "Melakukan Pergerakan Hydraulic", "Melakukan Pergerakan Maju & Mundur Alat", "Melakukan Test Brake / Rem", "Periksa Panel Monitor System", "Pemeriksaan Suara Abnormal Mesin", "Periksa Warna Asap Gas Buang", "Periksa Kebocoran Oli , Air , Solar Dan Gas Buang", "Pengecekan Keliling Mesin Secara Keseluruhan"], "D": ["Pendinginan Mesin ± 5 Menit", "Parkir Kondisi Aman , Rata Dan Rapih", "Membersihkan Mesin Setelah Berkerja", "Lakukan Pengecekan Keliling Mesin Secara Menyeluruh"]}, "ex": {"A": ["Periksa Level / Batas & Kondisi Oli Mesin", "Periksa Level / Batas & Kondisi Oli Hydraulic", "Periksa Level / Batas & Kondisi Oli Swing Drive", "Periksa Level / Batas & Kondisi Air Radiator", "Periksa Level / Batas & Kondisi Batttery", "Periksa Level / Batas & Kondisi Bahan Bakar", "Periksa Kondisi Bagian Tali Kipas", "Periksa Kebersihan Saringan Udara", "Buang Sendimen Air Water Separator & Tank Solar", "Periksa Kekencangan Track Link & Undercariage", "Periksa Kebocoran Oli, Solar & Air Radiator", "Periksa Kebocoran Bagian Bawah Mesin", "Periksa Kerusakan Hose - Hose & Cyl Hydraulic", "Periksa Bagian Bucket ( Kuku Bucket & End Bit )", "Greasing Bagian Nipple Grease ( Semua )", "Pemeriksaan Bagian Final Drive", "Periksa Kondisi Sabuk Pengaman", "Periksa Kondisi Bunyi Klakson Dan Lampu Kerja", "Periksa Kondisi Jok Operator", "Periksa Kodisi Kaca Kaca Cabin ,Tangga & Pegangan", "Pemeriksaan Alarm Mundur & Pendingin Ac", "Self Test Monitor Mesin"], "B": ["Pompa Grease ( Grease Gun )", "Pile ( Ember) Grease", "Alat Pemadam Api Ringan"], "C": ["Melakukan Pemanasan Mesin ± 5 Menit", "Melakukan Pergerakan Hydraulic", "Melakukan Pergerakan Maju & Mundur Alat", "Melakukan Test Brake / Rem", "Periksa Panel Monitor System", "Pemeriksaan Suara Abnormal Mesin", "Periksa Warna Asap Gas Buang", "Periksa Kebocoran Oli , Air , Solar Dan Gas Buang", "Pengecekan Keliling Mesin Secara Keseluruhan"], "D": ["Pendinginan Mesin ± 5 Menit", "Parkir Kondisi Aman , Rata Dan Rapih", "Membersihkan Mesin Setelah Berkerja", "Lakukan Pengecekan Keliling Mesin Secara Menyeluruh"]}, "kn": {"A": ["Periksa Level / Batas & Kondisi Oli Mesin", "Periksa Level / Batas & Kondisi Oli Rem", "Periksa Level / Batas & Kondisi Oli Transmisi", "Periksa Level / Batas & Kondisi Air Radiator & Radiator", "Periksa Level / Batas & Kondisi Batttery", "Periksa Level / Batas & Kondisi Power Steering", "Periksa Kondisi Bagian Tali Kipas", "Periksa Kebersihan Saringan Udara", "Buang Sendimen Air Water Separator & Tank Solar", "Periksa Tekanan Ban & Baut Roda & Ban Cadangan", "Periksa Kebocoran Oli, Solar & Air Radiator", "Periksa Kondisi Bagian Spring", "Periksa Kondisi Sabuk Pengaman", "Periksa Kondisi Lampu Malam Jauh / Dekat", "Periksa Kondisi Lampu Sign / Belok", "Periksa Kondisi Lampu Rem", "Periksa Kondisi Jok Operator", "Periksa Kodisi Kaca Kaca Cabin ,Tangga & Pegangan", "Pemeriksaan Alarm Mundur ( Attach) & Pendingin Ac", "Self Test Monitor Mesin"], "B": ["First Aid ( Kotak Pk3)", "Alat Pemadam Api Ringan"], "C": ["Melakukan Pemanasan Mesin ± 5 Menit", "Melakukan Test Brake / Rem", "Periksa Panel Monitor System", "Pemeriksaan Suara Abnormal Mesin", "Periksa Warna Asap Gas Buang", "Periksa Kebocoran Oli , Air , Solar Dan Gas Buang", "Pengecekan Keliling Mesin Secara Keseluruhan"], "D": ["Pendinginan Mesin ± 5 Menit", "Parkir Kondisi Aman , Rata Dan Rapih", "Membersihkan Mesin Setelah Berkerja", "Lakukan Pengecekan Keliling Mesin Secara Menyeluruh"]}};
const FORM={wl:'ASP-M/FMR-010-WL',bl:'ASP-M/FMR-010-BL',ex:'ASP-M/FMR-010-EX',dt:'ASP-M/FMR-010-DT',in:'ASP-M/FMR-010-IN',fn:'ASP-M/FMR-010-FN',st:'ASP-M/FMR-010-ST'};
/* urutan penting: yang pertama cocok dipakai */
const KIND=[
 [/xc\s*938/i,{t:'wl',title:'WHEEL LOADER XCMG XC938',form:FORM.wl,no:'Nomor Alat'}],
 [/lw\s*300/i,{t:'wl',title:'WHEEL LOADER LW300KN',form:FORM.wl,no:'Nomor Alat'}],
 [/backhoe/i,{t:'wl',title:'BACKHOE LOADER',form:FORM.bl,no:'Nomor Alat'}],
 [/loader/i,{t:'wl',title:null,form:FORM.wl,no:'Nomor Alat'}],
 [/excavator|xe\s*135/i,{t:'ex',title:'EXCAVATOR',form:FORM.ex,no:'Nomor Alat'}],
 [/dump|truk|truck/i,{t:'kn',title:null,form:FORM.dt,no:'NO. Polisi',plat:[[/0?1\b/,'KB 8579 DC'],[/0?2\b/,'KB 8880 DC']]}],
 [/double\s*cabin/i,{t:'kn',title:'Double Cabin Mill KAP- 2',form:'',no:'NO. Polisi',drv:1}],
 [/innova/i,{t:'kn',title:'TOYOTA KIJANG INNOVA',form:FORM.in,no:'NO. Polisi',plat:'B 1044 UKJ',drv:1}],
 [/fortuner/i,{t:'kn',title:'TOYOTA FORTUNER',form:FORM.fn,no:'NO. Polisi',plat:'B 1409 UJF',drv:1}],
 [/strada|triton/i,{t:'kn',title:'MITSUBISHI STRADA TRITON',form:FORM.st,no:'NO. Polisi',plat:'KB 9798 DA',drv:1}],
 [/bus/i,{t:'kn',title:null,form:'',no:'NO. Polisi',drv:1}]
];
const esc=t=>String(t==null?'':t).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
function unitOf(m){const x=String((m&&m.u)||'').toUpperCase();if(x==='KM'||x==='HM')return x;return /innova|fortuner|strada|triton|double\s*cabin|\bbus\b|dump|truk|truck/i.test((m&&m.n)||'')?'KM':'HM'}
function info(m){
 const n=String((m&&m.n)||'');let k=KIND.find(x=>x[0].test(n));
 k=k?k[1]:{t:'kn',title:null,form:'',no:'NO. Polisi',drv:1};
 let plat=k.plat||'';if(Array.isArray(plat)){const p=plat.find(x=>x[0].test(n));plat=p?p[1]:''}
 return{t:k.t,title:k.title||n.toUpperCase(),form:(m&&m.fno)||k.form,no:k.no,plat:(m&&m.plat)||plat,drv:!!k.drv,u:unitOf(m)}
}
const tmin=x=>{const p=String(x||'').split(':');return p.length<2||p[0]===''?null:(+p[0])*60+(+p[1])};
const dur=(a,b)=>{const x=tmin(a),y=tmin(b);return x===null||y===null?0:((y-x)%1440+1440)%1440};
const f1=v=>(v===null||v===undefined||v===''||isNaN(+v))?'':(Math.round(+v*10)/10).toFixed(1);
const fj=mn=>{if(!mn)return '';const h=mn/60;return Number.isInteger(h)?String(h):(Math.round(h*10)/10).toFixed(1)};
const HARI=['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'],BLN=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
function tgl(d){const m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(d||'');if(!m)return '';const t=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]));return HARI[t.getUTCDay()]+', '+(+m[3])+' '+BLN[+m[2]-1]+' '+m[1]}
/* HM per kegiatan: pakai hm yang sudah disimpan (setelah disetujui), kalau belum dibagi menurut lamanya jam */
function rows(o){
 const J=(o.jobs||[]).filter(j=>j&&j.ket),aw=+o.hmAwal,ak=+o.hmAkhir,ok=!isNaN(aw)&&!isNaN(ak)&&o.hmAwal!==''&&o.hmAkhir!==''&&o.hmAwal!=null&&o.hmAkhir!=null;
 const T=ok?Math.round((ak-aw)*10)/10:0,D=J.map(j=>dur(j.a,j.b)),sd=D.reduce((a,b)=>a+b,0);
 let cur=ok?aw:0,left=T;
 return J.map((j,i)=>{let h=null;
  if(ok){if(j.hm!==undefined&&j.hm!==null&&j.hm!==''){h=Math.round(+j.hm*10)/10}else if(i===J.length-1){h=Math.round(left*10)/10}else{h=sd?Math.round(T*D[i]/sd*10)/10:(i===0?T:0)}}
  const r={ket:j.ket,lok:j.lok||'',a:j.a||'',b:j.b||'',jm:fj(D[i]),ha:ok?f1(cur):'',hb:ok?f1(cur+h):'',hj:ok?f1(h):''};
  if(ok){cur=Math.round((cur+h)*10)/10;left=Math.round((left-h)*10)/10}
  return r})
}
const CSS=`
.ls-sheet{width:194mm;margin:0 auto 10px;padding:0;background:#fff;color:#000;font:7.4pt/1.15 Arial,Helvetica,sans-serif;box-sizing:border-box}
.ls-sheet *{box-sizing:border-box}
.ls-hd{display:flex;justify-content:space-between;align-items:flex-start}
.ls-co{font-weight:700;font-size:8.6pt}.ls-pm{font-style:italic;font-size:7.4pt}.ls-fn{font-size:7pt}
.ls-ti{font-size:8pt;border-bottom:1px solid #000;margin-top:3mm;padding-bottom:.3mm}
.ls-un{font-weight:700;font-size:8.4pt;margin:.6mm 0 1.6mm}
.ls-if{width:100%;border-collapse:collapse;margin-bottom:2mm}.ls-if td{border:1px solid #000;padding:.9mm 1.2mm;font-size:7.2pt;height:4mm}
.ls-if td.k{width:22mm;border-right:0}.ls-if td.c{width:3mm;border-left:0;border-right:0;text-align:center}.ls-if td.v{border-left:0;font-weight:700}
.ls-sec{font-weight:700;font-size:8pt;margin:1.4mm 0 .8mm}.ls-sec b{display:inline-block;width:8mm;font-weight:700}
.ls-p2h{display:flex;gap:1.2mm;align-items:flex-start}.ls-p2h>div{flex:1;min-width:0}
.ls-t{width:100%;border-collapse:collapse;table-layout:fixed;margin-bottom:2.2mm}
.ls-t td{border:1px solid #000;padding:0 .8mm;height:3.75mm;overflow:hidden;white-space:nowrap;text-overflow:clip;font-size:6.6pt}
.ls-t td.n{width:5mm;text-align:center}.ls-t td.b{width:10.5mm;text-align:center;font-size:8pt;font-weight:700}
.ls-t tr.h td{font-weight:700;text-align:center;font-size:6.6pt}.ls-t tr.h td.tt{text-align:left}
.ls-t td.x{background:#e9e9e9}
.ls-e td{padding:0 .4mm;text-align:center}.ls-e td:nth-child(2){text-align:left;padding:0 .8mm}
.ls-ct{text-align:center;margin:1mm 0 1mm;font-size:7pt}
.ls-ln{display:flex;gap:1.2mm;height:4.2mm;align-items:flex-end;font-size:6.6pt;border-bottom:1px dotted #000;margin:0 0 .6mm 1mm;white-space:nowrap;overflow:hidden}.ls-ln i{font-style:normal;width:3mm}
.ls-u{width:100%;border-collapse:collapse;table-layout:fixed}
.ls-u td,.ls-u th{border:1px solid #000;padding:0 .8mm;height:4.3mm;font-size:6.8pt;text-align:center;font-weight:400;overflow:hidden;white-space:nowrap}
.ls-u th{font-weight:400;height:3.9mm}.ls-u td.t{text-align:left}
.ls-sg{display:flex;justify-content:space-between;margin-top:6mm;padding:0 6mm;font-size:7.4pt}
.ls-sg>div{width:36mm;text-align:left}.ls-sg .sp{height:15mm;display:flex;align-items:flex-end;font-weight:700}.ls-sg .rl{border-top:0;margin-top:1mm}
.ls-note{font-size:6.6pt;margin-top:1.5mm;color:#444}
@media print{body{background:#fff!important}.ls-sheet{margin:0;page-break-after:always;break-after:page}.ls-sheet:last-child{page-break-after:auto;break-after:auto}.noprint{display:none!important}@page{size:A4 portrait;margin:8mm 8mm}}
`;
function grp(L,title,items,vals,extra){
 return `<table class="ls-t"><colgroup><col style="width:5mm"><col><col style="width:10.5mm"><col style="width:10.5mm"></colgroup><tr class="h"><td class="n">${L}</td><td class="tt">${title}</td><td>BAIK</td><td>TIDAK</td></tr>`+
 items.map((t,i)=>{const v=vals?vals.charAt(i):'';return `<tr><td class="n">${i+1}</td><td>${esc(t)}</td><td class="b">${v==='B'?'\u2713':''}</td><td class="b">${v==='T'?'\u2713':''}</td></tr>`}).join('')+'</table>'}
/* Beberapa laporan (beda shift) untuk unit dan tanggal yang sama digabung jadi satu lembar */
const sKey=x=>x.shift=='1'?420:x.shift=='2'?1020:(tmin(String(x.shift||'').split('-')[0])??9999);
const sLbl=x=>x.shift=='1'||x.shift=='2'?'Shift '+x.shift:'Jam '+(x.shift||'-');
function merge(list){
 const P=[...list].sort((a,b)=>sKey(a)-sKey(b)||(+a.hmAkhir||0)-(+b.hmAkhir||0));
 if(P.length<2)return P[0];
 const nm=x=>String(x.op||'').toUpperCase(),p2h={};
 ['A','B','C','D'].forEach(k=>{const v=P.map(x=>(x.p2h||{})[k]||''),len=Math.max(...v.map(s=>s.length));p2h[k]=Array.from({length:len},(_,i)=>v.some(s=>s[i]==='T')?'T':v.some(s=>s[i]==='B')?'B':' ').join('')});
 const has=v=>v!==undefined&&v!==null&&v!=='',fill=[],oli=[];
 P.forEach(x=>{const b=x.bbm||{};[['h1','l1'],['h2','l2']].forEach(([h,l])=>{if(+b[l]>0)fill.push([b[h],+b[l]])});if(+b.lo>0)oli.push([b.ho,+b.lo])});
 const sum=a=>a.length?[a[a.length-1][0],a.reduce((t,q)=>t+q[1],0)]:[],f1_=fill[0]||[],f2_=sum(fill.slice(1)),o_=sum(oli);
 return{...P[0],parts:P,shift:P.map(x=>x.shift=='1'||x.shift=='2'?x.shift:x.shift||'-').join(' & '),
  op:[...new Set(P.map(nm).filter(Boolean))].join(' / '),p2h,bbm:{h1:f1_[0],l1:f1_[1],h2:f2_[0],l2:f2_[1],ho:o_[0],lo:o_[1]},
  temuan:P.flatMap(x=>(x.temuan||[]).map(t=>'['+sLbl(x)+'] '+t))}
}
function render(o){
 o={...o,op:String(o.op||'').toUpperCase()};
 const m=o.m||{n:o.mn||''},I=info(m),T=TPL[I.t],P=o.p2h||{},G=o.parts?o.parts.map(x=>({x,R:rows(x)})):[{R:rows(o)}],R=G.flatMap(g=>g.R),H=o.parts?G.length:0,N=Math.max(20-H,R.length),bb=o.bbm||{};
 const U=I.u,te=(o.temuan||[]).slice(0,5);
 const ln=i=>`<div class="ls-ln"><i>${i+1}</i><span>${esc(te[i]||'')}</span></div>`;
 let no=0;const line=r=>`<tr><td>${++no}</td><td>${r.ha||''}</td><td>${r.hb||''}</td><td>${r.hj||''}</td><td>${r.a||''}</td><td>${r.b||''}</td><td>${r.jm||''}</td><td class="t">${esc(r.ket||'')}</td><td class="t">${esc(r.lok||'')}</td></tr>`;
 const sep=x=>`<tr><td colspan="9" class="t" style="font-weight:700;background:#ddd;-webkit-print-color-adjust:exact;print-color-adjust:exact">${esc(sLbl(x).toUpperCase())} \u2014 ${esc(String(x.op||'').toUpperCase())}</td></tr>`;
 const usage=G.map(g=>(g.x?sep(g.x):'')+g.R.map(line).join('')).join('')+Array.from({length:Math.max(0,N-R.length)},()=>line({})).join('');
 const e=(l,h,v)=>`<tr><td class="n">${l}</td><td>${l===3?'Oli':'Pengisian BBM'}</td><td>${f1(h)}</td><td>${f1(v)}</td><td></td></tr>`;
 const shiftTxt=o.shift==='1'||o.shift==1?'1':(o.shift==='2'||o.shift==2?'2':esc(o.shift||''));
 return `<section class="ls-sheet">
 <div class="ls-hd"><div><div class="ls-co">PT. KHARISMA ALAM PERSADA</div><div class="ls-pm">Palm Oil Mill</div></div><div class="ls-fn">${esc(I.form)}</div></div>
 <div class="ls-ti">LOG SHEET VEHICLE RUNNING ACCOUNT</div>
 <div class="ls-un">UNIT : ${esc(I.title)}</div>
 <table class="ls-if"><tr><td class="k">Hari / Tanggal</td><td class="c">:</td><td class="v">${esc(tgl(o.d))}</td><td class="k" style="width:20mm;border-left:1px solid #000">Shift</td><td class="c">:</td><td class="v" style="width:38mm">${shiftTxt}</td></tr>
 <tr><td class="k">${I.drv?'Nama Driver':'Nama Operator'}</td><td class="c">:</td><td class="v">${esc(o.op||'')}</td><td class="k" style="border-left:1px solid #000">${esc(I.no)}</td><td class="c">:</td><td class="v">${esc(o.plat||I.plat)}</td></tr></table>
 <div class="ls-sec"><b>1</b>PEMERIKSAAN PERAWATAN HARIAN (P2H)</div>
 <div class="ls-p2h"><div>${grp('A','PEMERIKSAAN SEBELUM MESIN HIDUP',T.A,P.A)}${grp('B','PEMERIKSAAN PERLENGKAPAN',T.B,P.B)}</div>
 <div>${grp('C','PEMERIKSAAN MESIN HIDUP',T.C,P.C)}${grp('D','PEMERIKSAAN SETELAH OPERASI',T.D,P.D)}
 <table class="ls-t ls-e"><colgroup><col style="width:5mm"><col><col style="width:10mm"><col style="width:12mm"><col style="width:14mm"></colgroup><tr class="h"><td class="n" rowspan="2">E</td><td rowspan="2">PEMERIKSAAN BBM &amp; OLI</td><td rowspan="2">${U}</td><td colspan="2">LITER</td></tr><tr class="h"><td>Hari Ini</td><td>Sd Hari Ini</td></tr>
 <tr><td class="n">1</td><td>Pengisian BBM</td><td>${f1(bb.h1)}</td><td>${f1(bb.l1)}</td><td></td></tr><tr><td class="n">2</td><td>Pengisian BBM</td><td>${f1(bb.h2)}</td><td>${f1(bb.l2)}</td><td></td></tr><tr><td class="n">3</td><td>Oli</td><td>${f1(bb.ho)}</td><td>${f1(bb.lo)}</td><td></td></tr></table>
 <div class="ls-ct">Catatan Temuan Kerusakan / Tidak Normal</div>${[0,1,2,3,4].map(ln).join('')}</div></div>
 <div class="ls-sec" style="margin-top:2.2mm"><b>2</b>LAPORAN PEMAKAIAN UNIT</div>
 <table class="ls-u"><colgroup><col style="width:7mm"><col style="width:15mm"><col style="width:15mm"><col style="width:14mm"><col style="width:12mm"><col style="width:12mm"><col style="width:12mm"><col><col style="width:30mm"></colgroup>
 <tr><th rowspan="2">No.</th><th colspan="3">${U==='KM'?'KM':'HM'}</th><th colspan="3">Jam</th><th rowspan="2">Keperluan / Jenis Kegiatan</th><th rowspan="2">Lokasi Kerja</th></tr><tr><th>Awal</th><th>Akhir</th><th>Jumlah</th><th>Awal</th><th>Akhir</th><th>Jumlah</th></tr>${usage}</table>
 <div class="ls-sg"><div>Dibuat Oleh,<div class="sp">${esc(o.op||'')}</div><div class="rl">Operator I &amp; 2</div></div><div>Diketahui Oleh,<div class="sp"></div><div class="rl">Foreman Process 1 &amp; 2</div></div><div>Diperiksa Oleh,<div class="sp"></div><div class="rl">Assistant 1 &amp; 2</div></div><div>Disetujui Oleh,<div class="sp"></div><div class="rl">CA Mill</div></div></div>
 </section>`}
window.LS={merge,TPL,info,unitOf,render,rows,CSS,tgl,esc,f1,dur,fj};
})();
