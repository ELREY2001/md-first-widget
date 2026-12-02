/* M-Converter 1.0.0 : convertisseur de fichiers en markdown (PDF, DOCX, XLSX, CSV, HTML, TXT, MD).
   Charge par le skill md-first dans un widget Claude. Tout se passe dans le navigateur, aucun envoi de fichier. */
(function(){
const root=document.getElementById('mroot');
if(!root)return;
root.innerHTML="<h2 style=\"position:absolute;left:-9999px\">Bouton M : convertisseur de fichiers en markdown</h2>\n<style>\n#dz{border:0.5px dashed var(--border-strong);border-radius:10px;padding:1rem;text-align:center;color:var(--text-secondary);cursor:pointer;font-size:13px}\n#dz.on{background:var(--bg-neutral)}\n.row{display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:12.5px;padding:5px 0;border-bottom:0.5px solid var(--border)}\n.x{background:none;border:none;cursor:pointer;color:var(--text-secondary);padding:2px 5px;height:auto}\n.opt{display:flex;align-items:center;gap:8px;font-size:12.5px;color:var(--text-secondary);margin-top:6px;flex-wrap:wrap}\n</style>\n<div style=\"display:flex;align-items:center;gap:10px\">\n<div id=\"fab\" role=\"button\" tabindex=\"0\" aria-label=\"Ouvrir le convertisseur markdown\" style=\"width:32px!important;height:32px!important;border-radius:50%!important;background:#000!important;color:#fff!important;border:1px solid rgba(255,255,255,.35)!important;box-shadow:0 3px 10px rgba(0,0,0,.4),inset 0 0 0 2px #000,inset 0 0 0 3px rgba(255,255,255,.22)!important;display:flex!important;align-items:center!important;justify-content:center!important;font:italic 700 17px Georgia,'Times New Roman',serif!important;letter-spacing:-.5px!important;line-height:1!important;cursor:pointer;user-select:none;flex:none;padding:0!important;box-sizing:border-box!important\">M</div>\n<span style=\"font-size:13px;color:var(--text-secondary)\">Convertir des fichiers en markdown compact</span></div>\n<div id=\"panel\" style=\"display:none;margin-top:10px;border:0.5px solid var(--border-strong);border-radius:12px;padding:14px\">\n<div style=\"display:flex;justify-content:space-between;align-items:center;margin-bottom:10px\"><strong style=\"font-size:14px\">Convertisseur markdown</strong><button id=\"clr\" class=\"x\" style=\"font-size:12px\"><i class=\"ti ti-trash\" aria-hidden=\"true\"></i> Vider le cache</button></div>\n<div id=\"dz\">Glisse tes fichiers ici ou clique<br><span style=\"font-size:11px;color:var(--text-muted)\">PDF, DOCX, XLSX, CSV, HTML, TXT, MD</span><input id=\"fi\" type=\"file\" multiple accept=\".pdf,.docx,.xlsx,.xls,.csv,.html,.htm,.txt,.md\" style=\"display:none\"></div>\n<div id=\"list\" style=\"margin:8px 0\"></div>\n<div id=\"tot\" style=\"font-size:14px;font-weight:500;margin-bottom:6px\"></div>\n<label class=\"opt\"><input type=\"checkbox\" id=\"toc\" checked>PDF : retirer les pages de sommaire</label>\n<label class=\"opt\"><input type=\"checkbox\" id=\"ann\">PDF : retirer les annexes et ce qui suit</label>\n<label class=\"opt\"><input type=\"checkbox\" id=\"prev\" checked>Tableurs : aperçu de 30 lignes</label>\n<label class=\"opt\">Taille max par message<input type=\"number\" id=\"lim\" value=\"40000\" min=\"5000\" step=\"5000\" style=\"width:84px\">caractères</label>\n<textarea id=\"q\" rows=\"3\" placeholder=\"Ta question sur ces fichiers\" style=\"width:100%;margin:10px 0;box-sizing:border-box\"></textarea>\n<div style=\"display:flex;gap:8px;flex-wrap:wrap\"><button id=\"send\">Envoyer au chat ↗</button><button id=\"copy\">Copier le markdown</button></div>\n<p id=\"st\" style=\"font-size:12.5px;color:var(--text-secondary);margin:8px 0 0\"></p>\n<p id=\"err\" style=\"font-size:12.5px;color:var(--text-danger);margin:4px 0 0\"></p>\n</div>\n";
const LIBS={
pdf:'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
mammoth:'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js',
xlsx:'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
turndown:'https://cdnjs.cloudflare.com/ajax/libs/turndown/7.1.2/turndown.min.js'};
const loaded={};
function need(k){
if(!loaded[k])loaded[k]=new Promise((ok,ko)=>{const s=document.createElement('script');s.src=LIBS[k];s.onload=ok;
s.onerror=()=>{delete loaded[k];ko(new Error('Bibliotheque '+k+' non chargee (cdnjs inaccessible).'))};document.head.appendChild(s)});
return loaded[k]}
const R=[];const $=id=>document.getElementById(id);
let pending=null,idx=0;
const tk=s=>Math.round(s.length/3.5),fr=n=>n.toLocaleString('fr-FR');
const clean=s=>s.replace(/\f/g,'').replace(/[ \t]+\n/g,'\n').replace(/\n{3,}/g,'\n\n').trim();
$('fab').onclick=()=>{const p=$('panel');p.style.display=p.style.display==='block'?'none':'block'};
$('fab').onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();$('fab').click()}};
let td=null;
function T(){if(td)return td;td=new TurndownService({headingStyle:'atx',bulletListMarker:'-'});
td.addRule('tbl',{filter:'table',replacement:(c,n)=>{const rows=[...n.rows].map(r=>'| '+[...r.cells].map(x=>x.textContent.trim().replace(/\|/g,'/').replace(/\s+/g,' ')).join(' | ')+' |');if(rows.length>1)rows.splice(1,0,'|'+' --- |'.repeat(n.rows[0].cells.length));return '\n\n'+rows.join('\n')+'\n\n'}});return td}
function line(arr){arr=arr.filter(i=>i.str!=='').map(i=>({s:i.str,x:i.transform[4],e:i.transform[4]+i.width}));if(!arr.length)return '';
const one=arr.filter(i=>i.s.trim().length<=1).length;
if(arr.length>=6&&one/arr.length>0.7){const g=arr.slice(1).map((i,k)=>i.x-arr[k].e),m=g.slice().sort((a,b)=>a-b)[g.length>>1]||0;
return arr.map((i,k)=>(k&&g[k-1]>Math.max(m*1.8,m+1.5)?' ':'')+i.s.trim()).join('')}
return arr.map(i=>i.s).join(' ').replace(/\s+/g,' ').trim()}
async function pdf(buf){
await need('pdf');
pdfjsLib.GlobalWorkerOptions.workerSrc='https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const d=await pdfjsLib.getDocument({data:buf}).promise;let pages=[];
for(let p=1;p<=d.numPages;p++){const c=await (await d.getPage(p)).getTextContent();const L={};
c.items.forEach(i=>{const y=Math.round(i.transform[5]);(L[y]=L[y]||[]).push(i)});
pages.push(Object.keys(L).map(Number).sort((a,b)=>b-a).map(y=>line(L[y].sort((a,b)=>a.transform[4]-b.transform[4]))).filter(Boolean))}
const raw=pages.flat().join('\n');
if(raw.length/d.numPages<20)throw new Error('PDF scanné : pas de texte. Utilise le skill md-first (OCR).');
pages=pages.map(pg=>pg.map(l=>l.replace(/(\s?\.){4,}/g,' … ').replace(/\s{2,}/g,' ').trim()));
const toc=pg=>pg.filter(l=>l.includes('…')).length>=Math.max(4,pg.length*0.4);
if($('ann').checked){const k=pages.findIndex(pg=>!toc(pg)&&pg.slice(0,2).some(l=>/\bANNEXES?\b/i.test(l)));if(k>0)pages=pages.slice(0,k)}
if($('toc').checked)pages=pages.filter(pg=>!toc(pg));
const N=pages.length,norm=l=>l.replace(/\d+/g,'#'),cnt={};
pages.forEach(pg=>new Set(pg.map(norm)).forEach(k=>cnt[k]=(cnt[k]||0)+1));
pages=pages.map(pg=>pg.filter(l=>!(N>=3&&cnt[norm(l)]>=N*0.5)&&!/^(page\s*)?\d+(\s*\/\s*\d+)?$/i.test(l)));
for(let n=8;n>=1;n--){const c2={};pages.forEach(pg=>{const w=(pg[0]||'').split(' ');if(w.length>=n){const k=w.slice(0,n).join(' ');c2[k]=(c2[k]||0)+1}});
const best=Object.keys(c2).find(k=>c2[k]>=Math.max(3,N*0.5));
if(best){pages=pages.map(pg=>pg[0]&&pg[0].startsWith(best)?[pg[0].slice(best.length).trim(),...pg.slice(1)].filter(Boolean):pg);break}}
return {md:pages.map(pg=>pg.join('\n')).join('\n\n'),raw}}
async function conv(f){const n=f.name.toLowerCase();
if(n.endsWith('.pdf'))return pdf(await f.arrayBuffer());
let t;
if(n.endsWith('.docx')){await need('mammoth');await need('turndown');const h=await mammoth.convertToHtml({arrayBuffer:await f.arrayBuffer()});t=T().turndown(h.value)}
else if(/\.xlsx?$/.test(n)){await need('xlsx');const w=XLSX.read(await f.arrayBuffer(),{type:'array'});
t=w.SheetNames.map(s=>{let rows=XLSX.utils.sheet_to_csv(w.Sheets[s]).split('\n').filter(r=>r.replace(/,/g,'').trim());const tot=rows.length;
if($('prev').checked&&tot>31)rows=rows.slice(0,31);return '## Feuille '+s+' ('+(tot-1)+' lignes'+(rows.length<tot?', aperçu 30':'')+')\n'+rows.join('\n')}).join('\n\n')}
else{t=await f.text();if(/\.html?$/.test(n)){await need('turndown');const doc=new DOMParser().parseFromString(t,'text/html');doc.querySelectorAll('script,style,nav,footer,aside,header,noscript').forEach(e=>e.remove());t=T().turndown(doc.body)}}
return {md:t,raw:t}}
function reset(){pending=null;idx=0;$('send').textContent='Envoyer au chat ↗'}
function draw(){$('list').innerHTML=R.map((r,i)=>{let s;if(r.err)s=r.err;else if(r.md){const a=tk(r.md),b=tk(r.raw);s='~'+fr(a)+' tokens'+(b>a?' (brut '+fr(b)+', −'+Math.round(100-a*100/b)+' %)':'')}else s='conversion…';
return '<div class="row"><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">'+r.name+'</span><span style="display:flex;align-items:center;gap:2px;white-space:nowrap;color:'+(r.err?'var(--text-danger)':'var(--text-secondary)')+'">'+s+'<button class="x" data-i="'+i+'" aria-label="Retirer '+r.name+'"><i class="ti ti-x" aria-hidden="true"></i></button></span></div>'}).join('');
const ok=R.filter(r=>r.md);$('tot').textContent=ok.length?'Total prêt à envoyer : ~'+fr(tk(ok.map(r=>r.md).join('')))+' tokens':''}
async function run(r){try{const o=await conv(r.file);r.md=clean(o.md);r.raw=o.raw;r.err=null}catch(e){r.err=String(e.message||e)}draw()}
async function add(files){$('err').textContent='';reset();
for(const f of files){if(R.some(r=>r.name===f.name&&r.size===f.size)){$('st').textContent='Déjà ajouté : '+f.name;continue}
const r={name:f.name,size:f.size,file:f};R.push(r);draw();await run(r)}}
async function redo(){reset();for(const r of R){r.md=null;r.err=null}draw();for(const r of R)await run(r)}
$('list').onclick=e=>{const b=e.target.closest('[data-i]');if(!b)return;R.splice(+b.dataset.i,1);reset();draw()};
$('clr').onclick=()=>{R.length=0;reset();$('st').textContent='Cache vidé.';$('err').textContent='';draw()};
['toc','ann','prev'].forEach(id=>$(id).onchange=redo);
function build(){const ok=R.filter(r=>r.md);if(!ok.length){$('err').textContent='Ajoute au moins un fichier converti.';return null}
const q=$('q').value.trim();return (q?q+'\n\n':'')+ok.map(r=>'<fichier nom="'+r.name+'">\n'+r.md+'\n</fichier>').join('\n\n')}
function split(m){const lim=Math.max(5000,+$('lim').value||40000),out=[];let i=0;
while(i<m.length){let e=Math.min(i+lim,m.length);if(e<m.length){const k=m.lastIndexOf('\n',e);if(k>i+lim*0.5)e=k}out.push(m.slice(i,e));i=e}return out}
$('lim').onchange=reset;$('q').oninput=reset;
$('dz').onclick=()=>$('fi').click();
$('fi').onchange=e=>{add([...e.target.files]);e.target.value=''};
$('dz').ondragover=e=>{e.preventDefault();$('dz').classList.add('on')};
$('dz').ondragleave=()=>$('dz').classList.remove('on');
$('dz').ondrop=e=>{e.preventDefault();$('dz').classList.remove('on');add([...e.dataTransfer.files])};
$('send').onclick=()=>{$('err').textContent='';
if(!pending){const m=build();if(!m)return;pending=split(m);idx=0}
const n=pending.length;let txt=pending[idx];
if(n>1)txt='[Partie '+(idx+1)+'/'+n+(idx<n-1?' : réponds seulement "reçu" jusqu\'à la dernière partie.':' : dernière partie, tu peux répondre à la question de la première partie.')+']\n\n'+txt;
try{if(typeof sendPrompt!=='function')throw new Error('sendPrompt indisponible dans cette fenêtre.');
sendPrompt(txt);$('st').textContent='Envoyé'+(n>1?' (partie '+(idx+1)+'/'+n+')':'')+' : '+fr(txt.length)+' caractères.';
idx++;if(idx>=n)reset();else $('send').textContent='Envoyer la partie '+(idx+1)+'/'+n+' ↗'}
catch(e){$('err').textContent='Échec de l\'envoi : '+(e.message||e)}};
$('copy').onclick=async()=>{const m=build();if(!m)return;try{await navigator.clipboard.writeText(m);$('err').textContent='';$('copy').textContent='Copié'}catch(e){$('err').textContent='Copie bloquée ici : utilise Envoyer au chat.'}};
})();
