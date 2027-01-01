'use strict'
const br=document.documentElement.lang==='pt-BR',locale=br?'pt-BR':'en'
const messages=br?window.altBR:{}
const tr=key=>messages[key]??key
const $=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)]
const el=(t,p={},...c)=>{const e=document.createElement(t);for(const k in p)k==='class'?e.className=p[k]:k in e&&k!=='list'?e[k]=p[k]:e.setAttribute(k,p[k]);e.append(...c.filter(x=>x!=null));return e}
const plural=(n,s,p=s+'s')=>n.toLocaleString(locale)+' '+(n===1?s:p)
const MEM='altonce.v1'+(br?'.pt-BR':'');let mem={};try{mem=JSON.parse(localStorage.getItem(MEM)||'{}')}catch{}
const keep=()=>{try{localStorage.setItem(MEM,JSON.stringify(mem))}catch{}}
const S={files:[],pics:[],i:0,skipped:new Set,done:0}
const say=t=>{$('#live').textContent='';setTimeout(()=>$('#live').textContent=t,40)}
const MIME={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',bmp:'image/bmp',svg:'image/svg+xml',webp:'image/webp'}
const ext=n=>n.split('.').pop().toLowerCase()

/* ---------- reading ---------- */
const unzip=b=>new Promise((ok,no)=>fflate.unzip(b,(e,z)=>e?no(e):ok(z)))
const zip=(o,level)=>new Promise((ok,no)=>fflate.zip(o,{level},(e,z)=>e?no(e):ok(z)))
async function walk(entry,path,out){if(entry.isFile){const f=await new Promise((a,b)=>entry.file(a,b));out.push([path+f.name,f])}else if(entry.isDirectory){const r=entry.createReader();for(;;){const l=await new Promise((a,b)=>r.readEntries(a,b));if(!l.length)break;for(const x of l)await walk(x,path+entry.name+'/',out)}}}
const office=n=>/\.(pptx|docx)$/i.test(n)&&!/(^|\/)(~\$|\.|__MACOSX)/.test(n)
function wordPics(m){const out=[],dec=new TextDecoder();for(const part of m.keys()){if(!/^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/.test(part))continue
 const x=dec.decode(m.get(part)),f=part.split('/').pop(),rx=m.get('word/_rels/'+f+'.rels'),rel={};for(const t of (rx?dec.decode(rx):'').match(/<Relationship\s[^>]*>/g)||[]){const g=n=>(t.match(new RegExp('\\s'+n+'="([^"]*)"'))||[])[1];if(g('TargetMode')!=='External')rel[g('Id')]=(g('Target')||'').startsWith('/')?g('Target').slice(1):'word/'+g('Target')}
 let n=0;const r=/<wp:docPr[\s>]/g;let a;while(a=r.exec(x)){n++;const end=x.indexOf('</w:drawing>',a.index),seg=x.slice(a.index,end<0?a.index+4000:end),id=(seg.match(/r:embed="([^"]+)"/)||seg.match(/r:id="([^"]+)"/)||[])[1],media=rel[id];if(media&&m.has(media)){const crop=(seg.match(/<a:srcRect\s[^>]*>/)||[''])[0].replace(/\s*\/?>$/,'');out.push({where:part+'#image'+n,media,key:AltPptx.hash(m.get(media))+(crop.length>11?'c'+AltPptx.hash(crop).slice(0,8):''),near:AltPptx.textOf(x.slice(end,end+6000).replace(/<(\/?)w:(p|t)([\s>])/g,'<$1a:$2$3').replace(/<\/w:(p|t)>/g,'</a:$1>')).slice(0,200)})}}}return out}
const pretty=n=>n.split('/').pop().replace(/\.\w+$/,'').replace(/[_-]+/g,' ').replace(/\s+/g,' ').trim()
async function load(list){
 list=list.filter(([n])=>office(n)||/\.zip$/i.test(n));if(!list.length){$('#dropmsg').textContent=tr('No .pptx or .docx files found there. Older .ppt and .doc files need to be saved as .pptx or .docx first.');return}
 document.body.classList.add('busy');const bar=$('#dropmsg');const q=[...list];let n=0
 while(q.length){const[name,f]=q.shift();bar.textContent=tr('Reading ')+name.split('/').pop()+' ('+(++n)+')';await new Promise(r=>setTimeout(r))
  try{const b=f instanceof Uint8Array?f:new Uint8Array(await f.arrayBuffer());const z=await unzip(b)
   if(/\.zip$/i.test(name)){for(const k in z)if(office(k))q.push([k,z[k]]);continue}
   const m=new Map(Object.entries(z)),type=ext(name),d={name,type,m};
   if(type==='pptx'){if(!m.has('ppt/presentation.xml'))throw 0;d.a=AltPptx.analyse(m,locale);d.signed=[...m.keys()].some(k=>/^_xmlsignatures\//.test(k))}
   else{if(!m.has('word/document.xml'))throw 0;d.w=Docx.analisar(m);d.signed=d.w.some(a=>a.regra==='assinatura');const need=new Set(d.w.filter(a=>a.regra==='alt').map(a=>a.onde));d.wp=wordPics(m);d.wp.forEach(p=>p.need=need.has(p.where))}
   S.files.push(d)}catch{S.files.push({name,bad:true})}}
 document.body.classList.remove('busy');bar.textContent='';collect();start()}
function collect(){const g=new Map,good=new Map;for(const d of S.files){if(d.bad||d.signed)continue
  if(d.a)for(const p of d.a.alts){if(p.state==='ok'){good.set(p.key,p.text);continue}add(p.key,d,p.media,'Slide '+p.slide,p.title||p.near,p.near,p.suggest,p.kind)}
  else for(const p of d.wp)if(p.need)add(p.key,d,p.media,tr('Word document'),p.near,p.near,'','picture')}
 function add(key,d,media,at,title,near,suggest,kind){let p=g.get(key);if(!p)g.set(key,p={key,d,media,kind,uses:[],suggest:'',near});p.uses.push({file:d.name,at,title});if(suggest&&!p.suggest)p.suggest=suggest}
 for(const p of g.values())if(good.has(p.key)&&!p.suggest){p.suggest=good.get(p.key);p.reused=true}
 S.pics=[...g.values()].sort((a,b)=>b.uses.length-a.uses.length)}

/* ---------- workspace ---------- */
function start(){document.body.classList.add('working');$('#work').hidden=false;$('#intro').hidden=true
 const gaps=S.pics.reduce((a,p)=>a+p.uses.length,0),ok=S.files.filter(f=>!f.bad&&!f.signed),remembered=S.pics.filter(p=>mem[p.key]).length
 $('#sum').replaceChildren(...(gaps?[el('b',{},gaps.toLocaleString(locale)),' '+(gaps===1?tr('picture has'):tr('pictures have'))+tr(' no useful description in ')+plural(ok.length,tr('file'))+'. ',el('b',{},S.pics.length.toLocaleString(locale)),' '+(S.pics.length===1?tr('is'):tr('are'))+(br&&S.pics.length===1?' distinta.':tr(' different.'))+(remembered?tr(' You already described ')+remembered+tr(' of them in this browser.'):'')]:[tr('Every picture in ')+plural(ok.length,tr('file'))+tr(' already has a description.')]))
 const bad=S.files.filter(f=>f.bad||f.signed);$('#bad').hidden=!bad.length;$('#bad').textContent=bad.length?tr('Left untouched: ')+bad.map(f=>f.name.split('/').pop()+(f.signed?tr(' (digitally signed)'):tr(' (could not be read, or password protected)'))).join(', '):''
 S.i=S.pics.findIndex(p=>!mem[p.key]);if(S.i<0)S.i=0
 titles();tables();tab(S.pics.length?'pics':'titles');$('#work h2').focus()}
const TABS=['pics','titles','tables','save']
function tab(t){S.tab=t;for(const k of TABS){$('#p-'+k).hidden=k!==t;const b=$('#t-'+k);b.setAttribute('aria-current',k===t?'step':'false')}if(t==='pics')card();if(t==='save')finish();counts()}
function counts(){const left=S.pics.filter(p=>!mem[p.key]).length;$('#t-pics span').textContent=left?left+(br&&left===1?' pendente':tr(' left')):tr('done');const tt=$$('#p-titles input[type=text]');const e=tt.filter(i=>!i.value.trim()).length;$('#t-titles span').textContent=tt.length?(S.titlesOk?tt.length-e+tr(' ready'):tt.length+tr(' to check')):tr('none missing');const c=$$('#p-tables input');$('#t-tables span').textContent=c.length?c.filter(i=>i.checked).length+tr(' of ')+c.length:tr('none')}
let url
function card(){const p=S.pics[S.i],box=$('#card');if(!p){box.replaceChildren(el('p',{class:'quiet'},tr('Nothing to describe here.')));return}
 const a=mem[p.key],img=$('#pic');if(url)URL.revokeObjectURL(url);url=null
 const t=p.media&&MIME[ext(p.media)];img.hidden=!t;$('#nopic').hidden=!!t;if(t){url=URL.createObjectURL(new Blob([p.d.m.get(p.media)],{type:t}));img.src=url;img.alt=tr('Picture ')+(S.i+1)+tr(', waiting for your description')}else $('#nopic').textContent=p.kind==='chart'?tr('A chart. Open slide ')+(p.uses[0].at.replace('Slide ',''))+tr(' of ')+p.uses[0].file.split('/').pop()+tr(' to see it.'):tr('This format cannot be shown in a browser. Find it at ')+p.uses[0].at+tr(' of ')+p.uses[0].file.split('/').pop()+'.'
 $('#n').textContent=(S.i+1)+tr(' of ')+S.pics.length;$('#uses').textContent=p.uses.length===1?tr('Used once'):tr('Used ')+p.uses.length+tr(' times. One answer fills them all.')
 const seen=new Set;$('#where').replaceChildren(...p.uses.slice(0,200).map(u=>el('li',{},el('b',{},u.file.split('/').pop()+', '+u.at),u.title?' '+u.title.slice(0,110):'')))
 $('#alt').value=a?.text||p.suggest||'';$('#hint').textContent=a?(a.deco?tr('Marked as decorative.'):tr('Saved.')):p.reused?tr('This wording is already used for the same picture in one of your files. Keep it or edit it.'):p.suggest?tr('The file had this automatic text. Check it before saving.'):tr('Say what a student would miss without the picture. One or two sentences is usually enough.')
 $('#deco').setAttribute('aria-pressed',!!a?.deco);len();$('#prev').disabled=S.i===0;$('#ai').hidden=!S.ai||!t;progress()}
const len=()=>{const n=$('#alt').value.length;$('#len').textContent=n>250?n+tr(' characters. Long: consider putting the detail in the slide text.'):''}
function progress(){const d=S.pics.filter(p=>mem[p.key]),f=d.reduce((a,p)=>a+p.uses.length,0),all=S.pics.reduce((a,p)=>a+p.uses.length,0);$('#bar i').style.width=(all?100*f/all:100)+'%';$('#prog').textContent=f.toLocaleString(locale)+tr(' of ')+all.toLocaleString(locale)+tr(' places filled')}
function save(v){const p=S.pics[S.i];mem[p.key]=v;keep();say(tr('Saved for ')+plural(p.uses.length,tr('place'))+'.');next()}
function next(){const k=S.pics.findIndex((p,j)=>j>S.i&&!mem[p.key]);if(k>=0)S.i=k;else if(S.pics.some(p=>!mem[p.key])&&S.i<S.pics.length-1)S.i++;else{counts();tab('titles');$('#p-titles h3').focus();return}card();counts();$('#alt').focus();$('#alt').select()}
function titles(){const w=$('#titles');w.replaceChildren();let any=false;S.files.forEach((d,fi)=>{if(d.bad||d.signed)return;const rows=[]
  const need=d.a?d.a.docTitle!==null:d.w.some(a=>a.regra==='titulo');if(need)rows.push([tr('File title'),'doc',(d.a&&d.a.docTitle)||pretty(d.name)])
  if(d.a)for(const t of d.a.titles)rows.push(['Slide '+t.slide,t.slide,t.suggest])
  if(!rows.length)return;any=true;w.append(el('fieldset',{},el('legend',{},d.name.split('/').pop()),...rows.map(([l,k,v])=>{const id='t'+fi+'-'+k,i=el('input',{type:'text',id,value:v,maxLength:200});i.dataset.f=fi;i.dataset.k=k;i.oninput=counts;return el('div',{class:'row'},el('label',{htmlFor:id},l),i)})))})
 $('#notitles').hidden=any;$('#titlesok').hidden=!any}
function tables(){const w=$('#tables');w.replaceChildren();let n=0;S.files.forEach((d,fi)=>{if(d.bad||d.signed)return;const l=d.a?d.a.tables.map(t=>['Slide '+t.slide,t.slide+':'+t.idx,t.preview]):d.w.filter(a=>a.regra==='cabecalho').map((a,i)=>[tr('Table ')+(i+1),a.onde,wordRow(d,a.onde)]);if(!l.length)return;n+=l.length;w.append(el('fieldset',{},el('legend',{},d.name.split('/').pop()),...l.map(([a,k,p])=>{const i=el('input',{type:'checkbox'});i.dataset.f=fi;i.dataset.k=k;i.onchange=counts;return el('label',{class:'check'},i,el('span',{},el('b',{},a),' ',p||tr('(first row is empty)')))})))});$('#notables').hidden=!!n;$('#alltables').hidden=!n}
function wordRow(d,where){const[part,id]=where.split('#'),x=AltPptx.str(d.m,part),n=+id.replace('table','');let k=0,r=/<w:tbl>/g,a;while(a=r.exec(x))if(++k===n){const e=x.indexOf('</w:tr>',a.index);return AltPptx.textOf(x.slice(a.index,e).replace(/<(\/?)w:(p|t)([\s>])/g,'<$1a:$2$3')).slice(0,120)}return''}

/* ---------- output ---------- */
function answers(fi){const d=S.files[fi];if(d.a){const a={locale,alts:mem,titles:{},tables:{}};if(S.titlesOk)$$('#titles input').forEach(i=>{if(+i.dataset.f===fi&&i.value.trim())i.dataset.k==='doc'?a.docTitle=i.value:a.titles[i.dataset.k]=i.value});$$('#tables input').forEach(i=>{if(+i.dataset.f===fi&&i.checked)a.tables[i.dataset.k]=true});return a}
 const a={};d.wp.forEach(p=>{const v=mem[p.key];if(p.need&&v)a[p.where]=v.deco?{deco:true}:v.text});if(S.titlesOk)$$('#titles input').forEach(i=>{if(+i.dataset.f===fi&&i.value.trim())a['docProps/core.xml#title']=i.value});$$('#tables input').forEach(i=>{if(+i.dataset.f===fi&&i.checked)a[i.dataset.k]=true});return a}
function build(fi){const d=S.files[fi],a=answers(fi);if(d.a){const r=AltPptx.fix(d.m,a),z=AltPptx.analyse(r.files);return{files:r.files,log:r.log.map(l=>[l.slide?'Slide '+l.slide:tr('File'),tr(l.what),l.text||'']),left:[...z.alts.filter(x=>x.state!=='ok').map(x=>['Slide '+x.slide,tr('picture still without a description')]),...z.titles.map(x=>['Slide '+x.slide,tr('no title')]),...z.tables.map(x=>['Slide '+x.slide,tr('table: header row not confirmed')]),...z.repeated.map(x=>['Slides '+x.slides.join(', '),tr('same title: ')+x.title])]}}
 const f=Docx.consertar(d.m,a),z=Docx.analisar(f),W={alt:tr('picture still without a description'),titulo:tr('no file title'),cabecalho:tr('table: header row not confirmed'),titulos:tr('no heading styles found'),salto:tr('heading level skipped'),lista:tr('looks like a list typed with dashes'),link:tr('link text does not say where it goes'),idioma:tr('no default language'),xml:tr('part could not be read')}
 return{files:f,log:Object.keys(a).filter(k=>!z.some(x=>x.onde===k)).map(k=>[tr('Document'),/image/.test(k)?tr('description'):/title/.test(k)?tr('file title'):tr('table header'),typeof a[k]==='string'?a[k]:'']),left:z.filter(x=>W[x.regra]).map(x=>[tr('Document'),W[x.regra]])}}
const h=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))
function report(res){return'<!doctype html><html '+tr('lang="en"')+'><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>'+tr('Accessibility changes')+'</title><style>body{font:17px/1.5 system-ui;max-width:900px;margin:2em auto;padding:0 1em;color:#12261f}table{border-collapse:collapse;width:100%}td,th{border-bottom:1px solid #b8c8c0;padding:.4em;text-align:left;vertical-align:top}</style><h1>'+tr('Accessibility changes')+'</h1><p>'+tr('Made with Alt Once on ')+''+new Date().toLocaleDateString(locale,{dateStyle:'long'})+tr('. This is a list of changes, not a certificate of conformance. Not checked: colour contrast, reading order, captions, links and lists inside slides.</p>')+res.map(r=>'<h2>'+h(r.name)+'</h2>'+(r.log.length?tr('<h3>Changed</h3><table><tr><th>Where</th><th>What</th><th>Text</th></tr>')+r.log.map(l=>'<tr>'+l.map(c=>'<td>'+h(c)+'</td>').join('')+'</tr>').join('')+'</table>':tr('<p>No changes.</p>'))+(r.left.length?tr('<h3>Still to do by hand</h3><ul>')+r.left.map(l=>'<li>'+h(l[0])+': '+h(l[1])+'</li>').join('')+'</ul>':'')).join('')+'</html>'}
function finish(){let c=0,l=0,f=0;S.out=[];S.files.forEach((d,i)=>{if(d.bad||d.signed)return;try{const r=build(i);r.name=d.name;S.out.push(r);c+=r.log.length;l+=r.left.length;if(r.log.length)f++}catch{S.out.push({name:d.name,log:[],left:[[tr('File'),tr('could not be changed, kept as it was')]],files:d.m})}})
 $('#result').replaceChildren(el('b',{},plural(c,tr('fix'),tr('fixes'))),tr(' ready in ')+plural(f,tr('file'))+'. ',l?plural(l,tr('item'))+tr(' left for you, listed in the report.'):tr('Nothing left on our checklist.'));$('#get').disabled=!c}
function give(b,name,type){const u=URL.createObjectURL(new Blob([b],{type})),a=el('a',{href:u,download:name});document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),6e4)}
const TYPE={pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}
async function download(){const b=$('#get');b.disabled=true;const was=b.textContent;b.textContent=tr('Packing…');try{const o={};for(const r of S.out.filter(r=>r.log.length)){let n=r.name.replace(/^\/+/,''),k=2;while(o[n])n=r.name.replace(/(\.\w+)$/,' ('+k+++')$1');const e={};const ct='[Content_Types].xml';if(r.files.has(ct))e[ct]=r.files.get(ct);for(const[a,v]of r.files)e[a]=v;o[n]=[await zip(e,6),{level:0}];await new Promise(r=>setTimeout(r))}
  const names=Object.keys(o);o[tr('accessibility-changes.html')]=new TextEncoder().encode(report(S.out));if(names.length===1&&!S.zipAlways){give(o[names[0]][0],names[0].split('/').pop(),TYPE[ext(names[0])]);give(o[tr('accessibility-changes.html')],tr('accessibility-changes.html'),'text/html')}else give(await zip(o,1),'alt-once.zip','application/zip');say(tr('Download ready.'))}catch(e){$('#result').textContent=tr('The files could not be packed: ')+e.message}finally{b.disabled=false;b.textContent=was}}

/* ---------- on-device AI (Chrome's built-in model) ---------- */
const AIOPT={expectedInputs:[{type:'image'},{type:'text',languages:[br?'pt':'en']}],expectedOutputs:[{type:'text',languages:[br?'pt':'en']}]}
;(async()=>{try{if('LanguageModel'in self){const a=await LanguageModel.availability(AIOPT);if(['available','downloadable','downloading'].includes(a)){S.ai=a;if(S.tab==='pics'&&S.pics[S.i])$('#ai').hidden=$('#pic').hidden;if(a!=='available')$('#ai').textContent=tr('Suggest with Chrome AI (downloads a large model once)')}}}catch{}})()
async function suggest(){const b=$('#ai'),p=S.pics[S.i],was=b.textContent;b.disabled=true;b.textContent=tr('Looking at the picture…');try{S.sess??=await LanguageModel.create({...AIOPT,monitor(m){m.addEventListener('downloadprogress',e=>b.textContent=tr('Downloading the model ')+Math.round(e.loaded*100)+'%')}});const s=await S.sess.clone();const r=await s.prompt([{role:'user',content:[{type:'text',value:tr('Write alt text for this picture from a lecture')+(p.uses[0].title?tr(' slide titled "')+p.uses[0].title.slice(0,120)+'"':'')+tr('. One or two plain sentences, under 220 characters. Say only what is visible. Do not start with "Image of". Reply with the alt text only.')},{type:'image',value:new Blob([p.d.m.get(p.media)],{type:MIME[ext(p.media)]})}]}]);s.destroy();if(S.pics[S.i]===p){$('#alt').value=r.trim();len();$('#hint').textContent=tr('Suggested on this computer by Chrome. It can be wrong: check numbers and names before saving.')}}catch{$('#hint').textContent=tr('Chrome could not describe this one. Please write it yourself.')}finally{b.disabled=false;b.textContent=was}}

/* ---------- events ---------- */
const drop=$('#drop');for(const e of['dragenter','dragover'])addEventListener(e,x=>{x.preventDefault();drop.classList.add('over')});addEventListener('dragleave',e=>{if(!e.relatedTarget)drop.classList.remove('over')})
addEventListener('drop',async e=>{e.preventDefault();drop.classList.remove('over');if(!$('#work').hidden)return;const en=[...e.dataTransfer.items].map(i=>i.webkitGetAsEntry?.()).filter(Boolean),fl=[...e.dataTransfer.files],out=[];if(en.length)for(const x of en)await walk(x,'',out);else fl.forEach(f=>out.push([f.name,f]));load(out)})
for(const i of['#files','#folder'])$(i).onchange=e=>load([...e.target.files].map(f=>[f.webkitRelativePath||f.name,f]))
$('#sample').onclick=async()=>{$('#dropmsg').textContent=tr('Loading the sample…');try{const r=await fetch('sample.zip');load([['sample.zip',new Uint8Array(await r.arrayBuffer())]])}catch{$('#dropmsg').textContent=tr('The sample could not be loaded.')}}
$('#form').onsubmit=e=>{e.preventDefault();const t=$('#alt').value.trim();if(!t){$('#hint').textContent=tr('Write a description, mark it as decorative, or skip it.');return}save({text:t})}
$('#alt').onkeydown=e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();$('#form').requestSubmit()}};$('#alt').oninput=len
$('#deco').onclick=()=>save({deco:true});$('#skip').onclick=()=>{const p=S.pics[S.i];delete mem[p.key];keep();if(S.i<S.pics.length-1){S.i++;card();counts();$('#alt').focus()}else{tab('titles');$('#p-titles h3').focus()}};$('#prev').onclick=()=>{S.i--;card();$('#alt').focus()};$('#ai').onclick=suggest
TABS.forEach(t=>$('#t-'+t).onclick=()=>tab(t));$('#titlesok').onclick=()=>{S.titlesOk=true;tab('tables');$('#p-tables h3').focus()};$('#tablesok').onclick=()=>{tab('save');$('#p-save h3').focus()};$('#alltables').onclick=()=>{const c=$$('#tables input'),v=c.some(i=>!i.checked);c.forEach(i=>i.checked=v);counts()}
$('#get').onclick=download;$('#again').onclick=()=>location.reload();$('#forget').onclick=()=>{mem={};keep();$('#forgot').textContent=tr('Cleared.')}
