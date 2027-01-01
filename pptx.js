// Alt Once: PowerPoint engine. Works on a Map (part name -> Uint8Array). Runs in the browser and in Node.
// Edits XML as text, touching only the attributes it must, so everything else in the file stays byte for byte.
(function(root){
const dec=new TextDecoder(),enc=new TextEncoder()
const str=(m,n)=>{const v=m.get(n);return v==null?'':typeof v==='string'?v:dec.decode(v)}
const esc=s=>String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/\s+/g,' ').trim().replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')
const un=s=>s.replace(/&#x([0-9a-f]+);/gi,(_,h)=>String.fromCodePoint(parseInt(h,16))).replace(/&#(\d+);/g,(_,d)=>String.fromCodePoint(+d)).replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&')
function hash(b){if(typeof b==='string')b=enc.encode(b);let a=0xdeadbeef^b.length,c=0x41c6ce57^b.length;for(let i=0;i<b.length;i++){a=Math.imul(a^b[i],2654435761);c=Math.imul(c^b[i],1597334677)}a=Math.imul(a^a>>>16,2246822507)^Math.imul(c^c>>>13,3266489909);c=Math.imul(c^c>>>16,2246822507)^Math.imul(a^a>>>13,3266489909);return (c>>>0).toString(16).padStart(8,'0')+(a>>>0).toString(16).padStart(8,'0')+b.length.toString(36)}
const attr=(tag,n)=>{const m=tag.match(new RegExp('\\s'+n+'\\s*=\\s*(?:"([^"]*)"|\'([^\']*)\')'));return m?un(m[1]??m[2]):null}
function setAttr(tag,n,v){const r=new RegExp('(\\s'+n+'\\s*=\\s*)(?:"[^"]*"|\'[^\']*\')');return r.test(tag)?tag.replace(r,(_,a)=>a+'"'+esc(v)+'"'):tag.replace(/\s*(\/?)>$/,(_,s)=>' '+n+'="'+esc(v)+'"'+s+'>')}
function resolve(part,target){if(target[0]==='/')return target.slice(1);const p=part.split('/');p.pop();for(const s of target.split('/'))s==='..'?p.pop():s!=='.'&&p.push(s);return p.join('/')}
function rels(m,part){const p=part.split('/'),f=p.pop(),o={};for(const t of str(m,[...p,'_rels',f+'.rels'].join('/')).match(/<Relationship\s[^>]*>/g)||[])if(attr(t,'TargetMode')!=='External')o[attr(t,'Id')]=resolve(part,attr(t,'Target')||'');return o}
function slides(m){const r=rels(m,'ppt/presentation.xml'),x=str(m,'ppt/presentation.xml');const l=(x.match(/<p:sldId\s[^>]*>/g)||[]).map(t=>r[attr(t,'r:id')]).filter(n=>n&&m.has(n));return l}
// Text that looks like a description but is not one.
const JUNK=/^(picture|image|imagem|figura|grafik|bild|photo|foto|graphic|chart|diagram|content placeholder|google shape|shape|logo|icon|screenshot|screen shot|img|dsc)?[\s_\-;:.#]*[\d\s_\-;:.a-z]{0,6}$/i,FILE=/\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)\s*$/i,AUTO=/(description automatically generated|descri[cç][aã]o gerada automaticamente|ai-generated content may be incorrect|automatisch generierte|descripci[oó]n generada autom[aá]ticamente)[^.]*\.?/i
function judge(d){if(d==null||!d.trim())return 'empty';d=d.trim();if(AUTO.test(d))return 'auto';if(FILE.test(d)||/^https?:\S+$/i.test(d)||/^(picture|image|img|dsc|imagem|figura|foto|photo|screenshot)[\s_\-]*\d*$/i.test(d)||d.length<3&&JUNK.test(d))return 'junk';return 'ok'}
const clean=d=>d.replace(AUTO,'').replace(/^A (picture|screenshot|close-up|diagram|group) (containing|of) /i,(_,a,b)=>/diagram|screenshot/i.test(a)?a[0].toUpperCase()+a.slice(1)+' '+b+' ':'').replace(/[\s,;]+$/,'').trim()
const textOf=x=>(x.match(/<a:p[\s>][\s\S]*?<\/a:p>/g)||[]).map(p=>(p.match(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)||[]).map(t=>un(t.replace(/<[^>]*>/g,''))).join('')).map(s=>s.trim()).filter(Boolean).join(' ')
const OBJ=/<p:graphicFrame[\s>][\s\S]*?<\/p:graphicFrame>|<p:pic[\s>][\s\S]*?<\/p:pic>/g,SP=/<p:sp[\s>][\s\S]*?<\/p:sp>/g,CNV=/<p:cNvPr\s[^>]*?(\/>|>[\s\S]*?<\/p:cNvPr>)/
const isTitle=sp=>/<p:ph\s[^>]*type\s*=\s*["'](title|ctrTitle)["']/.test(sp)
const head=c=>c.match(/^<p:cNvPr\s[^>]*>/)[0]
const deco=c=>/decorative[^>]*\bval\s*=\s*["'](1|true)["']/.test(c)
function objKey(m,r,o){
 if(o.startsWith('<p:pic')){if(/<a:(videoFile|audioFile)\b/.test(o))return null;const id=attr((o.match(/<a:blip\s[^>]*>/)||[''])[0],'r:embed'),part=r[id];if(!part||!m.has(part))return null;const crop=(o.match(/<a:srcRect\s[^>]*>/)||[''])[0].replace(/\s*\/?>$/,'');return{kind:'picture',media:part,key:hash(m.get(part))+(crop.length>11?'c'+hash(crop).slice(0,8):'')}}
 const ids=[...o.matchAll(/r:(?:id|dm|embed)\s*=\s*["']([^"']+)["']/g)].map(x=>r[x[1]]).filter(p=>p&&m.has(p));if(/<a:tbl[\s>]/.test(o))return{kind:'table'}
 const kind=/drawingml\/2006\/chart|chartex/.test(o)?'chart':/drawingml\/2006\/diagram/.test(o)?'smartart':'object';const img=ids.find(p=>/media\//.test(p));return ids.length?{kind,media:img||null,key:hash(m.get(ids[0]))}:null}
function chartText(m,part){const x=str(m,part);return (x.match(/<c:title>[\s\S]*?<\/c:title>/)?textOf(x.match(/<c:title>[\s\S]*?<\/c:title>/)[0]):'')}
function analyse(m,locale='en'){
 const out={slides:0,alts:[],titles:[],tables:[],order:[],docTitle:null,good:0,decorative:0},seen=Object.create(null)
 slides(m).forEach((part,i)=>{out.slides++;const x=str(m,part),r=rels(m,part),n=i+1
  const sps=x.match(SP)||[],t=sps.filter(isTitle).map(textOf).find(Boolean)||''
  const boxes=sps.filter(s=>!isTitle(s)&&!/type="(sldNum|ftr|dt)"/.test(s)).map(s=>({t:textOf(s),y:+((s.match(/<a:off\s[^>]*y="(-?\d+)"/)||[])[1]??1e9),b:/type="(subTitle|body)"/.test(s)})).filter(b=>b.t).sort((a,b)=>a.y-b.y)
  if(!t){const c=boxes.find(b=>b.t.length<=90)||boxes[0];out.titles.push({slide:n,part,suggest:c?(c.t.length>90?c.t.slice(0,87).replace(/\s+\S*$/,'')+'…':c.t):'',hasPictures:/<p:pic[\s>]/.test(x)})}
  else{(seen[t]=seen[t]||[]).push(n)}
  let k=0;for(const o of x.match(OBJ)||[]){const idx=k++,c=(o.match(CNV)||[])[0];if(!c)continue;const info=objKey(m,r,o);if(!info)continue
   if(info.kind==='table'){const p=(o.match(/<a:tblPr[^>]*>/)||[''])[0];if(attr(p,'firstRow')!=='1'&&attr(p,'firstRow')!=='true')out.tables.push({slide:n,part,idx,preview:textOf((o.match(/<a:tr[\s>][\s\S]*?<\/a:tr>/)||[''])[0]).slice(0,120)});continue}
   if(deco(c)){out.decorative++;continue}
   const d=attr(head(c),'descr'),j=judge(d);if(j==='ok'){out.good++;out.alts.push({...info,slide:n,part,idx,state:'ok',text:d.trim()});continue}
   const ct=info.kind==='chart'?chartText(m,r[(o.match(/r:id="([^"]+)"/)||[])[1]]):''
   out.alts.push({...info,slide:n,part,idx,state:j,suggest:j==='auto'?clean(d):ct?(locale==='pt-BR'?'Gráfico: ':'Chart: ')+ct:'',title:t,near:boxes.map(b=>b.t).join(' · ').slice(0,240)})}
 })
 const core=str(m,'docProps/core.xml'),dt=(core.match(/<dc:title>([^<]*)<\/dc:title>/)||[])[1];if(!dt||!dt.trim()||/^(powerpoint presentation|apresentação do powerpoint|slide 1|presentation\d*)$/i.test(un(dt).trim())){const s1=slides(m)[0];out.docTitle=s1?((str(m,s1).match(SP)||[]).filter(isTitle).map(textOf).find(Boolean)||''):''}
 out.repeated=Object.entries(seen).filter(e=>e[1].length>1).map(([t,s])=>({title:t,slides:s}))
 return out}
const DECO='<a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext>'
function describe(obj,a){return obj.replace(CNV,c=>{let h=head(c),rest=c.slice(h.length);h=setAttr(h,'descr',a.deco?'':a.text)
 if(!a.deco)return h+rest
 if(/decorative[^>]*val="0"/.test(rest))return h+rest.replace(/(decorative[^>]*val=)"0"/,'$1"1"')
 if(h.endsWith('/>'))return h.replace(/\s*\/>$/,'>')+'<a:extLst>'+DECO+'</a:extLst></p:cNvPr>'
 if(/<a:extLst>/.test(rest))return h+rest.replace('</a:extLst>',()=>DECO+'</a:extLst>')
 return h+rest.replace('</p:cNvPr>',()=>'<a:extLst>'+DECO+'</a:extLst></p:cNvPr>')})}
function hiddenTitle(x,text,w,locale){
 const br=locale==='pt-BR'
 const H=457200,id=Math.max(1,...[...x.matchAll(/<p:cNvPr\s[^>]*?\bid\s*=\s*["'](\d+)["']/g)].map(a=>+a[1]))+1
 const sp=(ph,i)=>'<p:sp><p:nvSpPr><p:cNvPr id="'+i+'" name="'+(br?'Título ':'Title ')+i+'"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>'+ph+'</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="'+-(H+91440)+'"/><a:ext cx="'+w+'" cy="'+H+'"/></a:xfrm></p:spPr><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr '+(br?'lang="pt-BR" ':'')+'sz="1800" dirty="0"/><a:t>'+esc(text)+'</a:t></a:r></a:p></p:txBody></p:sp>'
 const empty=(x.match(SP)||[]).find(s=>isTitle(s)&&!textOf(s)&&!/<(a:fld|a:blipFill|mc:AlternateContent)[\s>]/.test(s))
 if(empty&&!/<p:spPr\s*\/>|<p:spPr>\s*(<a:xfrm[\s\S]*?<\/a:xfrm>)?\s*<\/p:spPr>/.test(empty))return x
 if(empty)return x.replace(empty,()=>sp(empty.match(/<p:ph\s[^>]*?(\/>|>[\s\S]*?<\/p:ph>)/)[0],attr(head((empty.match(CNV)||['<p:cNvPr id="'+id+'">'])[0]),'id')||id))
 let done=false;return x.replace(/<p:grpSpPr\s*\/>|<\/p:grpSpPr>/,t=>done?t:(done=true,t+sp('<p:ph type="title"/>',id)))}
// answers: {alts:{key:{text}|{deco:true}}, titles:{slideNumber:text}, tables:{"slide:idx":true}, docTitle}
function fix(m,ans){
 const out=new Map(m),log=[],w=+((str(m,'ppt/presentation.xml').match(/<p:sldSz\s[^>]*cx="(\d+)"/)||[])[1]||12192000)
 slides(m).forEach((part,i)=>{const r=rels(m,part),n=i+1;let x=str(m,part),k=0;const was=x
  x=x.replace(OBJ,o=>{const idx=k++,c=(o.match(CNV)||[])[0];if(!c)return o;const info=objKey(m,r,o);if(!info)return o
   if(info.kind==='table'){const fr=attr((o.match(/<a:tblPr[^>]*>/)||[''])[0],'firstRow');if(!ans.tables?.[n+':'+idx]||fr==='1'||fr==='true')return o;log.push({slide:n,what:'table header'});return /<a:tblPr/.test(o)?o.replace(/<a:tblPr[^>]*>/,t=>setAttr(t,'firstRow','1')):o.replace(/<a:tbl>/,'<a:tbl><a:tblPr firstRow="1"/>')}
   const a=ans.alts?.[info.key];if(!a||deco(c)||judge(attr(head(c),'descr'))==='ok'||!a.deco&&!a.text?.trim())return o
   log.push({slide:n,what:a.deco?'marked decorative':'description',text:a.deco?'':a.text});return describe(o,a)})
  const t=ans.titles?.[n];if(t&&t.trim()&&!(x.match(SP)||[]).some(s=>isTitle(s)&&textOf(s))){const b4=x;x=hiddenTitle(x,t,w,ans.locale);if(x!==b4)log.push({slide:n,what:'slide title',text:t})}
  if(x!==was)out.set(part,enc.encode(x))})
 if(ans.docTitle?.trim()&&m.has('docProps/core.xml')){const c=str(m,'docProps/core.xml'),v='<dc:title>'+esc(ans.docTitle)+'</dc:title>';const y=/<dc:title>[^<]*<\/dc:title>|<dc:title\s*\/>/.test(c)?c.replace(/<dc:title>[^<]*<\/dc:title>|<dc:title\s*\/>/,()=>v):/xmlns:dc=/.test(c)?c.replace(/<\/cp:coreProperties>/,()=>v+'</cp:coreProperties>'):c;if(y!==c){out.set('docProps/core.xml',enc.encode(y));log.push({slide:0,what:'file title',text:ans.docTitle})}}
 return{files:out,log}}
const api={analyse,fix,hash,judge,slides,textOf,str}
if(typeof module!=='undefined')module.exports=api;else root.AltPptx=api
})(typeof self!=='undefined'?self:globalThis)
