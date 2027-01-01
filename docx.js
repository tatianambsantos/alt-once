// XML UTF-8. Only splice approved ranges, never serialize unrelated markup.
(function(root){
'use strict'
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
const DC='http://purl.org/dc/elements/1.1/'
const enc=new TextEncoder()
const decode=s=>s.replace(/&(amp|lt|gt|quot|apos|#x[\da-fA-F]+|#\d+);/g,(_,k)=>
 k[0]==='#'?String.fromCodePoint(k[1]==='x'?parseInt(k.slice(2),16):Number(k.slice(1))):
 ({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"})[k])
const escapeXML=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
function parse(s){
 const all=[], base={ns:Object.create(null),kids:[]}
 let p=base,pos=0
 const token=/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<\!\[CDATA\[[\s\S]*?\]\]>|<(?:[^<>"']|"[^"]*"|'[^']*')+>/g
 for(const m of s.matchAll(token)){
  const t=m[0],i=m.index
  if(s.slice(pos,i).includes('<')) throw Error('XML')
  pos=i+t.length
  if(t.startsWith('<?')||t.startsWith('<!--')||t.startsWith('<![CDATA['))continue
  if(t.startsWith('<!')) throw Error('DTD')
  if(t.startsWith('</')){
   if(p===base||p.tag!==t.slice(2,-1).trim())throw Error('XML')
   p.close=i;p=p.parent;continue
  }
  const tag=t.match(/^<([^\s/>]+)/)[1],ns=Object.create(p.ns),attrs=Object.create(null)
  for(const a of t.matchAll(/([^\s"'=<>]+)\s*=\s*("[^"]*"|'[^']*')/g)){
   const key=a[1],v=decode(a[2].slice(1,-1))
   attrs[key]={v,start:i+a.index+a[0].length-a[2].length,end:i+a.index+a[0].length}
   if(key==='xmlns'||key.startsWith('xmlns:'))ns[key.slice(6)]=v
  }
  const [prefix,name]=tag.includes(':')?tag.split(':'):['',tag]
  const uri=ns[prefix], kind=uri===W||uri==='http://purl.oclc.org/ooxml/wordprocessingml/main'?'w':
   uri===WP||uri==='http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing'?'wp':uri===DC?'dc':'?'
  const empty=t.endsWith('/>'),at=pos-(empty?2:1)
  if((p.depth||0)>200)throw Error('depth')
  const n={depth:(p.depth||0)+1,parent:p,kids:[],ns,attrs,tag,key:kind+':'+name,at,empty,pos,uri,prefix,
   content(){return empty?'':decode(s.slice(posLocal,this.close))}}
  const posLocal=pos
  p.kids.push(n);all.push(n)
  if(!empty)p=n
  if(all.length>500000)throw Error('size')
 }
 if(p!==base||base.kids.length!==1||s.slice(pos).trim())throw Error('XML')
 return all
}
const child=(n,k)=>n?.kids.find(c=>c.key==='w:'+k)
const attr=(n,k='val')=>n&&Object.entries(n.attrs).find(([a])=>a.endsWith(':'+k)&&n.ns[a.split(':')[0]]===n.uri)?.[1]
const val=(n,k)=>attr(n,k)?.v
const JUNK=/^(picture|image|imagem|figura|grafik|bild|photo|foto|graphic|chart|diagram|content placeholder|google shape|shape|logo|icon|screenshot|screen shot|img|dsc)?[\s_\-;:.#]*[\d\s_\-;:.a-z]{0,6}$/i,FILE=/\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp)\s*$/i,AUTO=/(description automatically generated|descri[cç][aã]o gerada automaticamente|ai-generated content may be incorrect|automatisch generierte|descripci[oó]n generada autom[aá]ticamente)[^.]*\.?/i
function judge(d){if(d==null||!d.trim())return 'empty';d=d.trim();if(AUTO.test(d))return 'auto';if(FILE.test(d)||/^https?:\S+$/i.test(d)||/^(picture|image|img|dsc|imagem|figura|foto|photo|screenshot)[\s_\-]*\d*$/i.test(d)||d.length<3&&JUNK.test(d))return 'junk';return 'ok'}
const decorativeURI='http://schemas.microsoft.com/office/drawing/2017/decorative'
function mark(n,list,flag,put,insert){
 if(flag)return put(flag,'val','1',flag.attrs.val)
 const uri=n.uri===WP?'http://schemas.openxmlformats.org/drawingml/2006/main':'http://purl.oclc.org/ooxml/drawingml/main'
 const ext='<a:ext xmlns:a="'+uri+'" uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="'+decorativeURI+'" val="1"/></a:ext>'
 if(list)insert(list,ext,list.close)
 else insert(n,'<a:extLst xmlns:a="'+uri+'">'+ext+'</a:extLst>',n.close)
}
function run(map,answers){
 const isMap=Object.prototype.toString.call(map)==="[object Map]",out=isMap?new Map(map):{...map},issues=[]
 const keys=isMap?[...map.keys()]:Object.keys(map)
 const signed=keys.some(k=>/^_xmlsignatures\//i.test(k))
 function file(path,fn){
  const raw=isMap?map.get(path):map[path], edits=[]
  let nodes=[]
  if(raw!=null){
   try{nodes=parse(typeof raw==='string'?raw:new TextDecoder('utf-8',{fatal:true,ignoreBOM:true}).decode(raw))}
   catch{issues.push({regra:'xml',gravidade:'alta',onde:path,conserto:'pessoa',texto:'XML inválido ou não suportado. Revise no Word.'});return}
  }
  function report(regra,id,texto,apply,gravidade='media'){
   const onde=path+'#'+id
   issues.push({regra,gravidade,onde,conserto:'pessoa',texto})
   const a=Object.prototype.toString.call(answers)==="[object Map]"?answers.get(onde):answers?.[onde]
   if(!signed&&apply&&regra==="alt"&&a?.deco===true)apply(a)
   else if(!signed&&apply&&(a===true||typeof a==='string'&&a.trim()&&a.length<=4096&&!/[\u0000-\u001f\ufffe\uffff\ud800-\udfff]/u.test(a)))apply(a===true?a:escapeXML(a.trim()))
  }
  function put(n,key,a,old){
   if(typeof a!=='string')return
   edits.push(old?[old.start,old.end,'"'+a+'"']:[n.at,n.at,' '+key+'="'+a+'"'])
  }
  function insert(n,str,at=n.pos){
   edits.push(n.empty?[n.at,n.pos,'>'+str+'</'+n.tag+'>']:[at,at,str])
  }
  fn(nodes,report,put,insert,edits)
  if(!edits.length)return
  const s=typeof raw==='string'?raw:new TextDecoder('utf-8',{ignoreBOM:true}).decode(raw)
  let p=0,result=''
  for(const [start,end,str] of edits.sort((a,b)=>a[0]-b[0])){
   if(start<p)throw Error('overlap')
   result+=s.slice(p,start)+str;p=end
  }
  result+=s.slice(p)
  const data=typeof raw==='string'?result:enc.encode(result)
  if(isMap)out.set(path,data);else out[path]=data
 }
 if(signed)issues.push({regra:'assinatura',gravidade:'alta',onde:'_xmlsignatures/',conserto:'pessoa',texto:'Documento assinado. Edição bloqueada.'})
 file('docProps/core.xml',(ns,report,put,insert,edits)=>{
  const title=ns.find(n=>n.key==='dc:title')
  if(!title?.content().trim())report('titulo','title','Informe um título para as propriedades do documento.',a=>{
   if(typeof a!=='string')return
   if(title?.empty)insert(title,a)
   else if(title)edits.push([title.pos,title.close,a])
   else if(ns[0]?.uri==='http://schemas.openxmlformats.org/package/2006/metadata/core-properties')
    insert(ns[0],'<dc:title xmlns:dc="'+DC+'">'+a+'</dc:title>')
  })
 })
 const levels=new Map()
 file('word/styles.xml',(ns,report,put,insert)=>{
  for(const n of ns.filter(n=>n.key==='w:style')){
   const name=val(child(n,'name'))||'',id=val(n,'styleId')
   const level=Number(val(child(child(n,'pPr'),'outlineLvl')))+1
   const num=level||Number(/^(?:heading|título)\s*([1-9])$/i.exec(name)?.[1])
   if(id&&num<=9)levels.set(id,num)
  }
  const props=child(child(ns.find(n=>n.key==='w:docDefaults'),'rPrDefault'),'rPr'),lang=child(props,'lang')
  if(!val(lang)?.trim())report('idioma','lang','Confirme o idioma padrão, por exemplo pt-BR.',a=>{
   if(typeof a!=='string'||!props||!/^[a-z]{2,3}(-[a-z0-9]{1,8})*$/i.test(a))return
   if(lang){if(attr(lang)||lang.ns.w===lang.uri)put(lang,'w:val',a,attr(lang))}
   else {
    const after=props.kids.find(n=>['w:eastAsianLayout','w:specVanish','w:oMath','w:rPrChange'].includes(n.key))
    if(!after)insert(props,'<w:lang xmlns:w="'+props.uri+'" w:val="'+a+'"/>',props.close)
   }
  })
 })
 for(const path of keys.filter(k=>/^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/.test(k))){
  file(path,(ns,report,put,insert)=>{
   let heading=0,p=0,img=0,table=0,link=0
   const text=n=>n.key==='w:t'?n.content():n.kids.map(text).join('')
   for(const n of ns){
    if(n.key==='wp:docPr'){
     img++
     const list=n.kids.find(x=>x.key==='?:extLst')
     const flag=list?.kids.flatMap(y=>y.kids).find(z=>z.uri===decorativeURI&&z.key==='?:decorative')
     const state=judge(n.attrs.descr?.v)
     if(!['1','true'].includes(flag?.attrs.val?.v)&&state!=='ok')
      report('alt','image'+img,(state==='empty'?'Descreva':'Revise a descrição de')+' imagem '+img+' conforme o contexto.',a=>{
       put(n,'descr',a.deco?'':a,n.attrs.descr)
       if(a.deco)mark(n,list,flag,put,insert)
      },'alta')
    }
    if(n.key==='w:p'){
     p++
     const pr=child(n,'pPr'),id=val(child(pr,'pStyle'))
     const level=Number(val(child(pr,'outlineLvl')))+1||levels.get(id)||Number(/^Heading([1-9])$/.exec(id)?.[1])
     if(level&&level<=9){
      if(level>heading+1)report('salto','heading'+p,'Revise a passagem do nível '+heading+' para '+level+'.')
      heading=level
     }
     if(!child(pr,'numPr')&&/^\s*[-–—]\s+\S/.test(text(n)))report('lista','list'+p,'Confira se o traço inicia uma lista. Use a lista do Word.')
    }
    if(n.key==='w:hyperlink'){
     link++
     if(/^(?:(?:https?:\/\/|www\.)|(?:clique aqui|click here|aqui|here)[.!]?$)/i.test(text(n).trim()))
      report('link','link'+link,'Use um texto que descreva o destino do link.')
    }
    if(n.key==='w:tbl'){
     table++
     const row=child(n,'tr'),pr=child(row,'trPr'),h=child(pr,'tblHeader')
     if(row&&(!h||['0','false','off'].includes(val(h))))report('cabecalho','table'+table,'Confirme se a primeira linha contém cabeçalhos antes de repeti-la.',a=>{
      if(a!==true)return
      if(h)put(h,'w:val','1',attr(h))
      else if(pr){
       const later=pr.kids.find(x=>['w:tblCellSpacing','w:jc','w:hidden','w:ins','w:del','w:trPrChange'].includes(x.key))
       if(!later)insert(pr,'<w:tblHeader xmlns:w="'+row.uri+'"/>',pr.close)
      }else if(row.kids[0]?.key==='w:tc')insert(row,'<w:trPr xmlns:w="'+row.uri+'"><w:tblHeader/></w:trPr>')
     })
    }
   }
   if(!heading&&path==='word/document.xml')report('titulos','headings','Confira se há seções que precisam de estilos de título.')
  })
 }
 return {issues,out}
}
const api={analisar:map=>run(map).issues,consertar:(map,respostas={})=>run(map,respostas).out}
if(typeof module!=='undefined'&&module.exports)module.exports=api
else root.Docx=api
})(globalThis)
