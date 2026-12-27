import * as pdfjs from './vendor/pdf/pdf.min.mjs';
pdfjs.GlobalWorkerOptions.workerSrc=new URL('./vendor/pdf/pdf.worker.min.mjs',import.meta.url).href;
const base=new URL('./vendor/pdf/',import.meta.url).href;
export const pdfOpen=async blob=>pdfjs.getDocument({data:new Uint8Array(await blob.arrayBuffer()),cMapUrl:base+'cmaps/',cMapPacked:true,standardFontDataUrl:base+'standard_fonts/',wasmUrl:base+'wasm/',iccUrl:base+'iccs/',isEvalSupported:false}).promise;
const xml=(s)=>{const d=new DOMParser().parseFromString(s,'application/xml');if(d.querySelector('parsererror'))throw Error('XML no válido');return d;};
const elements=(n,tag)=>Array.from(n.getElementsByTagNameNS('*',tag));
const xmlFile=async(z,p)=>{const f=z.file(p);return f?xml(await f.async('string')):null;};
const readP=n=>elements(n,'p').map(p=>elements(p,'t').map(t=>t.textContent).join('')).filter(Boolean).join('\n');
const extOf=name=>name.split('.').pop().toLowerCase();
export function splitText(text){const lines=String(text).replace(/\r\n?/g,'\n').split('\n');let parts=[],buf='';for(let line of lines){while(line.length>10000){if(buf){parts.push(buf);buf=''}parts.push(line.slice(0,10000));line=line.slice(10000)}if(buf.length+line.length>10000){parts.push(buf);buf=''}buf+=(buf?'\n':'')+line}if(buf||!parts.length)parts.push(buf);return parts.map((text,i)=>({label:'Sección '+(i+1),text}));}
export async function extract(blob,name,progress=()=>{}){
 const ext=extOf(name);
 if(ext==='pdf'){
  const doc=await pdfOpen(blob);let parts=[];
  try{for(let n=1;n<=doc.numPages;n++){const p=await doc.getPage(n),c=await p.getTextContent();let text=c.items.map(x=>x.str+(x.hasEOL?'\n':' ')).join('');parts.push({label:'Página '+n,text});p.cleanup();if(n%5===0||n===doc.numPages)progress(n,doc.numPages);}}finally{await doc.destroy();}
  return {parts,kind:'pdf',message:parts.some(p=>p.text.trim())?'':'PDF sin texto extraíble: lectura visual disponible; necesita OCR para buscar dentro.'};
 }
 if(['docx','pptx','xlsx','epub','odt','odp','ods'].includes(ext)){
  const z=await window.JSZip.loadAsync(blob),parts=[];
  if(ext==='docx'){const d=await xmlFile(z,'word/document.xml');if(!d)throw Error('No se encontró el documento principal');let body=elements(d,'body')[0]||d;return {parts:splitText(readP(body)),kind:'text',message:'Lectura de texto extraído; descarga el original para el diseño exacto.'};}
  if(ext==='pptx'){const files=Object.keys(z.files).filter(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p)).sort((a,b)=>Number(a.match(/(\d+)\.xml/)[1])-Number(b.match(/(\d+)\.xml/)[1]));for(let i=0;i<files.length;i++){const d=await xmlFile(z,files[i]);parts.push({label:'Diapositiva '+(i+1),text:readP(d)});}return {parts,kind:'text',message:'Texto por diapositiva; gráficos y diseño en el archivo original.'};}
  if(ext==='xlsx'){
   const ss=await xmlFile(z,'xl/sharedStrings.xml');const strings=ss?elements(ss,'si').map(si=>elements(si,'t').map(t=>t.textContent).join('')):[];
   const wb=await xmlFile(z,'xl/workbook.xml'), rel=await xmlFile(z,'xl/_rels/workbook.xml.rels'), rels=new Map(rel?elements(rel,'Relationship').map(x=>[x.getAttribute('Id'),x.getAttribute('Target')]):[]);
   const sheets=wb?elements(wb,'sheet'):[];
   for(let i=0;i<sheets.length;i++){const sheet=sheets[i],id=sheet.getAttribute('r:id'),target=rels.get(id);if(!target)continue;const p=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');const d=await xmlFile(z,p);if(!d)continue;
    const lines=elements(d,'row').map(row=>elements(row,'c').map(c=>{const val=elements(c,'v')[0]?.textContent??'';return c.getAttribute('t')==='s'?strings[Number(val)]??'':c.getAttribute('t')==='inlineStr'?elements(c,'t').map(t=>t.textContent).join(''):val;}).join('  |  '));
    const label=sheet.getAttribute('name')||'Hoja '+(i+1);parts.push(...splitText(lines.join('\n')).map((x,j)=>({...x,label:label+(j?' · '+(j+1):'')})));
   }return {parts,kind:'text',message:'Valores de las celdas; el archivo original conserva fórmulas y formato.'};
  }
  if(ext==='epub'){
   const container=await xmlFile(z,'META-INF/container.xml'), root=container&&elements(container,'rootfile')[0]?.getAttribute('full-path');if(!root)throw Error('EPUB sin archivo raíz');
   const opf=await xmlFile(z,root), manifest=new Map(elements(opf,'item').map(x=>[x.getAttribute('id'),x.getAttribute('href')]));const dir=root.split('/').slice(0,-1).join('/');
   for(let i=0;i<elements(opf,'itemref').length;i++){const ref=elements(opf,'itemref')[i],href=manifest.get(ref.getAttribute('idref'));if(!href)continue;const u=new URL(href,'https://local.invalid/'+(dir?dir+'/':''));if(u.origin!=='https://local.invalid')continue;const f=z.file(decodeURIComponent(u.pathname.slice(1)));if(!f)continue;const h=new DOMParser().parseFromString(await f.async('string'),'text/html');h.querySelectorAll('script,style').forEach(e=>e.remove());parts.push({label:'Capítulo '+(i+1),text:h.body.textContent.trim()});}
   return {parts,kind:'text',message:'Texto de capítulos; no incluye diagramación ni imágenes.'};
  }
  const d=await xmlFile(z,'content.xml');if(!d)throw Error('No se encontró content.xml');const content=elements(d,'p').map(x=>x.textContent).filter(Boolean).join('\n');return {parts:splitText(content),kind:'text',message:'Texto extraído del documento OpenDocument.'};
 }
 if(['txt','md','markdown','csv','tsv','json','log','xml','html','htm','rtf'].includes(ext)){
  let t=await blob.text();if(ext==='html'||ext==='htm'){const h=new DOMParser().parseFromString(t,'text/html');h.querySelectorAll('script,style,noscript').forEach(e=>e.remove());t=h.body.textContent;}
  if(ext==='rtf')t=t.replace(/\\u(-?\d+)\??/g,(_,n)=>String.fromCharCode(Number(n)&65535)).replace(/\\'([a-f\d]{2})/gi,(_,h)=>String.fromCharCode(parseInt(h,16))).replace(/\\par\b/g,'\n').replace(/\\[a-z]+-?\d* ?/gi,'').replace(/[{}]/g,'');
  return {parts:splitText(t),kind:'text',message:ext==='rtf'?'Extracción simple de RTF.':''};
 }
 return {parts:[],kind:['jpg','jpeg','png','webp','gif','bmp','avif'].includes(ext)?'image':'file',message:'El archivo original está guardado. Este formato no tiene extracción de texto; puedes agregar referencias y notas manuales.'};
}
