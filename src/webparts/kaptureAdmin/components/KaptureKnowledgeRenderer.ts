import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import * as JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf';
import pdfjsWorker from 'pdfjs-dist/legacy/build/pdf.worker.entry';

export interface IKaptureRenderResult { html: string; kind: 'article' | 'video' | 'unsupported'; message?: string; }
const esc = (v: any): string => String(v == null ? '' : v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
const cleanText = (v: string): string => v.replace(/\s+/g,' ').trim();

/** Shared deterministic renderer used by Employee Wiki and Admin Portal. */
export async function renderKaptureKnowledge(name: string, buffer: ArrayBuffer): Promise<IKaptureRenderResult> {
  const ext=(name.split('.').pop()||'').toLowerCase();
  if (['mp4','m4v','webm','ogv'].indexOf(ext)>=0) return {html:'',kind:'video'};
  if (ext==='docx') {
    const result=await mammoth.convertToHtml({arrayBuffer:buffer},{convertImage:(mammoth as any).images.inline((image:any)=>image.read('base64').then((b64:string)=>({src:`data:${image.contentType};base64,${b64}`})))});
    return {html:sanitize(result.value),kind:'article'};
  }
  if (ext==='pdf') {
    const imported:any=pdfjsLib as any; const pdfjs:any=imported.getDocument?imported:(imported.default||imported);
    pdfjs.GlobalWorkerOptions.workerSrc=pdfjsWorker as any;
    const pdf=await pdfjs.getDocument({data:new Uint8Array(buffer),useSystemFonts:true,isEvalSupported:false}).promise;
    const pages:string[]=[];
    for(let p=1;p<=pdf.numPages;p++){
      const page=await pdf.getPage(p); const content=await page.getTextContent();
      const items=(content.items||[]).filter((x:any)=>x.str&&cleanText(x.str)).map((x:any)=>({text:cleanText(x.str),x:Number(x.transform?.[4]||0),y:Number(x.transform?.[5]||0),w:Number(x.width||0),h:Math.max(5,Number(x.height||10)),font:String(x.fontName||'')}));
      if(!items.length){pages.push(await visualPage(page,p));continue;}
      const median=items.map((x:any)=>x.h).sort((a:number,b:number)=>a-b)[Math.floor(items.length/2)]||10;
      const tol=Math.max(2,median*.32); const sorted=items.sort((a:any,b:any)=>Math.abs(a.y-b.y)>tol?b.y-a.y:a.x-b.x);
      const lines:any[]=[];
      sorted.forEach((it:any)=>{let line=lines.find((l:any)=>Math.abs(l.y-it.y)<=tol);if(!line){line={y:it.y,h:it.h,items:[]};lines.push(line);}line.items.push(it);line.h=Math.max(line.h,it.h);});
      lines.sort((a:any,b:any)=>b.y-a.y);
      const blocks:string[]=[];let para:string[]=[];let bullets:string[]=[];let prev:any=null;
      const flushP=()=>{if(para.length){blocks.push(`<p>${esc(para.join(' '))}</p>`);para=[];}};
      const flushL=()=>{if(bullets.length){blocks.push(`<ul>${bullets.map(x=>`<li>${esc(x)}</li>`).join('')}</ul>`);bullets=[];}};
      const textLines=lines.map((line:any)=>{line.items.sort((a:any,b:any)=>a.x-b.x);let text='';let prior:any=null;line.items.forEach((it:any)=>{const gap=prior?it.x-(prior.x+prior.w):0;text+=`${text&&gap>Math.max(1.5,line.h*.12)?' ':''}${it.text}`;prior=it;});return {y:line.y,h:line.h,text:cleanText(text)};}).filter((x:any)=>x.text);
      textLines.forEach((line:any,index:number)=>{
        const value=line.text;const bullet=value.match(/^(?:[•●▪◦‣·\-–]|\u2022)\s*(.+)$/);
        const gap=prev?Math.abs(prev.y-line.y):999;const separated=!!prev&&gap>Math.max(median*1.65,prev.h*1.8);
        const heading=value.length<85&&(/:$/.test(value)||(/^[A-Z][A-Z0-9 &/(),'-]+$/.test(value)&&value.length>3)|| (index<4&&separated&&!/[.!?,;]$/.test(value)));
        if(bullet){flushP();bullets.push(bullet[1]);}
        else if(heading){flushP();flushL();blocks.push(`<h${blocks.length?'3':'2'}>${esc(value.replace(/:$/,''))}</h${blocks.length?'3':'2'}>`);}
        else {if(separated)flushP();flushL();para.push(value);}
        prev=line;
      });
      flushP();flushL();
      const pageText=textLines.map((x:any)=>x.text).join(' ');
      // Preserve visual-only pages and pages with substantial artwork; keep selectable
      // semantic text as the primary reading flow on text-led pages.
      if(blocks.length && pageText.length>100) pages.push(`<section class="kaptureKnowledgeSection">${blocks.join('')}</section>`);
      else pages.push(await visualPage(page,p));
    }
    return {html:`<div class="kaptureKnowledgeArticle">${pages.filter(Boolean).join('')}</div>`,kind:'article'};
  }
  if(ext==='xlsx'||ext==='xls'){
    const wb=XLSX.read(buffer,{type:'array',cellDates:true});
    return {html:wb.SheetNames.map((n:string)=>{const rows=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:false,defval:''}) as any[][];if(!rows.length)return '';const head=rows[0];return `<section class="kaptureKnowledgeSection"><h2>${esc(n)}</h2><div class="kaptureTableWrap"><table><thead><tr>${head.map(v=>`<th>${esc(v)}</th>`).join('')}</tr></thead><tbody>${rows.slice(1).map(r=>`<tr>${r.map(v=>`<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table></div></section>`;}).join(''),kind:'article'};
  }
  if(ext==='csv'){
    const rows=new TextDecoder('utf-8').decode(buffer).split(/\r?\n/).filter(Boolean).map(line=>line.split(','));
    return {html:rows.length?`<div class="kaptureTableWrap"><table><thead><tr>${rows[0].map(v=>`<th>${esc(v)}</th>`).join('')}</tr></thead><tbody>${rows.slice(1).map(r=>`<tr>${r.map(v=>`<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`:'',kind:'article'};
  }
  if(ext==='pptx') {
    const zip=await JSZip.loadAsync(buffer);
    const slideFiles=Object.keys(zip.files).filter(x=>/^ppt\/slides\/slide\d+\.xml$/.test(x)).sort((x,y)=>Number(x.match(/slide(\d+)/)![1])-Number(y.match(/slide(\d+)/)![1]));
    const presFile=zip.file('ppt/presentation.xml');
    let slideW=9144000,slideH=5143500;
    if(presFile){const pres=new DOMParser().parseFromString(await presFile.async('text'),'application/xml');const sz=pres.getElementsByTagName('p:sldSz')[0];if(sz){slideW=Number(sz.getAttribute('cx'))||slideW;slideH=Number(sz.getAttribute('cy'))||slideH;}}
    const slides:string[]=[];
    for(let i=0;i<slideFiles.length;i++){
      const slidePath=slideFiles[i],xml=await zip.file(slidePath)!.async('text');
      const doc=new DOMParser().parseFromString(xml,'application/xml');
      const relPath=slidePath.replace('slides/','slides/_rels/')+'.rels';
      const relDoc=zip.file(relPath)?new DOMParser().parseFromString(await zip.file(relPath)!.async('text'),'application/xml'):null;
      const rels:{[id:string]:string}={};
      if(relDoc)Array.from(relDoc.getElementsByTagName('Relationship')).forEach((r:any)=>{const target=r.getAttribute('Target')||'';rels[r.getAttribute('Id')||'']=target.startsWith('/')?target.replace(/^\//,''):'ppt/slides/'+target.replace(/^\.\.\//,'../').replace(/^media\//,'../media/');});
      const shapes=Array.from(doc.getElementsByTagName('p:spTree')[0]?.children||[]).filter((n:any)=>['p:sp','p:pic','p:graphicFrame','p:cxnSp'].includes(n.tagName));
      const items:string[]=[];
      for(const shape of shapes){
        const tag=(shape as Element).tagName;
        let x=0,y=0,cx=slideW,cy=slideH;
        const xfrm=(shape as Element).getElementsByTagName('a:xfrm')[0]||(shape as Element).getElementsByTagName('p:xfrm')[0];
        if(xfrm){const off=xfrm.getElementsByTagName('a:off')[0],ext=xfrm.getElementsByTagName('a:ext')[0];if(off){x=Number(off.getAttribute('x'))||0;y=Number(off.getAttribute('y'))||0;}if(ext){cx=Number(ext.getAttribute('cx'))||cx;cy=Number(ext.getAttribute('cy'))||cy;}}
        const style=`left:${(x/slideW*100).toFixed(4)}%;top:${(y/slideH*100).toFixed(4)}%;width:${(cx/slideW*100).toFixed(4)}%;height:${(cy/slideH*100).toFixed(4)}%;`;
        if(tag==='p:pic'){
          const blip=(shape as Element).getElementsByTagName('a:blip')[0],rid=blip?.getAttribute('r:embed')||'';
          const target=rels[rid];if(target){const normalized=target.replace(/^.*?ppt\/media\//,'ppt/media/').replace(/^\.\.\//,'ppt/');const media=zip.file(normalized)||zip.file('ppt/media/'+target.split('/').pop());if(media){const extn=(target.split('.').pop()||'png').toLowerCase();const mime=extn==='jpg'||extn==='jpeg'?'image/jpeg':extn==='svg'?'image/svg+xml':extn==='gif'?'image/gif':'image/png';const b64=await media.async('base64');items.push(`<img class="kapturePptxPicture" style="${style}" src="data:${mime};base64,${b64}" alt="Slide ${i+1} visual"/>`);}}
          continue;
        }
        const textNodes=Array.from((shape as Element).getElementsByTagName('a:p'));
        const paragraphs=textNodes.map((p:any)=>{
          const runs=Array.from(p.getElementsByTagName('a:r'));
          let content='';
          if(runs.length){content=runs.map((r:any)=>{const t=r.getElementsByTagName('a:t')[0];const value=esc(t?.textContent||'');const prop=r.getElementsByTagName('a:rPr')[0];const bold=prop?.getAttribute('b')==='1';const italic=prop?.getAttribute('i')==='1';const color=prop?.getElementsByTagName('a:srgbClr')[0]?.getAttribute('val');const size=Number(prop?.getAttribute('sz')||0)/100;return `<span style="${bold?'font-weight:700;':''}${italic?'font-style:italic;':''}${color?`color:#${color};`:''}${size?`font-size:${Math.max(7,Math.min(48,size))}pt;`:''}">${value}</span>`;}).join('');}
          else content=esc(Array.from(p.getElementsByTagName('a:t')).map((t:any)=>t.textContent||'').join(''));
          if(!content)return '';
          const level=Number(p.getElementsByTagName('a:pPr')[0]?.getAttribute('lvl')||0);
          const bullet=p.getElementsByTagName('a:buChar').length>0;
          return `<div class="kapturePptxTextLine" style="margin-left:${level*1.2}em">${bullet?'• ':''}${content}</div>`;
        }).filter(Boolean);
        if(paragraphs.length){
          let fill='';const solid=(shape as Element).getElementsByTagName('a:solidFill')[0];const rgb=solid?.getElementsByTagName('a:srgbClr')[0]?.getAttribute('val');if(rgb)fill=`background:#${rgb};`;
          const shapeText=paragraphs.join('');
          items.push(`<div class="kapturePptxShape" style="${style}${fill}">${shapeText}</div>`);
        }
      }
      // If slide has no positioned objects, keep a readable fallback rather than dropping content.
      if(!items.length){const texts=Array.from(doc.getElementsByTagName('a:t')).map(n=>cleanText(n.textContent||'')).filter(Boolean);if(texts.length)items.push(`<div class="kapturePptxFallback">${texts.map((t,j)=>j===0?`<h2>${esc(t)}</h2>`:`<p>${esc(t)}</p>`).join('')}</div>`);}
      slides.push(`<section class="kapturePptxSlide" aria-label="Slide ${i+1}"><div class="kapturePptxCanvas" style="aspect-ratio:${slideW}/${slideH}">${items.join('')}</div><div class="kapturePptxCaption">Slide ${i+1} of ${slideFiles.length}</div></section>`);
    }
    return {html:slides.join(''),kind:'article',message:slides.length?'':'No readable slides were found in this presentation.'};
  }
  if(ext==='txt'||ext==='md') return {html:new TextDecoder().decode(buffer).split(/\r?\n/).map(x=>x.trim()).filter(Boolean).map(x=>/^#{1,6}\s/.test(x)?`<h${x.match(/^#+/)![0].length}>${esc(x.replace(/^#+\s*/,''))}</h${x.match(/^#+/)![0].length}>`:`<p>${esc(x)}</p>`).join(''),kind:'article'};
  if(['odt','ods','odp'].indexOf(ext)>=0){
    const zip=await JSZip.loadAsync(buffer);const f=zip.file('content.xml');if(!f)throw new Error('OpenDocument content.xml is missing.');
    const xml=new DOMParser().parseFromString(await f.async('text'),'application/xml');const paras=Array.from(xml.getElementsByTagName('text:p')).concat(Array.from(xml.getElementsByTagName('text:h')));
    return {html:paras.map(n=>n.tagName==='text:h'?`<h2>${esc(n.textContent)}</h2>`:`<p>${esc(n.textContent)}</p>`).join(''),kind:'article'};
  }
  return {html:'',kind:'unsupported',message:`${ext.toUpperCase()||'This'} format cannot yet be converted into a structured Kapture article. Please convert it to PDF, DOCX or PPTX for in-portal reading.`};
}
async function visualPage(page:any,pageNo:number):Promise<string>{
  const viewport=page.getViewport({scale:1.5});const canvas=document.createElement('canvas');canvas.width=Math.ceil(viewport.width);canvas.height=Math.ceil(viewport.height);const ctx=canvas.getContext('2d');if(!ctx)return '';
  await page.render({canvasContext:ctx,viewport}).promise;const src=canvas.toDataURL('image/jpeg',.88);canvas.width=0;
  return `<section class="kaptureKnowledgeVisual"><figure><img src="${src}" alt="Illustration from source page ${pageNo}"/><figcaption>Illustration · source page ${pageNo}</figcaption></figure></section>`;
}
function sanitize(html:string):string{
  const doc=new DOMParser().parseFromString(html,'text/html');const allowed=['P','H1','H2','H3','H4','H5','H6','UL','OL','LI','TABLE','THEAD','TBODY','TR','TH','TD','STRONG','B','EM','I','U','BLOCKQUOTE','BR','HR','IMG','FIGURE','FIGCAPTION','DIV','SECTION','SPAN','A'];
  const walk=(node:Node)=>Array.from(node.childNodes).forEach(child=>{if(child.nodeType===1){const el=child as HTMLElement;walk(el);if(allowed.indexOf(el.tagName)<0){const p=el.parentNode;if(p){while(el.firstChild)p.insertBefore(el.firstChild,el);p.removeChild(el);}}else{Array.from(el.attributes).forEach(at=>{if(!(el.tagName==='IMG'&&['src','alt'].includes(at.name))&&!(el.tagName==='A'&&['href'].includes(at.name)))el.removeAttribute(at.name);});if(el.tagName==='A'){const href=el.getAttribute('href')||'';if(!/^https?:\/\//i.test(href))el.removeAttribute('href');else{el.setAttribute('target','_blank');el.setAttribute('rel','noopener noreferrer');}}if(el.tagName==='IMG'){const src=el.getAttribute('src')||'';if(!/^data:image\/(png|jpeg|gif|webp);base64,/i.test(src))el.removeAttribute('src');el.setAttribute('loading','lazy');}}}});
  walk(doc.body);return doc.body.innerHTML;
}
