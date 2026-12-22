/* Copyright © 2026 Osborne Ferds. All rights reserved. */
import { useCallback, useEffect, useRef, useState, type PointerEvent } from 'react';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

type Tool = 'image' | 'pdf' | 'text' | 'csv' | 'markdown' | 'documents';
type DocumentMode = 'excel' | 'word' | 'powerpoint' | 'html' | 'webpage' | 'json' | 'epub';
type ImageMode = 'convert' | 'to-pdf' | 'crop' | 'flip' | 'effects' | 'compress' | 'padding' | 'metadata' | 'contact' | 'circle' | 'qr' | 'collage' | 'favicon' | 'social' | 'svg';
type Output = { blob: Blob; name: string };

const canvasBlob = (canvas: HTMLCanvasElement, type: string, quality?: number) => new Promise<Blob>((resolve, reject) => canvas.toBlob(blob => blob ? resolve(blob) : reject(Error('Your browser could not create this image format.')), type, quality));
const imageAsPngDataUrl = async (file:File) => {const bitmap=await createImageBitmap(file);if(bitmap.width*bitmap.height>64_000_000){bitmap.close();throw Error('That image is too large.');}const canvas=document.createElement('canvas');canvas.width=bitmap.width;canvas.height=bitmap.height;const context=canvas.getContext('2d');if(!context){bitmap.close();throw Error('Your browser could not prepare that image.');}context.drawImage(bitmap,0,0);bitmap.close();return canvas.toDataURL('image/png');};

function parseCsv(source: string): string[][] {
  const rows: string[][] = []; let row: string[] = []; let cell = ''; let quoted = false;
  const input = source.replace(/^\uFEFF/, '');
  for (let i = 0; i < input.length; i++) {
    const c = input[i];
    if (c === '"' && quoted && input[i + 1] === '"') { cell += '"'; i++; }
    else if (c === '"') quoted = !quoted;
    else if (c === ',' && !quoted) { row.push(cell); cell = ''; }
    else if ((c === '\n' || c === '\r') && !quoted) { if (c === '\r' && input[i + 1] === '\n') i++; row.push(cell); if (row.some(value => value.length)) rows.push(row); row = []; cell = ''; }
    else cell += c;
  }
  row.push(cell); if (row.some(value => value.length)) rows.push(row);
  if (quoted) throw Error('The CSV has an unclosed quoted field.');
  return rows;
}

const xmlDocument=(source:string)=>{const document=new DOMParser().parseFromString(source,'application/xml');if(document.querySelector('parsererror'))throw Error('This document contains invalid XML.');return document;};
const xmlText=(element:Element|null)=>element?Array.from(element.getElementsByTagName('*')).filter(node=>node.localName==='t').map(node=>node.textContent??'').join(''):'';
const normalizeZipPath=(path:string)=>{const stack:string[]=[];for(const part of path.replace(/\\/g,'/').split('/')){if(!part||part==='.')continue;if(part==='..')stack.pop();else stack.push(part);}return stack.join('/');};
const resolveZipTarget=(base:string,target:string)=>normalizeZipPath(target.startsWith('/')?target.slice(1):`${base}/${target}`);
const htmlToText=(source:string)=>{const parsed=new DOMParser().parseFromString(source,'text/html');parsed.querySelectorAll('script,style,noscript,svg,nav,header,footer').forEach(node=>node.remove());const tables=Array.from(parsed.querySelectorAll('table')).map(table=>Array.from(table.querySelectorAll('tr')).map(row=>Array.from(row.querySelectorAll('th,td')).map(cell=>(cell.textContent??'').replace(/\s+/g,' ').trim()).join(' | ')).join('\n')).filter(Boolean);parsed.querySelectorAll('table').forEach(table=>table.remove());const body=parsed.body;body.querySelectorAll('h1,h2,h3,h4,p,li,blockquote,pre,br').forEach(node=>{if(node.tagName==='LI')node.prepend('• ');node.append('\n');});const text=(body.innerText||body.textContent||'').replace(/[ \t]+\n/g,'\n').replace(/\n{3,}/g,'\n\n').trim();return [parsed.title,text,...tables].filter(Boolean).join('\n\n');};
const readDocx=async(file:File)=>{const JSZip=(await import('jszip')).default;const zip=await JSZip.loadAsync(await file.arrayBuffer());const entry=zip.file('word/document.xml');if(!entry)throw Error('This Word document has no readable document body.');const doc=xmlDocument(await entry.async('string'));const body=doc.getElementsByTagNameNS('*','body')[0];if(!body)throw Error('This Word document has no readable document body.');const blocks:string[]=[];for(const child of Array.from(body.children)){if(child.localName==='p'){const style=child.getElementsByTagNameNS('*','pStyle')[0]?.getAttribute('w:val')??'';const value=xmlText(child).trim();if(value)blocks.push(/^Heading[1-3]$/i.test(style)?`${'#'.repeat(Number(style.slice(-1)))} ${value}`:value);}else if(child.localName==='tbl'){for(const row of Array.from(child.children).filter(node=>node.localName==='tr'))blocks.push(Array.from(row.children).filter(node=>node.localName==='tc').map(cell=>xmlText(cell).trim()).join(' | '));blocks.push('');}}return blocks.join('\n');};
const readPptx=async(file:File)=>{const JSZip=(await import('jszip')).default;const zip=await JSZip.loadAsync(await file.arrayBuffer());const slides=Object.keys(zip.files).filter(path=>/^ppt\/slides\/slide\d+\.xml$/.test(path)).sort((a,b)=>Number(a.match(/slide(\d+)/)?.[1])-Number(b.match(/slide(\d+)/)?.[1]));if(!slides.length)throw Error('No readable slides were found in this PowerPoint file.');const output:string[]=[];for(let i=0;i<slides.length;i++){const doc=xmlDocument(await zip.file(slides[i])!.async('string'));const paragraphs=Array.from(doc.getElementsByTagNameNS('*','p')).map(p=>xmlText(p).trim()).filter(Boolean);output.push(`# Slide ${i+1}\n${paragraphs.join('\n')}`);}return output.join('\n\n');};
const readXlsx=async(file:File)=>{const JSZip=(await import('jszip')).default;const zip=await JSZip.loadAsync(await file.arrayBuffer());const workbookFile=zip.file('xl/workbook.xml');const relFile=zip.file('xl/_rels/workbook.xml.rels');if(!workbookFile||!relFile)throw Error('This spreadsheet does not contain a readable workbook.');const workbook=xmlDocument(await workbookFile.async('string'));const rels=xmlDocument(await relFile.async('string'));const relMap=new Map(Array.from(rels.getElementsByTagNameNS('*','Relationship')).map(rel=>[rel.getAttribute('Id')??'',resolveZipTarget('xl',rel.getAttribute('Target')??'')]));const sharedFile=zip.file('xl/sharedStrings.xml');const shared=sharedFile?Array.from(xmlDocument(await sharedFile.async('string')).getElementsByTagNameNS('*','si')).map(xmlText):[];const columnIndex=(ref:string)=>{let n=0;for(const char of ref.match(/^[A-Z]+/i)?.[0].toUpperCase()??'A')n=n*26+char.charCodeAt(0)-64;return n-1;};const sheets:Array<{name:string;rows:string[][]}>=[];for(const sheet of Array.from(workbook.getElementsByTagNameNS('*','sheet'))){const relation=sheet.getAttribute('r:id')??sheet.getAttribute('id')??'';const path=relMap.get(relation);if(!path)continue;const sheetFile=zip.file(path);if(!sheetFile)continue;const xml=xmlDocument(await sheetFile.async('string'));const rows=Array.from(xml.getElementsByTagNameNS('*','sheetData')[0]?.getElementsByTagNameNS('*','row')??[]).map(row=>{const cells:string[]=[];for(const cell of Array.from(row.children).filter(node=>node.localName==='c')){const index=columnIndex(cell.getAttribute('r')??'A');const type=cell.getAttribute('t');const value=cell.getElementsByTagNameNS('*','v')[0]?.textContent??'';cells[index]=type==='s'?shared[Number(value)]??'':type==='inlineStr'?xmlText(cell.getElementsByTagNameNS('*','is')[0]??null):value;}return cells;});sheets.push({name:sheet.getAttribute('name')??`Sheet ${sheets.length+1}`,rows});}if(!sheets.length)throw Error('No readable worksheets were found.');return sheets;};
const readEpub=async(file:File)=>{const JSZip=(await import('jszip')).default;const zip=await JSZip.loadAsync(await file.arrayBuffer());const container=zip.file('META-INF/container.xml');let opfPath='';if(container){const root=xmlDocument(await container.async('string')).getElementsByTagNameNS('*','rootfile')[0];opfPath=root?.getAttribute('full-path')??'';}if(!opfPath)opfPath=Object.keys(zip.files).find(path=>/\.opf$/i.test(path))??'';if(!opfPath)throw Error('This EPUB does not contain a readable book manifest.');const opf=xmlDocument(await zip.file(opfPath)!.async('string'));const base=opfPath.slice(0,opfPath.lastIndexOf('/'));const manifest=new Map(Array.from(opf.getElementsByTagNameNS('*','item')).map(item=>[item.getAttribute('id')??'',resolveZipTarget(base,item.getAttribute('href')??'')]));const spine=Array.from(opf.getElementsByTagNameNS('*','itemref'));const chapters:string[]=[];for(const item of spine){const path=manifest.get(item.getAttribute('idref')??'');const chapter=path&&zip.file(path);if(chapter)chapters.push(htmlToText(await chapter.async('string')));}if(!chapters.length)throw Error('No readable chapters were found in this EPUB.');return chapters.join('\n\n');};

function parsePageGroups(value: string, count: number): number[][] {
  if (!value.trim()) return Array.from({length: count}, (_, i) => [i]);
  return value.split(',').map(part => {
    const match = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!match) throw Error('Use page numbers and ranges like 1-3, 5, 8-9.');
    const start = Number(match[1]); const end = Number(match[2] ?? match[1]);
    if (start < 1 || end < start || end > count) throw Error(`Page ranges must be between 1 and ${count}.`);
    return Array.from({length: end - start + 1}, (_, i) => start + i - 1);
  });
}

const selectedPageIndexes = (value:string,count:number) => value.trim()?parsePageGroups(value,count).flat():Array.from({length:count},(_,i)=>i);

function App() {
  const [tool, setTool] = useState<Tool>('image');
  const [documentMode, setDocumentMode] = useState<DocumentMode>('excel');
  const [webpageUrl, setWebpageUrl] = useState('');
  const [imageMode, setImageMode] = useState<ImageMode>('convert');
  const [files, setFiles] = useState<File[]>([]);
  const [format, setFormat] = useState('image/jpeg');
  const [quality, setQuality] = useState(0.86);
  const [maxWidth, setMaxWidth] = useState('');
  const [maxHeight, setMaxHeight] = useState('');
  const [operation, setOperation] = useState('merge');
  const [pages, setPages] = useState('1');
  const [rotation, setRotation] = useState(90);
  const [imageRotation, setImageRotation] = useState(0);
  const [flipMode, setFlipMode] = useState('horizontal');
  const [imageEffect, setImageEffect] = useState('grayscale');
  const [circleBackground, setCircleBackground] = useState('transparent');
  const [circleColor, setCircleColor] = useState('#ffffff');
  const [qrText, setQrText] = useState('');
  const [socialSize, setSocialSize] = useState('square');
  const [svgWidth, setSvgWidth] = useState('1200');
  const [svgHeight, setSvgHeight] = useState('1200');
  const [crop, setCrop] = useState({ x: '', y: '', width: '', height: '' });
  const [padding, setPadding] = useState('32');
  const [paddingColor, setPaddingColor] = useState('#ffffff');
  const [targetKb, setTargetKb] = useState('300');
  const [rasterFormat, setRasterFormat] = useState('image/jpeg');
  const [rasterScale, setRasterScale] = useState(1.5);
  const [watermarkText, setWatermarkText] = useState('CONFIDENTIAL');
  const [pdfX, setPdfX] = useState('48');
  const [pdfY, setPdfY] = useState('48');
  const [pdfWidth, setPdfWidth] = useState('140');
  const [pdfHeight, setPdfHeight] = useState('100');
  const [annotationText, setAnnotationText] = useState('Note');
  const [annotationKind, setAnnotationKind] = useState('text');
  const [annotationColor, setAnnotationColor] = useState('#ffeb3b');
  const [signatureData, setSignatureData] = useState('');
  const [signatureSource, setSignatureSource] = useState('draw');
  const [logoData, setLogoData] = useState('');
  const [insertBefore, setInsertBefore] = useState('1');
  const [blankPageSize, setBlankPageSize] = useState('letter');
  const [customPageWidth, setCustomPageWidth] = useState('612');
  const [customPageHeight, setCustomPageHeight] = useState('792');
  const [targetPageSize, setTargetPageSize] = useState('letter');
  const [borderMargin, setBorderMargin] = useState('32');
  const [borderWidth, setBorderWidth] = useState('2');
  const [borderColor, setBorderColor] = useState('#354fd2');
  const [headerText, setHeaderText] = useState('');
  const [footerText, setFooterText] = useState('');
  const [headerFooterMode, setHeaderFooterMode] = useState('header');
  const [text, setText] = useState('');
  const [busy, setBusy] = useState(false);
  const [output, setOutput] = useState<Output | null>(null);
  const [previewUrl, setPreviewUrl] = useState('');
  const [error, setError] = useState('');
  const input = useRef<HTMLInputElement>(null);
  const signaturePad = useRef<HTMLCanvasElement>(null);
  const isDrawing = useRef(false);
  const signatureUpload = useRef<HTMLInputElement>(null);
  const logoUpload = useRef<HTMLInputElement>(null);
  useEffect(()=>{if(!output||(!output.blob.type.startsWith('image/')&&output.blob.type!=='application/pdf')){setPreviewUrl('');return;}const url=URL.createObjectURL(output.blob);setPreviewUrl(url);return()=>URL.revokeObjectURL(url);},[output]);
  const accept = tool === 'image' ? 'image/*' : tool === 'pdf' ? 'application/pdf,.pdf' : tool === 'csv' ? '.csv,text/csv' : tool === 'markdown' ? '.md,.markdown,text/markdown,text/plain' : tool==='documents'?documentMode==='excel'?'.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':documentMode==='word'?'.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document':documentMode==='powerpoint'?'.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation':documentMode==='html'?'.html,.htm,text/html':documentMode==='json'?'.json,application/json':documentMode==='epub'?'.epub,application/epub+zip':'' : '.txt,text/plain';
  const clear = () => { setFiles([]); setOutput(null); setError(''); setText(''); };
  const choose = (next: Tool) => { setTool(next); clear(); };
  const addFiles = (chosen: FileList | null) => {
    if (!chosen) return;
    const incoming = Array.from(chosen);
    const max = tool === 'pdf' && operation === 'merge' || tool === 'image' && ['to-pdf','contact','collage'].includes(imageMode) ? 30 : 25;
    if (incoming.some(f => f.size > 25 * 1024 * 1024)) { setError('Each file must be 25 MB or smaller.'); return; }
    setError(''); setOutput(null);
    const multiple = tool === 'pdf' && operation === 'merge' || tool === 'image' && ['to-pdf','contact','collage'].includes(imageMode);
    setFiles(multiple ? old => [...old, ...incoming].slice(0, max) : incoming.slice(0, 1));
  };
  const download = (result: Output) => {
    const url = URL.createObjectURL(result.blob); const a = document.createElement('a'); a.href = url; a.download = result.name; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
  };
  const beginSignature=(event:PointerEvent<HTMLCanvasElement>)=>{const canvas=signaturePad.current;const context=canvas?.getContext('2d');if(!canvas||!context)return;const rect=canvas.getBoundingClientRect();isDrawing.current=true;canvas.setPointerCapture(event.pointerId);context.strokeStyle='#17213a';context.lineWidth=3;context.lineCap='round';context.lineJoin='round';context.beginPath();context.moveTo((event.clientX-rect.left)*canvas.width/rect.width,(event.clientY-rect.top)*canvas.height/rect.height);};
  const drawSignature=(event:PointerEvent<HTMLCanvasElement>)=>{if(!isDrawing.current||!signaturePad.current)return;const canvas=signaturePad.current;const context=canvas.getContext('2d');if(!context)return;const rect=canvas.getBoundingClientRect();context.lineTo((event.clientX-rect.left)*canvas.width/rect.width,(event.clientY-rect.top)*canvas.height/rect.height);context.stroke();};
  const finishSignature=()=>{if(!isDrawing.current||!signaturePad.current)return;isDrawing.current=false;setSignatureData(signaturePad.current.toDataURL('image/png'));};
  const makePdf = async (source: File, content: string) => {
    const { PDFDocument, rgb, StandardFonts } = await import('pdf-lib');
    const doc = await PDFDocument.create(); const font = await doc.embedFont(StandardFonts.Helvetica);const bold=await doc.embedFont(StandardFonts.HelveticaBold);
    let page=doc.addPage([612,792]),y=750;const printable=(value:string)=>value.replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');
    const blocks=content.split('\f');for(let blockIndex=0;blockIndex<blocks.length;blockIndex++){if(blockIndex){page=doc.addPage([612,792]);y=750;}for(const raw of blocks[blockIndex].split(/\r?\n/)){const trimmed=raw.trim();if(!trimmed){y-=7;continue;}const heading=trimmed.match(/^#{1,3}\s+(.*)$/);const value=printable(heading?heading[1]:trimmed);const size=heading?heading[0].startsWith('# ')?20:heading[0].startsWith('## ')?16:13:11;const selected=heading?bold:font;const lines:string[]=[];let line='';for(const word of value.split(/\s+/)){const candidate=line?`${line} ${word}`:word;if(selected.widthOfTextAtSize(candidate,size)>528&&line){lines.push(line);line=word;}else line=candidate;}if(line)lines.push(line);for(const textLine of lines){if(y<size+45){page=doc.addPage([612,792]);y=750;}page.drawText(textLine,{x:42,y:y-size,size,font:selected,color:rgb(.14,.17,.22),maxWidth:528});y-=size+6;}if(heading)y-=3;}}
    return { blob: new Blob([Uint8Array.from(await doc.save()).buffer], { type: 'application/pdf' }), name: source.name.replace(/\.[^.]+$/, '') + '.pdf' };
  };
  const makeCsvPdf = async (source: File) => {
    const { PDFDocument, rgb, StandardFonts } = await import('pdf-lib');
    const rows = parseCsv(await source.text());
    if (!rows.length) throw Error('This CSV does not contain any rows.');
    const columns = Math.max(...rows.map(row => row.length));
    if (columns > 20) throw Error('This CSV has more than 20 columns. Reduce the columns and try again.');
    const doc = await PDFDocument.create(); const font = await doc.embedFont(StandardFonts.Helvetica); const bold = await doc.embedFont(StandardFonts.HelveticaBold);
    const pageWidth = 612; const margin = 36; const usable = pageWidth - margin * 2; const columnWidth = usable / columns; const rowHeight = 22; let page = doc.addPage([pageWidth,792]); let y = 752;
    for (let index = 0; index < rows.length; index++) {
      if (y < 48) { page = doc.addPage([pageWidth,792]); y = 752; }
      const header = index === 0; let x = margin;
      for (let col = 0; col < columns; col++) {
        const value = (rows[index][col] ?? '').replace(/[\r\n\t]/g,' ').replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');
        page.drawRectangle({x,y:y-rowHeight+4,width:columnWidth,height:rowHeight,color:header?rgb(.92,.94,1):index%2?rgb(1,1,1):rgb(.97,.98,.99),borderColor:rgb(.85,.87,.9),borderWidth:.4});
        const size = Math.max(6,Math.min(9,columnWidth*.52)); const maxChars = Math.max(1,Math.floor((columnWidth-8)/(size*.55))); const display = value.length>maxChars?value.slice(0,maxChars-1)+'â€¦':value;
        page.drawText(display,{x:x+4,y:y-12,size,font:header?bold:font,color:rgb(.15,.17,.22),maxWidth:columnWidth-8}); x += columnWidth;
      }
      y -= rowHeight;
    }
    return {blob:new Blob([Uint8Array.from(await doc.save()).buffer],{type:'application/pdf'}),name:source.name.replace(/\.csv$/i,'')+'.pdf'};
  };
  const makeWorkbookPdf=async(source:File,sheets:Awaited<ReturnType<typeof readXlsx>>)=>{
    const{PDFDocument,rgb,StandardFonts}=await import('pdf-lib');const doc=await PDFDocument.create();const regular=await doc.embedFont(StandardFonts.Helvetica);const bold=await doc.embedFont(StandardFonts.HelveticaBold);const pageWidth=792,margin=30,rowHeight=20;
    for(const sheet of sheets){const useful=sheet.rows.filter(row=>row.some(value=>String(value??'').trim()));const totalColumns=Math.max(1,...useful.map(row=>row.length));for(let columnStart=0;columnStart<totalColumns;columnStart+=12){const columns=Math.min(12,totalColumns-columnStart);const columnWidth=(pageWidth-margin*2)/columns;let page=doc.addPage([pageWidth,612]),y=570;const label=totalColumns>12?`${sheet.name} (columns ${columnStart+1}-${columnStart+columns})`:sheet.name;page.drawText(label.slice(0,100),{x:margin,y,size:16,font:bold,color:rgb(.14,.17,.22)});y-=28;for(let index=0;index<useful.length;index++){if(y<38){page=doc.addPage([pageWidth,612]);y=570;page.drawText(`${label} (continued)`,{x:margin,y,size:12,font:bold,color:rgb(.14,.17,.22)});y-=24;}let x=margin;for(let col=0;col<columns;col++){const value=String(useful[index][columnStart+col]??'').replace(/[\r\n\t]/g,' ').replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');page.drawRectangle({x,y:y-rowHeight+4,width:columnWidth,height:rowHeight,color:index===0?rgb(.91,.93,.99):index%2?rgb(1,1,1):rgb(.97,.98,.99),borderColor:rgb(.84,.86,.9),borderWidth:.35});const size=Math.max(6,Math.min(9,columnWidth*.5));const maxChars=Math.max(1,Math.floor((columnWidth-8)/(size*.55)));const displayed=value.length>maxChars?value.slice(0,Math.max(0,maxChars-1))+'…':value;page.drawText(displayed,{x:x+4,y:y-12,size,font:index===0?bold:regular,color:rgb(.16,.18,.23),maxWidth:columnWidth-8});x+=columnWidth;}y-=rowHeight;}}}
    return{blob:new Blob([Uint8Array.from(await doc.save()).buffer],{type:'application/pdf'}),name:source.name.replace(/\.[^.]+$/,'')+'.pdf'};
  };
  const makeMarkdownPdf = async (source: File, content: string) => {
    const {PDFDocument,rgb,StandardFonts}=await import('pdf-lib');const doc=await PDFDocument.create();const regular=await doc.embedFont(StandardFonts.Helvetica);const bold=await doc.embedFont(StandardFonts.HelveticaBold);const mono=await doc.embedFont(StandardFonts.Courier);
    let page=doc.addPage([612,792]);let y=750;let code=false;
    const clean=(line:string)=>line.replace(/<[^>]*>/g,'').replace(/!\[([^\]]*)\]\([^)]*\)/g,'$1').replace(/\[([^\]]+)\]\([^)]*\)/g,'$1').replace(/`([^`]+)`/g,'$1').replace(/\*\*([^*]+)\*\*/g,'$1').replace(/__([^_]+)__/g,'$1').replace(/\*([^*]+)\*/g,'$1').replace(/_([^_]+)_/g,'$1').replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');
    for(const original of content.split(/\r?\n/)){
      if(/^\s*```/.test(original)){code=!code;y-=8;continue;}if(!original.trim()){y-=8;continue;}
      const heading=original.match(/^\s*(#{1,3})\s+(.*)$/);const list=original.match(/^\s*(?:[-*+]\s+|\d+\.\s+)(.*)$/);const quote=original.match(/^\s*>\s?(.*)$/);
      let value=clean(heading?.[2]??list?.[1]??quote?.[1]??original).trim();if(list)value='â€¢ '+value;if(quote)value='| '+value;
      const font=code?mono:heading?bold:original.trim().startsWith('**')?bold:regular;const size=code?9:heading?heading[1].length===1?22:heading[1].length===2?17:14:11;const color=quote?rgb(.35,.38,.47):rgb(.15,.17,.22);const maxWidth=528-(list?12:0);
      const words=value.split(/\s+/);let line='';const rendered:string[]=[];for(const word of words){const attempt=line?line+' '+word:word;if(font.widthOfTextAtSize(attempt,size)>maxWidth&&line){rendered.push(line);line=word;}else line=attempt;}if(line)rendered.push(line);
      for(const chunk of rendered){const gap=heading?7:0;if(y<size+gap+35){page=doc.addPage([612,792]);y=750;}if(code)page.drawRectangle({x:38,y:y-size-4,width:536,height:size+10,color:rgb(.96,.97,.98)});page.drawText(chunk,{x:code?46:list?50:42,y:y-size,size,font,color,maxWidth});y-=size+gap+(code?5:6);}
      if(heading)y-=4;
    }
    return{blob:new Blob([Uint8Array.from(await doc.save()).buffer],{type:'application/pdf'}),name:source.name.replace(/\.(md|markdown)$/i,'')+'.pdf'};
  };
  const convert = useCallback(async () => {
    setError(''); setBusy(true); setOutput(null);
    try {
      let result: Output;
      if (tool === 'image') {
        if(imageMode==='qr'){
          if(!qrText.trim())throw Error('Enter some text or a URL for the QR code.');if(qrText.length>1800)throw Error('Keep QR content to 1,800 characters or fewer.');const canvas=document.createElement('canvas');const qr=(await import('qrcode')).default;await qr.toCanvas(canvas,qrText,{width:900,margin:3,errorCorrectionLevel:'M',color:{dark:'#17213a',light:'#ffffff'}});result={blob:await canvasBlob(canvas,'image/png'),name:'forma-qr-code.png'};setOutput(result);return;
        }
        if (!files.length || files.some(file => !file.type.startsWith('image/'))) throw Error('Choose supported image files.');
        if(imageMode==='svg'){
          if(files[0].type!=='image/svg+xml'&&!files[0].name.toLowerCase().endsWith('.svg'))throw Error('Choose an SVG file.');const width=Number(svgWidth),height=Number(svgHeight);if(![width,height].every(n=>Number.isInteger(n)&&n>=16&&n<=8192))throw Error('SVG output dimensions must be whole numbers from 16 to 8,192 pixels.');const bitmap=await createImageBitmap(files[0]);const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;const context=canvas.getContext('2d');if(!context){bitmap.close();throw Error('Your browser could not create the PNG.');}if(circleBackground==='solid'){context.fillStyle=circleColor;context.fillRect(0,0,width,height);}const scale=Math.min(width/bitmap.width,height/bitmap.height);const drawWidth=bitmap.width*scale,drawHeight=bitmap.height*scale;context.drawImage(bitmap,(width-drawWidth)/2,(height-drawHeight)/2,drawWidth,drawHeight);bitmap.close();result={blob:await canvasBlob(canvas,'image/png'),name:files[0].name.replace(/\.svg$/i,'')+'.png'};setOutput(result);return;
        }
        if(imageMode==='favicon'){
          const bitmap=await createImageBitmap(files[0]);const JSZip=(await import('jszip')).default;const zip=new JSZip();for(const size of [16,32,48,64,128,180,192,256,512]){const canvas=document.createElement('canvas');canvas.width=size;canvas.height=size;const context=canvas.getContext('2d');if(!context){bitmap.close();throw Error('Your browser could not create the icon set.');}const scale=Math.min(size/bitmap.width,size/bitmap.height);const width=bitmap.width*scale,height=bitmap.height*scale;context.drawImage(bitmap,(size-width)/2,(size-height)/2,width,height);zip.file(`favicon-${size}.png`,await canvasBlob(canvas,'image/png'));}bitmap.close();result={blob:await zip.generateAsync({type:'blob',compression:'DEFLATE'}),name:'favicon-set.zip'};setOutput(result);return;
        }
        if(imageMode==='social'){
          const sizes:Record<string,[number,number]>={square:[1080,1080],story:[1080,1920],landscape:[1200,630]};const [width,height]=sizes[socialSize]??sizes.square;const bitmap=await createImageBitmap(files[0]);const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;const context=canvas.getContext('2d');if(!context){bitmap.close();throw Error('Your browser could not create the social image.');}context.fillStyle=paddingColor;context.fillRect(0,0,width,height);const scale=Math.min(width/bitmap.width,height/bitmap.height);const drawWidth=bitmap.width*scale,drawHeight=bitmap.height*scale;context.drawImage(bitmap,(width-drawWidth)/2,(height-drawHeight)/2,drawWidth,drawHeight);bitmap.close();result={blob:await canvasBlob(canvas,format,quality),name:`social-${socialSize}.${format==='image/png'?'png':format==='image/webp'?'webp':'jpg'}`};setOutput(result);return;
        }
        if(imageMode==='contact'||imageMode==='collage'){
          const collage=imageMode==='collage';const perSheet=collage?6:9;const JSZip=(await import('jszip')).default;const zip=new JSZip();let lastSheet:Blob|null=null;
          for(let start=0;start<files.length;start+=perSheet){const canvas=document.createElement('canvas');canvas.width=1200;canvas.height=900;const ctx=canvas.getContext('2d');if(!ctx)throw Error('Your browser could not create the image sheet.');ctx.fillStyle='#ffffff';ctx.fillRect(0,0,canvas.width,canvas.height);
            for(let offset=0;offset<perSheet&&start+offset<files.length;offset++){const file=files[start+offset];const bitmap=await createImageBitmap(file);const columns=3,cellWidth=400,cellHeight=collage?450:300;const cellX=(offset%columns)*cellWidth;const cellY=Math.floor(offset/columns)*cellHeight;const margin=collage?20:12;const scale=Math.min((cellWidth-margin*2)/bitmap.width,(cellHeight-(collage?margin*2:52))/bitmap.height);const width=bitmap.width*scale;const height=bitmap.height*scale;ctx.drawImage(bitmap,cellX+(cellWidth-width)/2,cellY+margin+(cellHeight-(collage?margin*2:52)-height)/2,width,height);bitmap.close();if(!collage){ctx.fillStyle='#20232b';ctx.font='14px sans-serif';ctx.textAlign='center';ctx.fillText(file.name.slice(0,45),cellX+200,cellY+284,370);}}
            lastSheet=await canvasBlob(canvas,'image/png');if(files.length>perSheet)zip.file(`${collage?'collage':'contact-sheet'}-${Math.floor(start/perSheet)+1}.png`,lastSheet);
          }
          if(files.length>perSheet)result={blob:await zip.generateAsync({type:'blob',compression:'DEFLATE'}),name:collage?'photo-collages.zip':'image-contact-sheets.zip'};else result={blob:lastSheet!,name:collage?'photo-collage.png':'image-contact-sheet.png'};setOutput(result);return;
        }
        if (imageMode === 'to-pdf') {
          const { PDFDocument } = await import('pdf-lib'); const doc = await PDFDocument.create();
          for (const file of files) {
            const bitmap = await createImageBitmap(file); if(bitmap.width*bitmap.height>64_000_000){bitmap.close();throw Error('An image is too large to place in the PDF. Resize it first.');}const canvas = document.createElement('canvas'); canvas.width = bitmap.width; canvas.height = bitmap.height;
            const context = canvas.getContext('2d'); if (!context) { bitmap.close(); throw Error('Your browser could not prepare an image.'); }
            context.drawImage(bitmap,0,0); bitmap.close(); const png = file.type === 'image/png'; const blob = await canvasBlob(canvas,png?'image/png':'image/jpeg',.92); const bytes = await blob.arrayBuffer();
            const image = png ? await doc.embedPng(bytes) : await doc.embedJpg(bytes); const scale = Math.min(1,576/image.width,720/image.height); const page = doc.addPage([612,792]); page.drawImage(image,{x:(612-image.width*scale)/2,y:(792-image.height*scale)/2,width:image.width*scale,height:image.height*scale});
          }
          result={blob:new Blob([Uint8Array.from(await doc.save()).buffer],{type:'application/pdf'}),name:'images.pdf'};
          setOutput(result); return;
        }
        const file = files[0];
        const bitmap = await createImageBitmap(file);
        let cropX = imageMode === 'crop' && crop.x ? Number(crop.x) : 0; let cropY = imageMode === 'crop' && crop.y ? Number(crop.y) : 0;
        let sourceWidth = imageMode === 'crop' && crop.width ? Number(crop.width) : bitmap.width-cropX;
        let sourceHeight = imageMode === 'crop' && crop.height ? Number(crop.height) : bitmap.height-cropY;
        if(imageMode==='circle'){const side=Math.min(bitmap.width,bitmap.height);cropX=Math.floor((bitmap.width-side)/2);cropY=Math.floor((bitmap.height-side)/2);sourceWidth=side;sourceHeight=side;}
        if (![cropX,cropY,sourceWidth,sourceHeight].every(Number.isInteger) || cropX<0 || cropY<0 || sourceWidth<1 || sourceHeight<1 || cropX+sourceWidth>bitmap.width || cropY+sourceHeight>bitmap.height) { bitmap.close(); throw Error(`Crop values must fit within the source image (${bitmap.width} Ã— ${bitmap.height} pixels).`); }
        const requestedWidth = maxWidth ? Number(maxWidth) : sourceWidth;
        const requestedHeight = maxHeight ? Number(maxHeight) : sourceHeight;
        if (![requestedWidth, requestedHeight].every(v => Number.isInteger(v) && v > 0 && v <= 10000)) { bitmap.close(); throw Error('Maximum dimensions must be whole numbers between 1 and 10,000 pixels.'); }
        const scale = Math.min(1, requestedWidth / sourceWidth, requestedHeight / sourceHeight);
        const width = Math.max(1, Math.round(sourceWidth * scale)); const height = Math.max(1, Math.round(sourceHeight * scale));
        if (width * height > 64_000_000) { bitmap.close(); throw Error('The resized image is too large for this browser tab. Choose smaller dimensions.'); }
        const turnsSideways = imageRotation === 90 || imageRotation === 270;
        const rotatedWidth = turnsSideways ? height : width; const rotatedHeight = turnsSideways ? width : height;
        const pad = imageMode === 'padding' ? Number(padding) : 0;
        if (!Number.isInteger(pad) || pad<0 || pad>2000) { bitmap.close(); throw Error('Padding must be a whole number from 0 to 2,000 pixels.'); }
        const canvas = document.createElement('canvas'); canvas.width = rotatedWidth+pad*2; canvas.height = rotatedHeight+pad*2;
        if(canvas.width*canvas.height>64_000_000){bitmap.close();throw Error('The output image is too large for this browser tab. Choose smaller dimensions.');}
        const ctx = canvas.getContext('2d'); if (!ctx) throw Error('Your browser could not prepare the image.');
        if(imageMode==='padding'||imageMode==='circle'&&circleBackground==='solid'||format==='image/jpeg'){ctx.fillStyle=imageMode==='padding'?paddingColor:imageMode==='circle'&&circleBackground==='solid'?circleColor:'#ffffff';ctx.fillRect(0,0,canvas.width,canvas.height);}
        ctx.translate(canvas.width/2,canvas.height/2); ctx.rotate(imageRotation*Math.PI/180);
        if (imageMode==='flip' && flipMode==='horizontal') ctx.scale(-1,1); if (imageMode==='flip' && flipMode==='vertical') ctx.scale(1,-1);
        if(imageMode==='circle'){ctx.beginPath();ctx.arc(0,0,Math.min(width,height)/2,0,Math.PI*2);ctx.clip();}
        if (imageMode==='effects') ctx.filter=imageEffect==='grayscale'?'grayscale(1)':imageEffect==='sepia'?'sepia(1)':'contrast(1.35)';
        ctx.drawImage(bitmap,cropX,cropY,sourceWidth,sourceHeight,-width/2,-height/2,width,height); bitmap.close();
        let blob:Blob;
        if (imageMode==='compress' && format!=='image/png') {
          const goal=Number(targetKb)*1024; if (!Number.isFinite(goal)||goal<10||goal>25000) throw Error('Target file size must be between 10 and 25,000 KB.');
          let low=.04, high=quality; blob=await canvasBlob(canvas,format,high);
          for(let i=0;i<9&&blob.size>goal;i++){const q=(low+high)/2;blob=await canvasBlob(canvas,format,q);if(blob.size>goal)high=q;else low=q;}
          if(blob.size>goal) throw Error('This image cannot reach that target size in the selected format. Try a larger target or JPG/WEBP.');
        } else blob=await canvasBlob(canvas,format,quality);
        result = { blob, name: file.name.replace(/\.[^.]+$/, '') + (format === 'image/webp' ? '.webp' : format === 'image/png' ? '.png' : '.jpg') };
      } else if(tool==='documents'){
        let content='';let source=files[0];let baseName=source?.name??'webpage';
        if(documentMode==='webpage'){let url:URL;try{url=new URL(webpageUrl.trim());}catch{throw Error('Enter a complete webpage URL beginning with https:// or http://.');}if(!['http:','https:'].includes(url.protocol))throw Error('Use an HTTP or HTTPS webpage URL.');const response=await fetch(url,{credentials:'omit',redirect:'follow'});if(!response.ok)throw Error(`The webpage returned HTTP ${response.status}.`);const type=response.headers.get('content-type')??'';if(!type.includes('text/html')&&!type.includes('application/xhtml+xml'))throw Error('That URL did not return an HTML webpage.');const length=Number(response.headers.get('content-length')??0);if(length>10*1024*1024)throw Error('The webpage is larger than 10 MB.');const html=await response.text();if(html.length>10*1024*1024)throw Error('The webpage is larger than 10 MB.');content=htmlToText(html);baseName=url.hostname;}
        else{if(!source)throw Error('Choose a file first.');if(documentMode==='excel'){const sheets=await readXlsx(source);result=await makeWorkbookPdf(source,sheets);setOutput(result);return;}if(documentMode==='word')content=await readDocx(source);else if(documentMode==='powerpoint')content=await readPptx(source);else if(documentMode==='html')content=htmlToText(await source.text());else if(documentMode==='json'){let parsed:unknown;try{parsed=JSON.parse(await source.text());}catch{throw Error('This file does not contain valid JSON.');}content=JSON.stringify(parsed,null,2);}else if(documentMode==='epub')content=await readEpub(source);}
        if(!content.trim())throw Error('No readable text was found in this file.');if(!source)source=new File([content],`${baseName}.html`,{type:'text/html'});result=await makePdf(new File([content],`${baseName.replace(/\.[^.]+$/,'')}.txt`,{type:'text/plain'}),content);
      } else if (tool === 'text') {
        if (!files[0]) throw Error('Choose a .txt file first.'); const content = await files[0].text(); setText(content); result = await makePdf(files[0], content);
      } else if (tool === 'markdown') {
        if(!files[0])throw Error('Choose a Markdown file first.');result=await makeMarkdownPdf(files[0],await files[0].text());
      } else if (tool === 'csv') {
        if (!files[0]) throw Error('Choose a CSV file first.'); result=await makeCsvPdf(files[0]);
      } else {
        const { PDFDocument, degrees, rgb, StandardFonts } = await import('pdf-lib');
        const source = files[0]; if (!source) throw Error('Choose a PDF first.');
        if (operation === 'merge' && files.length < 2) throw Error('Add at least two PDF files to merge.');
        if (operation === 'split') {
          const doc=await PDFDocument.load(await source.arrayBuffer()); const groups=parsePageGroups(pages,doc.getPageCount()); const JSZip=(await import('jszip')).default; const zip=new JSZip();
          for(let i=0;i<groups.length;i++){const part=await PDFDocument.create();for(const page of await part.copyPages(doc,groups[i]))part.addPage(page);const bytes=await part.save();const suffix=groups[i].length===1?String(groups[i][0]+1):`${groups[i][0]+1}-${groups[i].at(-1)!+1}`;zip.file(`${source.name.replace(/\.pdf$/i,'')}-pages-${suffix}.pdf`,bytes);}
          result={blob:await zip.generateAsync({type:'blob',compression:'DEFLATE'}),name:source.name.replace(/\.pdf$/i,'')+'-split.zip'};setOutput(result);return;
        }
        if (operation === 'to-images') {
          const pdfjs=await import('pdfjs-dist');pdfjs.GlobalWorkerOptions.workerSrc=pdfWorker;
          const pdfDocument=await pdfjs.getDocument({data:new Uint8Array(await source.arrayBuffer())}).promise;const selected=pages.trim()?parsePageGroups(pages,pdfDocument.numPages).flat():Array.from({length:pdfDocument.numPages},(_,i)=>i);const JSZip=(await import('jszip')).default;const zip=new JSZip();
          for(const index of selected){const page=await pdfDocument.getPage(index+1);const viewport=page.getViewport({scale:rasterScale});if(viewport.width*viewport.height>50_000_000)throw Error('A rendered page would be too large. Choose a lower image scale.');const canvas=document.createElement('canvas');canvas.width=Math.ceil(viewport.width);canvas.height=Math.ceil(viewport.height);const context=canvas.getContext('2d');if(!context)throw Error('Your browser could not prepare the PDF preview.');await page.render({canvas,canvasContext:context,viewport}).promise;const image=await canvasBlob(canvas,rasterFormat,.9);zip.file(`${source.name.replace(/\.pdf$/i,'')}-page-${String(index+1).padStart(3,'0')}.${rasterFormat==='image/png'?'png':'jpg'}`,image);}
          result={blob:await zip.generateAsync({type:'blob',compression:'DEFLATE'}),name:source.name.replace(/\.pdf$/i,'')+'-images.zip'};setOutput(result);return;
        }
        if (operation === 'contact') {
          const pdfjs=await import('pdfjs-dist');pdfjs.GlobalWorkerOptions.workerSrc=pdfWorker;const inputPdf=await pdfjs.getDocument({data:new Uint8Array(await source.arrayBuffer())}).promise;const selected=selectedPageIndexes(pages,inputPdf.numPages);const sheet=await PDFDocument.create();
          for(let start=0;start<selected.length;start+=9){const page=sheet.addPage([792,612]);for(let offset=0;offset<9&&start+offset<selected.length;offset++){const sourceIndex=selected[start+offset];const pdfPage=await inputPdf.getPage(sourceIndex+1);const viewport=pdfPage.getViewport({scale:.42});const canvas=document.createElement('canvas');canvas.width=Math.ceil(viewport.width);canvas.height=Math.ceil(viewport.height);const context=canvas.getContext('2d');if(!context)throw Error('Your browser could not prepare a PDF page preview.');await pdfPage.render({canvas,canvasContext:context,viewport}).promise;const jpeg=await canvasBlob(canvas,'image/jpeg',.78);const image=await sheet.embedJpg(await jpeg.arrayBuffer());const cellX=20+(offset%3)*250;const cellY=590-Math.floor(offset/3)*190;const scale=Math.min(220/image.width,155/image.height);page.drawImage(image,{x:cellX+(220-image.width*scale)/2,y:cellY-160+(155-image.height*scale)/2,width:image.width*scale,height:image.height*scale});page.drawText(`Page ${sourceIndex+1}`,{x:cellX,y:cellY-176,size:9,font:await sheet.embedFont(StandardFonts.Helvetica),color:rgb(.25,.28,.34)});}}
          result={blob:new Blob([Uint8Array.from(await sheet.save()).buffer],{type:'application/pdf'}),name:source.name.replace(/\.pdf$/i,'')+'-contact-sheet.pdf'};setOutput(result);return;
        }
        if(operation==='extract-text'){
          const pdfjs=await import('pdfjs-dist');pdfjs.GlobalWorkerOptions.workerSrc=pdfWorker;const inputPdf=await pdfjs.getDocument({data:new Uint8Array(await source.arrayBuffer())}).promise;const indexes=selectedPageIndexes(pages,inputPdf.numPages);let extracted='';for(const index of indexes){const page=await inputPdf.getPage(index+1);const content=await page.getTextContent();const text=content.items.map(item=>'str'in item?item.str+('hasEOL'in item&&item.hasEOL?'\n':' '):'').join('').trim();extracted+=`--- Page ${index+1} ---\n${text}\n\n`;}result={blob:new Blob([extracted],{type:'text/plain;charset=utf-8'}),name:source.name.replace(/\.pdf$/i,'')+'.txt'};setOutput(result);return;
        }
        if(operation==='extract-images'){
          const pdfjs=await import('pdfjs-dist');pdfjs.GlobalWorkerOptions.workerSrc=pdfWorker;const inputPdf=await pdfjs.getDocument({data:new Uint8Array(await source.arrayBuffer())}).promise;const indexes=selectedPageIndexes(pages,inputPdf.numPages);const JSZip=(await import('jszip')).default;const zip=new JSZip();const seen=new Set<string>();let imageCount=0;
          for(const pageIndex of indexes){const page=await inputPdf.getPage(pageIndex+1);const ops=await page.getOperatorList();for(let i=0;i<ops.fnArray.length;i++){const op=ops.fnArray[i];const args=ops.argsArray[i] as any[]|null;if(!args)continue;let object:any;let objectId:string|undefined;if(op===pdfjs.OPS.paintImageXObject||op===pdfjs.OPS.paintImageXObjectRepeat){objectId=String(args[0]);if(seen.has(objectId))continue;seen.add(objectId);object=await new Promise((resolve,reject)=>page.objs.get(objectId!,resolve,reject));}else if(op===pdfjs.OPS.paintInlineImageXObject){object=args[0];}else continue;
              const width=Number(object?.width),height=Number(object?.height),data=object?.data as Uint8Array|undefined;if(!data||!width||!height||width*height>25_000_000)continue;const rgba=new Uint8ClampedArray(width*height*4);if(data.length===width*height*4)rgba.set(data);else if(data.length===width*height*3){for(let p=0,j=0;p<data.length;p+=3,j+=4){rgba[j]=data[p];rgba[j+1]=data[p+1];rgba[j+2]=data[p+2];rgba[j+3]=255;}}else if(data.length===width*height){for(let p=0,j=0;p<data.length;p++,j+=4){rgba[j]=rgba[j+1]=rgba[j+2]=data[p];rgba[j+3]=255;}}else if(data.length===Math.ceil(width*height/8)){for(let p=0;p<width*height;p++){const bit=(data[p>>3]>>(7-(p&7)))&1;const value=bit?0:255;const j=p*4;rgba[j]=rgba[j+1]=rgba[j+2]=value;rgba[j+3]=255;}}else continue;
              const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;const context=canvas.getContext('2d');if(!context)continue;context.putImageData(new ImageData(rgba,width,height),0,0);zip.file(`image-${String(++imageCount).padStart(3,'0')}.png`,await canvasBlob(canvas,'image/png'));
            }}
          if(!imageCount)throw Error('No extractable embedded images were found on those pages.');result={blob:await zip.generateAsync({type:'blob',compression:'DEFLATE'}),name:source.name.replace(/\.pdf$/i,'')+'-images.zip'};setOutput(result);return;
        }
        let doc = operation === 'merge' ? await PDFDocument.create() : await PDFDocument.load(await source.arrayBuffer());
        if (operation === 'merge') for (const file of files) { const other = await PDFDocument.load(await file.arrayBuffer()); const copied = await doc.copyPages(other, other.getPageIndices()); copied.forEach(p => doc.addPage(p)); }
        if (operation === 'rotate') doc.getPages().forEach(p => p.setRotation(degrees((p.getRotation().angle + rotation) % 360)));
        if(operation==='rotate-selected'){const indexes=pages.split(',').map(v=>Number.parseInt(v.trim(),10)-1);if(!indexes.length||indexes.some(i=>!Number.isInteger(i)||i<0||i>=doc.getPageCount())||new Set(indexes).size!==indexes.length)throw Error(`Enter distinct page numbers from 1 to ${doc.getPageCount()}.`);for(const i of indexes){const page=doc.getPage(i);page.setRotation(degrees((page.getRotation().angle+rotation)%360));}}
        if(operation==='blank'){const position=Number(insertBefore);if(!Number.isInteger(position)||position<1||position>doc.getPageCount()+1)throw Error(`Choose an insertion position from 1 to ${doc.getPageCount()+1}.`);let width=612,height=792;if(blankPageSize==='a4'){width=595.28;height=841.89;}if(blankPageSize==='custom'){width=Number(customPageWidth);height=Number(customPageHeight);if(![width,height].every(n=>Number.isFinite(n)&&n>=72&&n<=14400))throw Error('Custom page dimensions must be between 72 and 14,400 points.');}doc.insertPage(position-1,[width,height]);}
        if(operation==='page-size'){let width=612,height=792;if(targetPageSize==='a4'){width=595.28;height=841.89;}if(targetPageSize==='custom'){width=Number(customPageWidth);height=Number(customPageHeight);if(![width,height].every(n=>Number.isFinite(n)&&n>=72&&n<=14400))throw Error('Custom page dimensions must be between 72 and 14,400 points.');}for(const page of doc.getPages()){const old=page.getSize();const scale=Math.min(width/old.width,height/old.height);page.scaleContent(scale,scale);page.translateContent((width-old.width*scale)/2,(height-old.height*scale)/2);page.setSize(width,height);}}
        if(operation==='border'){const margin=Number(borderMargin);const line=Number(borderWidth);if(!Number.isFinite(margin)||margin<0||!Number.isFinite(line)||line<.25||line>20)throw Error('Use a non-negative border margin and a line weight from 0.25 to 20 points.');const hex=borderColor.replace('#','');const color=rgb(parseInt(hex.slice(0,2),16)/255,parseInt(hex.slice(2,4),16)/255,parseInt(hex.slice(4,6),16)/255);for(const page of doc.getPages()){const {width,height}=page.getSize();if(margin*2>=Math.min(width,height))throw Error('The border margin is too large for this page.');page.drawRectangle({x:margin,y:margin,width:width-2*margin,height:height-2*margin,borderColor:color,borderWidth:line});}}
        if(operation==='header-footer'){const label=(headerFooterMode==='header'?headerText:footerText).trim();if(!label)throw Error('Enter the header or footer text first.');if(label.length>120)throw Error('Keep header and footer text to 120 characters or fewer.');const font=await doc.embedFont(StandardFonts.Helvetica);const printable=label.replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');for(const page of doc.getPages()){const {width,height}=page.getSize();const size=10;page.drawText(printable,{x:(width-font.widthOfTextAtSize(printable,size))/2,y:headerFooterMode==='header'?height-24:18,size,font,color:rgb(.28,.3,.35)});}}
        if (operation === 'watermark') {
          const label = watermarkText.trim(); if (!label) throw Error('Enter watermark text first.');
          if (label.length > 100) throw Error('Keep watermark text to 100 characters or fewer.');
          const font = await doc.embedFont(StandardFonts.HelveticaBold);
          for (const page of doc.getPages()) { const { width, height } = page.getSize(); const size = Math.max(8, Math.min(48, width * .8 / Math.max(1, font.widthOfTextAtSize(label, 1)))); const textWidth = font.widthOfTextAtSize(label, size); page.drawText(label, { x: Math.max(8, (width - textWidth) / 2), y: height / 2, size, font, color: rgb(.45,.48,.54), opacity: .24, rotate: degrees(-35) }); }
        }
        if (operation === 'number') {
          const font = await doc.embedFont(StandardFonts.Helvetica); const count = doc.getPageCount();
          doc.getPages().forEach((page, i) => { const { width } = page.getSize(); const label = `${i + 1} / ${count}`; const size = 10; page.drawText(label, { x: (width - font.widthOfTextAtSize(label, size)) / 2, y: 20, size, font, color: rgb(.35,.37,.41) }); });
        }
        if(operation==='signature'||operation==='logo'){
          const dataUrl=operation==='signature'?signatureData:logoData;if(!dataUrl)throw Error(operation==='signature'?'Draw or upload a signature first.':'Choose a logo image first.');const embedded=await doc.embedPng(await fetch(dataUrl).then(response=>response.arrayBuffer()));const indexes=selectedPageIndexes(pages,doc.getPageCount());const x=Number(pdfX),y=Number(pdfY),boxWidth=Number(pdfWidth),boxHeight=Number(pdfHeight);if(![x,y,boxWidth,boxHeight].every(Number.isFinite)||x<0||y<0||boxWidth<=0||boxHeight<=0)throw Error('Enter a valid position and positive image size in points.');for(const index of indexes){const page=doc.getPage(index);const {width,height}=page.getSize();const scale=Math.min(boxWidth/embedded.width,boxHeight/embedded.height,(width-x)/embedded.width,(height-y)/embedded.height);if(scale<=0)throw Error('The image position is outside the page.');page.drawImage(embedded,{x,y,width:embedded.width*scale,height:embedded.height*scale});}
        }
        if(operation==='annotate'||operation==='redact'){
          const indexes=selectedPageIndexes(pages,doc.getPageCount());const x=Number(pdfX),y=Number(pdfY),width=Number(pdfWidth),height=Number(pdfHeight);if(![x,y,width,height].every(Number.isFinite)||x<0||y<0||width<=0||height<=0)throw Error('Enter a valid annotation position and size in points.');const hex=(operation==='redact'?'#000000':annotationColor).replace('#','');const color=rgb(parseInt(hex.slice(0,2),16)/255,parseInt(hex.slice(2,4),16)/255,parseInt(hex.slice(4,6),16)/255);const font=await doc.embedFont(StandardFonts.Helvetica);for(const index of indexes){const page=doc.getPage(index);const size=page.getSize();if(x+width>size.width||y+height>size.height)throw Error(`Annotation must fit within page ${index+1}.`);if(operation==='redact'||annotationKind==='highlight')page.drawRectangle({x,y,width,height,color,opacity:operation==='redact'?1:.38});else if(annotationKind==='rectangle')page.drawRectangle({x,y,width,height,borderColor:color,borderWidth:2});else if(annotationKind==='line')page.drawLine({start:{x,y},end:{x:x+width,y:y+height},thickness:2,color});else{const value=annotationText.trim().replace(/[^\x20-\x7E\xA0-\xFF]/g,'?');if(!value)throw Error('Enter annotation text first.');page.drawText(value,{x,y,size:12,font,color,maxWidth:width});}}
        }
        if (operation === 'extract') {
          const indexes = pages.split(',').map(v => Number.parseInt(v.trim(), 10) - 1);
          if (!indexes.length || indexes.some(i => !Number.isInteger(i) || i < 0 || i >= doc.getPageCount())) throw Error(`Enter page numbers from 1 to ${doc.getPageCount()}, separated by commas.`);
          const out = await PDFDocument.create(); for (const i of indexes) out.addPage((await out.copyPages(doc, [i]))[0]);
          result = { blob: new Blob([Uint8Array.from(await out.save()).buffer], { type: 'application/pdf' }), name: source.name.replace(/\.pdf$/i, '') + '-pages.pdf' };
          setOutput(result); return;
        }
        if (operation === 'delete') {
          const indexes = pages.split(',').map(v => Number.parseInt(v.trim(), 10) - 1);
          if (!indexes.length || indexes.some(i => !Number.isInteger(i) || i < 0 || i >= doc.getPageCount()) || new Set(indexes).size !== indexes.length) throw Error(`Enter distinct page numbers from 1 to ${doc.getPageCount()}, separated by commas.`);
          if (indexes.length >= doc.getPageCount()) throw Error('Keep at least one page in the PDF.');
          for (const index of [...indexes].sort((a,b) => b-a)) doc.removePage(index);
        }
        if (operation === 'reorder') {
          const indexes = pages.split(',').map(v => Number.parseInt(v.trim(), 10) - 1);
          if (indexes.length !== doc.getPageCount() || indexes.some(i => !Number.isInteger(i) || i < 0 || i >= doc.getPageCount()) || new Set(indexes).size !== doc.getPageCount()) throw Error(`Enter every page exactly once, from 1 to ${doc.getPageCount()}, in the order you want (for example: 3, 1, 2).`);
          const reordered = await PDFDocument.create();
          for (const index of indexes) reordered.addPage((await reordered.copyPages(doc, [index]))[0]);
          doc = reordered;
        }
        const suffixes:Record<string,string>={merge:'',rotate:'-rotated',delete:'-edited',reorder:'-reordered',watermark:'-watermarked',number:'-numbered','rotate-selected':'-rotated-pages',blank:'-blank-page','page-size':'-resized-pages',border:'-bordered','header-footer':'-labeled'};const suffix=suffixes[operation]??'-edited';
        result = { blob: new Blob([Uint8Array.from(await doc.save()).buffer], { type: 'application/pdf' }), name: operation === 'merge' ? 'merged.pdf' : source.name.replace(/\.pdf$/i, '') + suffix + '.pdf' };
      }
      setOutput(result);
    } catch (e) { setError(e instanceof Error ? e.message : 'Something went wrong. Please try another file.'); }
    finally { setBusy(false); }
  }, [annotationColor, annotationKind, annotationText, borderColor, borderMargin, borderWidth, blankPageSize, circleBackground, circleColor, crop, customPageHeight, customPageWidth, documentMode, files, flipMode, footerText, format, headerFooterMode, headerText, imageEffect, imageMode, imageRotation, insertBefore, logoData, maxHeight, maxWidth, operation, padding, paddingColor, pages, pdfHeight, pdfWidth, pdfX, pdfY, quality, qrText, rasterFormat, rasterScale, rotation, signatureData, socialSize, svgHeight, svgWidth, targetKb, targetPageSize, tool, watermarkText, webpageUrl]);
  const valid=tool==='image'&&imageMode==='qr'?qrText.trim().length>0:tool==='pdf'&&operation==='signature'?files.length>0&&Boolean(signatureData):tool==='pdf'&&operation==='logo'?files.length>0&&Boolean(logoData):tool==='documents'&&documentMode==='webpage'?webpageUrl.trim().length>0:files.length>0;
  return <div className="site">
    <header className="topbar"><a className="brand" href="#home" onClick={clear}><span className="brand-mark">f</span><span>forma</span></a><nav><a href="#tools">Tools</a><a href="#privacy">Privacy</a><a href="#faq">FAQ</a></nav><a className="head-cta" href="#tools">Start converting <span>â†—</span></a></header>
    <main id="home">
      <section className="hero"><div className="hero-copy"><h1>Good tools.<br/><em>Your files stay yours.</em></h1><p>Convert images and work with PDFs, right in your browser. Your files never leave your device.</p><a className="primary" href="#tools">Choose a tool <span>â†“</span></a><div className="micro"><span className="lock">âŒ‘</span> Private by design <i/> No account needed</div></div>
        <div className="hero-art" aria-hidden="true"><div className="art-sheet back"><b>JPG</b><span>IMAGE<br/>FILE</span></div><div className="art-sheet front"><div className="art-fold"/><span className="art-mini">FORMA / 01</span><strong>Made<br/>to move.</strong><div className="art-line"/><small>YOUR WORK<br/>STAYS YOURS</small></div><div className="art-circle">â†—</div><div className="art-note">A little less friction<br/>goes a long way.</div></div>
      </section>
      <section id="tools" className="work"><div className="section-head"><div><span className="number">01 / YOUR WORKSPACE</span><h2>What are we making?</h2></div><span className="local-note"><span/> Runs locally in your browser</span></div>
        <div className="workspace"><aside className="tool-list"><span className="rail-label">PICK A TOOL</span>
          <button className={tool==='image'?'active':''} onClick={()=>choose('image')}><span className="tool-icon">â–§</span><span><b>Image tools</b><small>Convert Â· edit Â· compress</small></span><i>â†—</i></button>
          <button className={tool==='pdf'?'active':''} onClick={()=>choose('pdf')}><span className="tool-icon">â–¤</span><span><b>PDF tools</b><small>Pages Â· watermark Â· export</small></span><i>â†—</i></button>
          <button className={tool==='text'?'active':''} onClick={()=>choose('text')}><span className="tool-icon">T</span><span><b>Text to PDF</b><small>Simple, clean, ready</small></span><i>â†—</i></button>
          <button className={tool==='csv'?'active':''} onClick={()=>choose('csv')}><span className="tool-icon">â–¤</span><span><b>CSV to PDF</b><small>Tables, kept in rows</small></span><i>â†—</i></button>
          <button className={tool==='markdown'?'active':''} onClick={()=>choose('markdown')}><span className="tool-icon">Mâ†“</span><span><b>Markdown to PDF</b><small>Headings, lists, code</small></span><i>â†—</i></button>
          <button className={tool==='documents'?'active':''} onClick={()=>choose('documents')}><span className="tool-icon">D</span><span><b>More to PDF</b><small>Office, web, JSON, EPUB</small></span><i>→</i></button>
          <div className="tool-aside">Files are processed in memory and are never uploaded.</div></aside>
        <div className="editor"><div className="editor-title"><div><span className="number">{tool==='image'?'IMAGE TOOLS':tool==='pdf'?'PDF TOOLS':tool==='text'?'TEXT TO PDF':tool==='csv'?'CSV TO PDF':tool==='markdown'?'MARKDOWN TO PDF':'DOCUMENT CONVERSION'}</span><h3>{tool==='image'?'Small fixes, one place.':tool==='pdf'?'A few useful PDF things.':tool==='text'?'A text file, beautifully simple.':tool==='csv'?'A spreadsheet, ready to share.':tool==='markdown'?'Format your notes for the page.':'Office files, web pages, and more.'}</h3></div><span className="step-count">PRIVATE Â· LOCAL</span></div>
          {tool==='documents'&&<div className="controls image-mode-controls document-mode-controls">{[['excel','Excel to PDF'],['word','Word to PDF'],['powerpoint','PowerPoint to PDF'],['html','HTML to PDF'],['webpage','Webpage to PDF'],['json','JSON to PDF'],['epub','EPUB to PDF']].map(([value,label])=><button key={value} className={documentMode===value?'selected':''} onClick={()=>{setDocumentMode(value as DocumentMode);clear();setWebpageUrl('')}}>{label}</button>)}</div>}
          {tool==='image'&&<div className="controls image-mode-controls">{[['convert','Convert format'],['to-pdf','Images to PDF'],['crop','Crop image'],['flip','Flip image'],['effects','Grayscale / sepia'],['compress','Compress image'],['padding','Add padding'],['metadata','Remove metadata'],['contact','Image contact sheet'],['circle','Circular image'],['qr','QR code'],['collage','Photo collage'],['favicon','Favicon set'],['social','Social image'],['svg','SVG to PNG']].map(([value,label])=><button key={value} className={imageMode===value?'selected':''} onClick={()=>{setImageMode(value as ImageMode);clear()}}>{label}</button>)}</div>}
          {tool==='image'&&<div className="controls">
            {!['to-pdf','qr','contact','collage','favicon','svg','social'].includes(imageMode)&&<label>Save as<select value={format} onChange={e=>setFormat(e.target.value)}><option value="image/jpeg">JPG</option><option value="image/png">PNG</option><option value="image/webp">WEBP</option></select></label>}
            {imageMode==='convert'&&<><label>Max width<input inputMode="numeric" type="number" min="1" max="10000" placeholder="Original" value={maxWidth} onChange={e=>setMaxWidth(e.target.value)}/></label><label>Max height<input inputMode="numeric" type="number" min="1" max="10000" placeholder="Original" value={maxHeight} onChange={e=>setMaxHeight(e.target.value)}/></label><label>Rotate image<select value={imageRotation} onChange={e=>setImageRotation(Number(e.target.value))}><option value="0">No rotation</option><option value="90">90Â° clockwise</option><option value="180">180Â°</option><option value="270">90Â° counter-clockwise</option></select></label></>}
            {imageMode==='crop'&&<><label>Left (px)<input type="number" min="0" value={crop.x} placeholder="0" onChange={e=>setCrop({...crop,x:e.target.value})}/></label><label>Top (px)<input type="number" min="0" value={crop.y} placeholder="0" onChange={e=>setCrop({...crop,y:e.target.value})}/></label><label>Width (px)<input type="number" min="1" value={crop.width} placeholder="To edge" onChange={e=>setCrop({...crop,width:e.target.value})}/></label><label>Height (px)<input type="number" min="1" value={crop.height} placeholder="To edge" onChange={e=>setCrop({...crop,height:e.target.value})}/></label></>}
            {imageMode==='flip'&&<label>Direction<select value={flipMode} onChange={e=>setFlipMode(e.target.value)}><option value="horizontal">Horizontal</option><option value="vertical">Vertical</option></select></label>}
            {imageMode==='effects'&&<label>Effect<select value={imageEffect} onChange={e=>setImageEffect(e.target.value)}><option value="grayscale">Grayscale</option><option value="sepia">Sepia</option><option value="contrast">High contrast</option></select></label>}
            {imageMode==='padding'&&<><label>Padding (px)<input type="number" min="0" max="2000" value={padding} onChange={e=>setPadding(e.target.value)}/></label><label>Background<input type="color" value={paddingColor} onChange={e=>setPaddingColor(e.target.value)}/></label></>}
            {imageMode==='circle'&&<><label>Outside the circle<select value={circleBackground} onChange={e=>setCircleBackground(e.target.value)}><option value="transparent">Transparent</option><option value="solid">Solid color</option></select></label>{circleBackground==='solid'&&<label>Background<input type="color" value={circleColor} onChange={e=>setCircleColor(e.target.value)}/></label>}</>}
            {imageMode==='social'&&<><label>Canvas preset<select value={socialSize} onChange={e=>setSocialSize(e.target.value)}><option value="square">Square Â· 1080 Ã— 1080</option><option value="story">Story Â· 1080 Ã— 1920</option><option value="landscape">Landscape Â· 1200 Ã— 630</option></select></label><label>Padding color<input type="color" value={paddingColor} onChange={e=>setPaddingColor(e.target.value)}/></label><label>Format<select value={format} onChange={e=>setFormat(e.target.value)}><option value="image/jpeg">JPG</option><option value="image/png">PNG</option><option value="image/webp">WEBP</option></select></label></>}
            {imageMode==='svg'&&<><label>Width (px)<input type="number" min="16" max="8192" value={svgWidth} onChange={e=>setSvgWidth(e.target.value)}/></label><label>Height (px)<input type="number" min="16" max="8192" value={svgHeight} onChange={e=>setSvgHeight(e.target.value)}/></label><label>Background<select value={circleBackground} onChange={e=>setCircleBackground(e.target.value)}><option value="transparent">Transparent</option><option value="solid">Solid color</option></select></label>{circleBackground==='solid'&&<label>Background<input type="color" value={circleColor} onChange={e=>setCircleColor(e.target.value)}/></label>}</>}
            {imageMode==='qr'&&<label className="wide-control">Text or URL<input value={qrText} maxLength={1800} placeholder="https://example.com" onChange={e=>setQrText(e.target.value)}/></label>}
            {imageMode==='compress'&&format!=='image/png'&&<label>Target size (KB)<input type="number" min="10" max="25000" value={targetKb} onChange={e=>setTargetKb(e.target.value)}/></label>}
            {(imageMode==='compress'||imageMode==='convert')&&format!=='image/png'&&<label className="quality">Quality <span>{Math.round(quality*100)}%</span><input type="range" min=".35" max="1" step=".01" value={quality} onChange={e=>setQuality(Number(e.target.value))}/></label>}
            {imageMode==='compress'&&format==='image/png'&&<span className="under">Use JPG or WEBP to set a target file size.</span>}
          </div>}
          {tool==='pdf'&&<div className="operation-tabs">{[['merge','Merge PDFs'],['rotate','Rotate pages'],['rotate-selected','Rotate selected'],['extract','Extract pages'],['delete','Delete pages'],['reorder','Reorder pages'],['blank','Insert blank page'],['page-size','Page size'],['border','Page border'],['header-footer','Header / footer'],['watermark','Watermark'],['number','Page numbers'],['split','Split PDF'],['to-images','PDF to images'],['contact','Contact sheet'],['signature','Signature'],['logo','Add logo'],['annotate','Annotate'],['redact','Visual cover'],['extract-text','Extract text'],['extract-images','Extract images']].map(([value,label])=><button key={value} className={operation===value?'selected':''} onClick={()=>{setOperation(value);setPages(['to-images','contact','split','signature','logo','annotate','redact','extract-text','extract-images'].includes(value)?'':'1');clear()}}>{label}</button>)}</div>}
          {tool==='pdf'&&<div className="controls">
            {['rotate','rotate-selected'].includes(operation)&&<label>{operation==='rotate-selected'?'Turn selected pages':'Turn every page'}<select value={rotation} onChange={e=>setRotation(Number(e.target.value))}><option value="90">90Â° clockwise</option><option value="180">180Â°</option><option value="270">90Â° counter-clockwise</option></select></label>}
            {operation==='rotate-selected'&&<label>Page numbers<input value={pages} onChange={e=>setPages(e.target.value)} placeholder="2, 4, 6"/></label>}
            {operation==='watermark'&&<label>Watermark text<input value={watermarkText} maxLength={100} onChange={e=>setWatermarkText(e.target.value)} placeholder="CONFIDENTIAL"/></label>}
            {['signature','logo'].includes(operation)&&<><label>Pages (blank = all)<input value={pages} onChange={e=>setPages(e.target.value)} placeholder="1, 3, 5"/></label><label>Left (pt)<input type="number" min="0" value={pdfX} onChange={e=>setPdfX(e.target.value)}/></label><label>Bottom (pt)<input type="number" min="0" value={pdfY} onChange={e=>setPdfY(e.target.value)}/></label><label>Max width (pt)<input type="number" min="1" value={pdfWidth} onChange={e=>setPdfWidth(e.target.value)}/></label><label>Max height (pt)<input type="number" min="1" value={pdfHeight} onChange={e=>setPdfHeight(e.target.value)}/></label></>}
            {['annotate','redact'].includes(operation)&&<><label>Pages (blank = all)<input value={pages} onChange={e=>setPages(e.target.value)} placeholder="1, 3, 5"/></label><label>Left (pt)<input type="number" min="0" value={pdfX} onChange={e=>setPdfX(e.target.value)}/></label><label>Bottom (pt)<input type="number" min="0" value={pdfY} onChange={e=>setPdfY(e.target.value)}/></label><label>Width (pt)<input type="number" min="1" value={pdfWidth} onChange={e=>setPdfWidth(e.target.value)}/></label><label>Height (pt)<input type="number" min="1" value={pdfHeight} onChange={e=>setPdfHeight(e.target.value)}/></label>{operation==='annotate'&&<><label>Mark<select value={annotationKind} onChange={e=>setAnnotationKind(e.target.value)}><option value="text">Text note</option><option value="highlight">Highlight</option><option value="rectangle">Rectangle</option><option value="line">Line</option></select></label>{annotationKind==='text'&&<label>Note text<input value={annotationText} onChange={e=>setAnnotationText(e.target.value)}/></label>}<label>Color<input type="color" value={annotationColor} onChange={e=>setAnnotationColor(e.target.value)}/></label></>}</>}
            {['extract-text','extract-images','contact'].includes(operation)&&<label>Pages (blank = all)<input value={pages} onChange={e=>setPages(e.target.value)} placeholder="1, 3, 5"/></label>}
            {operation==='blank'&&<><label>Insert before page<input type="number" min="1" value={insertBefore} onChange={e=>setInsertBefore(e.target.value)}/></label><label>Blank page size<select value={blankPageSize} onChange={e=>setBlankPageSize(e.target.value)}><option value="letter">Letter</option><option value="a4">A4</option><option value="custom">Custom</option></select></label></>}
            {operation==='page-size'&&<label>Resize every page to<select value={targetPageSize} onChange={e=>setTargetPageSize(e.target.value)}><option value="letter">Letter</option><option value="a4">A4</option><option value="custom">Custom</option></select></label>}
            {['blank','page-size'].includes(operation)&&((operation==='blank'&&blankPageSize==='custom')||(operation==='page-size'&&targetPageSize==='custom'))&&<><label>Width (pt)<input type="number" min="72" max="14400" value={customPageWidth} onChange={e=>setCustomPageWidth(e.target.value)}/></label><label>Height (pt)<input type="number" min="72" max="14400" value={customPageHeight} onChange={e=>setCustomPageHeight(e.target.value)}/></label></>}
            {operation==='border'&&<><label>Margin (pt)<input type="number" min="0" value={borderMargin} onChange={e=>setBorderMargin(e.target.value)}/></label><label>Line weight (pt)<input type="number" min=".25" max="20" step=".25" value={borderWidth} onChange={e=>setBorderWidth(e.target.value)}/></label><label>Border color<input type="color" value={borderColor} onChange={e=>setBorderColor(e.target.value)}/></label></>}
            {operation==='header-footer'&&<><label>Placement<select value={headerFooterMode} onChange={e=>setHeaderFooterMode(e.target.value)}><option value="header">Header</option><option value="footer">Footer</option></select></label><label className="wide-control">Text<input value={headerFooterMode==='header'?headerText:footerText} maxLength={120} onChange={e=>headerFooterMode==='header'?setHeaderText(e.target.value):setFooterText(e.target.value)} placeholder="Document title"/></label></>}
            {['extract','delete','reorder','split','to-images'].includes(operation)&&<label className="wide-control">{operation==='extract'?'Page numbers':operation==='delete'?'Delete page numbers':operation==='reorder'?'New page order':operation==='split'?'Page ranges (blank = one PDF per page)':'Pages to export (blank = all)'}<input value={pages} onChange={e=>setPages(e.target.value)} placeholder={operation==='reorder'?'3, 1, 2':operation==='split'?'1-3, 5, 8-9':'1, 3, 5'}/></label>}
            {operation==='to-images'&&<><label>Image format<select value={rasterFormat} onChange={e=>setRasterFormat(e.target.value)}><option value="image/jpeg">JPG</option><option value="image/png">PNG</option></select></label><label>Render scale<select value={rasterScale} onChange={e=>setRasterScale(Number(e.target.value))}><option value="1">1Ã—</option><option value="1.5">1.5Ã—</option><option value="2">2Ã—</option></select></label></>}
          </div>}
          {tool==='pdf'&&operation==='redact'&&<p className="privacy-note" role="note">Visual cover only: this adds a black rectangle. It does not remove the covered text from the PDF.</p>}
          {tool==='pdf'&&operation==='signature'&&<div className="signature-editor"><div className="signature-heading"><b>Add your signature</b><span>{signatureData?'Signature ready':'Draw below or choose an image'}</span></div><div className="signature-actions"><button className={signatureSource==='draw'?'active':''} onClick={()=>{setSignatureSource('draw');setSignatureData('');if(signaturePad.current){const c=signaturePad.current;c.getContext('2d')?.clearRect(0,0,c.width,c.height)}}}>Draw signature</button><button className={signatureSource==='upload'?'active':''} onClick={()=>{setSignatureSource('upload');signatureUpload.current?.click()}}>Upload image</button><button onClick={()=>{setSignatureData('');if(signaturePad.current){const c=signaturePad.current;c.getContext('2d')?.clearRect(0,0,c.width,c.height)}}}>Clear</button><input ref={signatureUpload} className="hidden-file" type="file" accept="image/png,image/jpeg,image/webp" onChange={async e=>{const f=e.target.files?.[0];if(f){try{setSignatureData(await imageAsPngDataUrl(f));setSignatureSource('upload');setError('')}catch(error){setError(error instanceof Error?error.message:'Could not read signature image.')}}}}/></div>{signatureSource==='draw'?<canvas ref={signaturePad} className="signature-pad" width="640" height="180" aria-label="Draw signature" onPointerDown={beginSignature} onPointerMove={drawSignature} onPointerUp={finishSignature} onPointerCancel={finishSignature}/>:<button className="signature-upload" onClick={()=>signatureUpload.current?.click()}>{signatureData?'Replace signature image':'Choose a transparent PNG or image'}</button>}</div>}
          {tool==='pdf'&&operation==='logo'&&<div className="signature-editor"><div className="signature-heading"><b>Logo image</b><span>{logoData?'Logo ready':'PNG, JPG, or WEBP'}</span></div><button className="signature-upload" onClick={()=>logoUpload.current?.click()}>{logoData?'Replace logo image':'Choose logo image'}</button><input ref={logoUpload} className="hidden-file" type="file" accept="image/png,image/jpeg,image/webp" onChange={async e=>{const f=e.target.files?.[0];if(f){try{setLogoData(await imageAsPngDataUrl(f));setError('')}catch(error){setError(error instanceof Error?error.message:'Could not read logo image.')}}}}/></div>}
          {tool==='documents'&&documentMode==='webpage'&&<div className="controls"><label className="wide-control">Webpage URL<input type="url" value={webpageUrl} onChange={e=>setWebpageUrl(e.target.value)} placeholder="https://example.com" autoComplete="url"/></label></div>}
          {!(tool==='image'&&imageMode==='qr')&&!(tool==='documents'&&documentMode==='webpage')&&<div className="drop" onDragOver={e=>e.preventDefault()} onDrop={e=>{e.preventDefault();addFiles(e.dataTransfer.files)}} onClick={()=>input.current?.click()} role="button" tabIndex={0} onKeyDown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();input.current?.click()}}}><input ref={input} type="file" accept={accept} multiple={(tool==='pdf'&&operation==='merge')||(tool==='image'&&['to-pdf','contact','collage'].includes(imageMode))} onChange={e=>addFiles(e.target.files)}/><span className="upload-mark">â†‘</span><b>{files.length?`${files.length} file${files.length===1?'':'s'} selected`:'Drop your file here'}</b><span>or <u>browse files</u> <small>Â· {tool==='image'?['to-pdf','contact','collage'].includes(imageMode)?'choose images':imageMode==='svg'?'choose an SVG':'choose an image':tool==='pdf'?'choose a PDF':tool==='csv'?'choose a CSV':tool==='markdown'?'choose Markdown':tool==='documents'?documentMode==='excel'?'choose .xlsx':documentMode==='word'?'choose .docx':documentMode==='powerpoint'?'choose .pptx':documentMode==='html'?'choose .html':documentMode==='json'?'choose .json':'choose .epub':'choose a text file'} Â· 25 MB each</small></span></div>}
          {!!files.length&&<div className="file-row"><span className="file-badge">{tool==='image'?'IMG':tool==='text'?'TXT':tool==='csv'?'CSV':tool==='markdown'?'MD':tool==='documents'?documentMode.toUpperCase():'PDF'}</span><span className="file-name">{files.map(f=>f.name).join(' Â· ')}</span><span className="file-size">{(files.reduce((n,f)=>n+f.size,0)/1024/1024).toFixed(2)} MB</span><button className="remove" aria-label="Remove files" onClick={e=>{e.stopPropagation();clear()}}>Ã—</button></div>}
          {tool==='text'&&text&&<p className="text-preview">Preview: {text.slice(0,100)}{text.length>100?'â€¦':''}</p>}
          {error&&<p className="error" role="alert">{error}</p>}
          {output?<div className="result"><span className="success-mark">âœ“</span><div><b>Your file is ready.</b><small>{output.name} Â· {(output.blob.size/1024).toFixed(0)} KB</small></div></div>:<button className="convert" disabled={!valid||busy} onClick={convert}>{busy?'Workingâ€¦':tool==='image'?imageMode==='qr'?'Create QR code':imageMode==='to-pdf'?'Create PDF':imageMode==='contact'?'Make contact sheet':imageMode==='collage'?'Make photo collage':imageMode==='favicon'?'Create favicon set':imageMode==='social'?'Create social image':imageMode==='svg'?'Convert SVG to PNG':'Process image':tool==='pdf'?operation==='signature'?'Add signature':operation==='logo'?'Add logo':operation==='annotate'?'Add annotation':operation==='redact'?'Add visual cover':operation==='extract-text'?'Extract text':operation==='extract-images'?'Extract images':operation==='contact'?'Create contact sheet':operation==='rotate-selected'?'Rotate selected pages':operation==='blank'?'Insert blank page':operation==='page-size'?'Set page size':operation==='border'?'Add page border':operation==='header-footer'?'Add header / footer':operation==='watermark'?'Add watermark':operation==='number'?'Add page numbers':operation==='split'?'Split PDF':operation==='to-images'?'Convert to images':operation==='extract'?'Extract pages':operation==='delete'?'Delete pages':operation==='reorder'?'Reorder pages':'Process PDF':tool==='text'?'Create PDF':tool==='csv'?'Create table PDF':tool==='markdown'?'Format Markdown':tool==='documents'?'Create PDF':'Create PDF'} <span>â†—</span></button>}
          {output&&previewUrl&&<section className="output-preview" aria-label={output.blob.type==='application/pdf'?'PDF preview':'Image preview'}><div className="preview-heading"><b>{output.blob.type==='application/pdf'?'PDF preview':output.name.startsWith('forma-qr-code')?'QR code preview':'Image preview'}</b><span>Review the result before downloading</span></div>{output.blob.type==='application/pdf'?<iframe src={previewUrl} title="PDF preview"/>:<img src={previewUrl} alt={output.name.startsWith('forma-qr-code')?'Generated QR code preview':`${output.name} preview`}/>}</section>}
          {output&&<button className="convert download-output" onClick={()=>download(output)}>Download result<span>↓</span></button>}
          <p className="under">{tool==='image'?imageMode==='to-pdf'?'Each image becomes a page in one PDF.':imageMode==='crop'?'Enter the crop rectangle in source image pixels.':imageMode==='contact'?'Images are arranged in a labeled 3 Ã— 3 grid. Larger sets become a ZIP of sheets.':imageMode==='collage'?'Images are arranged in a simple 3-column collage; larger sets download as a ZIP of sheets.':imageMode==='favicon'?'Creates common icon sizes and bundles them in a ZIP.':imageMode==='social'?'Fits the image inside a selected canvas with a solid background and padding.':imageMode==='svg'?'Converts the SVG to a PNG at the selected dimensions.':imageMode==='circle'?'The center square of your image is clipped into a circle.':imageMode==='qr'?'QR codes are generated locally. Check the code with your phone before sharing.':'Image processing stays in this browser tab.':tool==='pdf'?operation==='redact'?'Visual cover only: black blocks do not remove covered text or data. PDF processing stays on your device.':operation==='extract-text'?'Extracts selectable text locally; scanned pages without text may produce empty output.':operation==='extract-images'?'Extracts supported embedded images into a ZIP locally.':'PDF processing stays on your device. Split and image export download as ZIP files.':tool==='csv'?'CSV rows are laid out in a paginated PDF table.':tool==='markdown'?'Headings, lists, blockquotes, and fenced code blocks are formatted in the PDF.':tool==='documents'?documentMode==='webpage'?'Fetches the page directly from your browser; some sites block cross-origin access. Only readable page text and simple tables are included.':documentMode==='excel'?'Converts XLSX worksheets to paginated tables; formulas appear as their saved values.':documentMode==='word'?'Converts DOCX paragraphs and tables to a simple PDF; complex formatting and images are not preserved.':documentMode==='powerpoint'?'Creates a PDF from slide text; slide layouts, images, and charts are not preserved.':documentMode==='epub'?'Converts EPUB chapter text in reading order; illustrations and exact ebook styling are not preserved.':'Converts readable text locally; original styling may not be preserved.':'Your text stays in this tab and is laid out on standard letter-size pages.'}</p>
        </div></div>
      </section>
      <section className="privacy" id="privacy"><div className="privacy-symbol">âŒ‘</div><div><span className="number">02 / A NOTE ON PRIVACY</span><h2>Private should be<br/><em>the default.</em></h2></div><div className="privacy-body"><p>Your files are read and converted in this browser tab. Forma does not send them to a server, keep a copy, or ask you to create an account.</p><p>When you close or refresh the tab, the working files are cleared. Downloads are saved only when you ask your browser to save them.</p></div></section>
      <section className="faq" id="faq"><div><span className="number">03 / THE PRACTICAL BITS</span><h2>A few quick answers.</h2></div><div className="faq-items"><details><summary>Which files can I convert?</summary><p>Image tools include format conversion, crop, flip, filters, compression, padding, metadata removal, contact sheets, circular crops, QR codes, and image-to-PDF. PDF tools include page edits, sizing, borders, headers and footers, splitting, image export, and contact sheets. CSV, Markdown, and plain text can become PDFs.</p></details><details><summary>Why does a PDF fail to open?</summary><p>Password protected, damaged, or unusually complex PDFs may not be supported by the browser PDF library used here. This app does not remove PDF passwords.</p></details><details><summary>Where do my files go?</summary><p>Nowhere. Processing happens locally in your browser. Forma has no upload endpoint or file storage.</p></details></div></section>
    </main><footer><a className="brand" href="#home"><span className="brand-mark">f</span><span>forma</span></a><span>Useful little tools, made with care.</span><a href="#home">Back to top â†‘</a></footer>
  </div>;
}
export default App;

