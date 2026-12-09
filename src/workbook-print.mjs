// The participant workbook's print version: the Word file the workbook tool builds (src/guide-workbook.mjs, buildWorkbook), read back as the
// paragraphs and tables the program's own view of a guide draws (program/ui/preview.js, describeGuide), so the workbook's PDF is printed from a
// page the same way the facilitator guide's PDF is (src/guide-html.mjs, then scripts/pdf-maker.mjs with Edge). No Word is needed.
//
// The PDF holds exactly what the Word file holds: it is read from the same built files, after the same leak check. The front pages (the title
// page with its Name line, the copyright page) are set out by guideToHtml from the words the workbook wrote them with, so they are skipped here.
// Pure: files in, entries out.
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MIME={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif'};
// What the tools may send the program to print (a workbook of a large guide is a few megabytes; its pictures are most of it).
export const WORKBOOK_PRINT_LIMITS=Object.freeze({files:400,bytes:40*1024*1024});

const kids=(el,name)=>Array.from(el?.childNodes||[]).filter(n=>n.nodeType===1&&(!name||n.localName===name));
const own=(el,name)=>kids(el,name)[0]||null;

/**
 * The files of a built workbook, checked: each is {name, text} or {name, base64}, with sensible names and within the limits. Throws in plain words.
 * @param {any} files @returns {{name:string,text?:string,base64?:string}[]}
 */
export function checkWorkbookFiles(files){
  if(!Array.isArray(files)||!files.length||files.length>WORKBOOK_PRINT_LIMITS.files)throw new Error('The workbook to print was not complete. Make it again.');
  let total=0;
  for(const f of files){
    const ok=f&&typeof f==='object'&&typeof f.name==='string'&&/^[A-Za-z0-9_.\[\]/-]{1,120}$/.test(f.name)&&(typeof f.text==='string'||typeof f.base64==='string');
    if(!ok)throw new Error('The workbook to print was not complete. Make it again.');
    total+=(f.text??f.base64).length;
    if(total>WORKBOOK_PRINT_LIMITS.bytes)throw new Error('The workbook is too large to print as a PDF. Make it as a Word file instead.');
  }
  if(!files.some(f=>f.name==='word/document.xml'))throw new Error('The workbook to print was not complete. Make it again.');
  return files;
}

/**
 * The workbook's body as the entries describeGuide draws ({xml, style, text}, the style by its name), with what each needs on paper beside it:
 * `marks[i]` is {newPage, landscape} for entries[i]. `media(rid)` gives a picture of the workbook ({mime, base64}). Front sections (a section whose
 * page is set out top to bottom, as the title page and the copyright page are) are left out: the page sets them out from their words.
 * @param {{name:string,text?:string,base64?:string}[]} files
 * @param {{DOMParserClass:any, SerializerClass:any}} xml
 */
export function workbookEntries(files,{DOMParserClass,SerializerClass}){
  checkWorkbookFiles(files);
  const text=name=>files.find(f=>f.name===name)?.text??'';
  const parse=x=>new DOMParserClass().parseFromString(x,'application/xml');
  const ser=new SerializerClass();
  // The styles by their ids, as the document names them, so each paragraph is drawn by the name the view knows.
  const names=new Map();
  for(const st of Array.from(parse(text('word/styles.xml')).getElementsByTagNameNS(W,'style'))){
    const id=st.getAttributeNS(W,'styleId'),name=own(st,'name')?.getAttributeNS(W,'val');
    if(id&&name)names.set(id,name);
  }
  // The pictures: each relationship to a file in word/media.
  const pictures=new Map();
  for(const rel of Array.from(parse(text('word/_rels/document.xml.rels')).documentElement?.childNodes||[])){
    if(rel.nodeType!==1)continue;
    const id=rel.getAttribute('Id'),target=rel.getAttribute('Target')||'',file=files.find(f=>f.name===`word/${target.replace(/^\.?\//,'')}`);
    const mime=MIME[(/\.([A-Za-z0-9]+)$/.exec(target)||[])[1]?.toLowerCase()||''];
    if(id&&file?.base64&&mime)pictures.set(id,{mime,base64:file.base64});
  }
  const body=parse(text('word/document.xml')).getElementsByTagNameNS(W,'body')[0];
  if(!body)throw new Error('The workbook to print was not complete. Make it again.');
  // The body in sections: a section ends with a paragraph that carries its page setup, the last one with the body's own.
  const sections=[];let current=[];
  const close=sp=>{sections.push({items:current,landscape:own(sp,'pgSz')?.getAttributeNS(W,'orient')==='landscape',front:!!own(sp,'vAlign')});current=[];};
  for(const el of kids(body)){
    if(el.localName==='sectPr'){close(el);continue;}
    if(el.localName!=='p'&&el.localName!=='tbl')continue;
    const sp=el.localName==='p'?own(own(el,'pPr'),'sectPr'):null;
    current.push(el);
    if(sp)close(sp);
  }
  if(current.length)close(null);
  const entries=[],marks=[];
  let newPage=false;
  for(const sec of sections){
    if(sec.front){newPage=true;continue;}
    for(const el of sec.items){
      const ppr=el.localName==='p'?own(el,'pPr'):null;
      // The words as they are read (a field's code is not words, a tab is a space).
      const words=Array.from(el.getElementsByTagNameNS(W,'*')).map(n=>n.localName==='t'?n.textContent:n.localName==='tab'&&n.parentNode?.localName==='r'?' ':'').join('').replace(/\s+/g,' ').trim();
      let style=names.get(own(ppr,'pStyle')?.getAttributeNS(W,'val')||'')||'Normal';
      // "Your notes:" is a line to write on that has words: on paper the words are kept, and the lines that follow it are drawn as lines.
      if(style==='OSG Answer Line'&&words)style='Normal';
      const breakHere=newPage||!!own(ppr,'pageBreakBefore');
      // A paragraph that only carries a section's page setup draws nothing; what follows it starts the next sheet.
      if(own(ppr,'sectPr')&&!words&&!el.getElementsByTagNameNS(W,'drawing').length){newPage=true;continue;}
      entries.push({xml:ser.serializeToString(el),style,text:words});
      marks.push({newPage:breakHere&&entries.length>1,landscape:sec.landscape});
      newPage=!!own(ppr,'sectPr');
    }
    newPage=true;
  }
  return {entries,marks,media:rid=>pictures.get(rid)??null};
}

/**
 * The page settings of the print version from the workbook's look: its paper, its accent (a dark grey in black and white) and whether it prints in black and white.
 * @param {any} effective the look buildWorkbook used
 */
export function workbookPaper(effective){
  const gray=effective?.printMode==='grayscale';
  const accent=/^#?[0-9a-fA-F]{6}$/.test(String(effective?.accent??''))?`#${String(effective.accent).replace('#','').toUpperCase()}`:'';
  return {size:effective?.pageSize==='A4'?'A4':'Letter',gray,accent:gray?'':accent};
}
