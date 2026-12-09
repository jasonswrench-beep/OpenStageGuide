// Word files made from and read into the guide: the guide as a Word document, the guide's styles as a Word template, and the styles of a Word
// file read so the guide can take them. Pure except for the zip library, which is handed in (JSZip).
//
// The guide is held as a flat Word package (the form Word's own getOoxml gives): the document, its relationships, the styles, the lists and
// the pictures, each as a part. A Word file is the same parts in a zip with a content types list and the package's own relationships.
import {STYLES as FONT_STYLES,obfuscateFont,newGuid,packFontsUsed,namedOnlyUsed} from './guide-fonts.mjs';
import {cleanParagraphXml} from './guide-xml-clean.mjs';
import {landscapeFlags} from './guide-forms.mjs';
import {layoutParts,layoutBody,bodyWithLayoutRefs,withEvenAndOdd,SUMMARY_HEADING} from './guide-output-layout.mjs';
import {layoutBlocks} from './guide-margin-layout.mjs';
import {STYLE_NAMES} from './guide-styles.mjs';
import {frontWords,licenceLines,titlePageXml,copyrightPageXml,FRONT_SECTION,rightsBadge,BADGE_RID} from './front-pages.mjs';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT={main:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',template:'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',settings:'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',fontTable:'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',font:'application/vnd.openxmlformats-officedocument.obfuscatedFont'};
const DECLARATION='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
export const DOCX_LIMITS=Object.freeze({fileBytes:25*1024*1024,partBytes:6*1024*1024,parts:3000});
/** What a file can carry of fonts: one font file, and all of them together. */
export const EMBED_LIMITS=Object.freeze({fontBytes:3*1024*1024,totalBytes:12*1024*1024});
const PAGE_MARGINS='<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const SECTION=`<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>${PAGE_MARGINS}</w:sectPr>`;
const SECTION_LANDSCAPE=`<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>${PAGE_MARGINS}</w:sectPr>`;
// A paragraph that ends a section: Word takes the page setup of the section from the last paragraph it holds.
const sectionBreak=sect=>`<w:p><w:pPr>${sect}</w:pPr></w:p>`;
const settingsXml=(embed,evenOdd)=>`<w:settings xmlns:w="${W}"><w:zoom w:percent="100"/>${embed?'<w:embedTrueTypeFonts/>':''}<w:defaultTabStop w:val="720"/>${evenOdd?'<w:evenAndOddHeaders/>':''}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const EXTENSIONS={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',odttf:CT.font};

/**
 * The body of the guide for a Word file: its paragraphs in order, with the contents lines (which the program keeps as plain lines, with
 * no XML) made into a real contents field Word can update to give page numbers.
 * @param {{xml?:string,text?:string,style?:string}[]} entries
 */
export function bodyWithContents(entries,clean=x=>x){
  let out='',run=[];
  const level=style=>/^toc (\d)$/i.exec(style||'')?.[1];
  // A form that is printed landscape is a section of its own: the page before it ends, and the page after it is portrait again. `entries` may say it
  // themselves (a landscape flag, as a handout pack does) or it is read from their print lines.
  const flags=entries.some(e=>e&&'landscape' in e)?entries.map(e=>!!e.landscape):landscapeFlags(entries);
  let landscape=false;
  const flush=()=>{
    if(!run.length)return;
    run.forEach((e,i)=>{
      const words=String(e.text||'').split('\t')[0].trim();
      const begin=i===0?`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`:'';
      out+=`<w:p><w:pPr><w:pStyle w:val="TOC${level(e.style)}"/></w:pPr>${begin}<w:r><w:t xml:space="preserve">${esc(words)}</w:t></w:r></w:p>`;
    });
    out+='<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    run=[];
  };
  for(const [at,e] of entries.entries()){
    if(flags[at]!==landscape){
      flush();
      // Nothing before a landscape form (a pack that starts with one) has no portrait page to end.
      if(flags[at]){if(out)out+=sectionBreak(SECTION);}else out+=sectionBreak(SECTION_LANDSCAPE);
      landscape=flags[at];
    }
    if(e.xml&&String(e.xml).trim()){flush();out+=clean(e.xml);}
    else if(level(e.style)&&String(e.text||'').trim())run.push(e);
    // anything else with no XML is a cell of a table that came with the table's own XML
  }
  flush();
  // A guide that ends in a landscape form ends in a landscape section.
  if(landscape)out+=SECTION_LANDSCAPE;
  return out;
}

// The note on the guide's copyright page when the guide states no rights: the guide is the author's own working copy, so it says where to state them.
export const NO_RIGHTS_NOTE='No copyright holder is named for this guide. Type your organization, the authors or a copyright line under Appearance, or add a Licence and permissions page under Reference pages.';
const FACILITATOR_GUIDE='Facilitator guide';
/**
 * The opening pages of the guide's Word file, and the guide's paragraphs without what the title page now says. When the guide begins with its title
 * paragraph, that paragraph's words are the title (and it leaves the body, with a "Facilitator guide" line and blank lines right after it); otherwise
 * `title` is used and the guide's paragraphs are all kept.
 * front: {titlePage, copyrightPage, look:{organization,copyright,revised}, date, language}.
 * @param {{xml?:string,text?:string,style?:string,builtIn?:string}[]} entries
 */
export function frontOfGuide(entries,{title='',titlePage=false,copyrightPage=false,look={},date=new Date(),language='en-US'}={}){
  if(!titlePage&&!copyrightPage)return {xml:'',entries,words:null};
  const plain=e=>String(e?.text??'').replace(/\s+/g,' ').trim();
  let first=entries.findIndex(e=>plain(e));
  let name=String(title||'').trim(),rest=entries;
  if(titlePage&&first>=0&&entries[first].style===STYLE_NAMES.guideTitle){
    name=plain(entries[first])||name;
    let end=first+1;
    while(end<entries.length&&(!plain(entries[end])&&!/<w:(tbl|drawing|sectPr)\b/.test(entries[end].xml||'')||plain(entries[end]).toLowerCase()===FACILITATOR_GUIDE.toLowerCase()&&['Normal',''].includes(String(entries[end].style||'Normal'))))end++;
    rest=[...entries.slice(0,first),...entries.slice(end)];
    // What follows starts on the next page by itself: the section break before it already does that, so a page break of its own would only add an empty page.
    const next=rest.findIndex(e=>plain(e));
    if(next>=0&&rest[next].xml)rest=rest.map((e,i)=>i===next?{...e,xml:String(e.xml).replace(/<w:pageBreakBefore\/>/,'')}:e);
  }
  const words=frontWords({title:name,kind:FACILITATOR_GUIDE,look,licence:licenceLines(entries),date,language,missingNote:NO_RIGHTS_NOTE});
  const section=extra=>sectionBreak(`<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>${PAGE_MARGINS}${extra}</w:sectPr>`);
  let xml='';
  if(titlePage)xml+=titlePageXml(words)+section(FRONT_SECTION.title);
  if(copyrightPage)xml+=copyrightPageXml(words,{missingNote:NO_RIGHTS_NOTE,badge:true})+section(FRONT_SECTION.copyright);
  return {xml,entries:rest,words};
}

/** Add the section properties a Word page needs, unless the body already ends with some (the body's own, not those of a section break inside it). */
export const withSection=body=>/<w:sectPr[\s>][\s\S]*<\/w:sectPr>\s*$/.test(body)?body:body+SECTION;

// The two levels of the contents table. Word makes them itself when it updates the table; the entries written here need them to look right until then.
const TOC_STYLES={
  TOC1:'<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>',
  TOC2:'<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="60"/><w:ind w:left="360"/></w:pPr></w:style>',
};
/** The styles part with the contents levels the body uses, when the part does not define them. */
export const withContentsStyles=(stylesXml,body)=>{
  let out=stylesXml;
  for(const [id,def] of Object.entries(TOC_STYLES))
    if(body.includes(`w:val="${id}"`)&&!out.includes(`w:styleId="${id}"`))out=out.replace('</w:styles>',`${def}</w:styles>`);
  return out;
};

const partsOf=(pkgXml,io)=>{
  const root=io.parse(pkgXml).documentElement;
  if(!root||root.localName!=='package')throw new Error('That is not a Word package.');
  const parts=[];
  for(const p of Array.from(root.childNodes).filter(n=>n.nodeType===1&&n.localName==='part')){
    const name=p.getAttribute('pkg:name')||p.getAttributeNS?.('http://schemas.microsoft.com/office/2006/xmlPackage','name');
    const type=p.getAttribute('pkg:contentType')||p.getAttributeNS?.('http://schemas.microsoft.com/office/2006/xmlPackage','contentType');
    const xmlData=Array.from(p.childNodes).find(n=>n.nodeType===1&&n.localName==='xmlData');
    const bin=Array.from(p.childNodes).find(n=>n.nodeType===1&&n.localName==='binaryData');
    if(!name||!type)continue;
    if(bin)parts.push({name,type,base64:(bin.textContent||'').replace(/\s+/g,'')});
    else if(xmlData){const el=Array.from(xmlData.childNodes).find(n=>n.nodeType===1);if(el)parts.push({name,type,xml:io.serialize(el)});}
  }
  return parts;
};

/**
 * A Word file from the flat package: a document (.docx), or, with `template`, a Word template (.dotx) that holds the styles and one empty
 * paragraph. Returns the bytes of the zip. `entries` (the guide's paragraphs) give the body, with the contents lines made into a contents field;
 * without them the body is the package's own.
 * @param {string} pkgXml @param {any} JSZipClass @param {{parse:(x:string)=>Document, serialize:(e:Element)=>string}} io @param {{template?:boolean, entries?:{xml?:string,text?:string,style?:string}[], title?:string, fonts?:(families:string[])=>Promise<Record<string,Partial<Record<'regular'|'bold'|'italic'|'boldItalic',Uint8Array>>>>, onEmbedded?:(list:{family:string,styles:string[],bytes:number}[])=>void, onNamed?:(list:{family:string}[])=>void}} [options]
 *   `fonts` gives the files of the program's own fonts (src/guide-fonts.mjs) by family; the ones the guide uses are carried inside the file.
 *   `onNamed` is told which of the fonts that are only named (no file comes with the program) the guide uses; the file only names them.
 */
// The paper the facilitator guide is made on (the Facilitator guide tool): A4 instead of Letter turns every page's size, and a copy in black and white
// has every color its words, borders and shading name turned to the grey a black-and-white printer makes of it. Letter in color leaves the part as it is.
const PAGE_A4={w:11906,h:16838},PAGE_LETTER={w:12240,h:15840};
const grayOfHex=h=>{const n=parseInt(h,16),v=Math.round(0.299*(n>>16&255)+0.587*(n>>8&255)+0.114*(n&255)).toString(16).padStart(2,'0').toUpperCase();return `${v}${v}${v}`;};
/** @param {string} xml a part of the Word file @param {{size?:string,gray?:boolean}|null|undefined} paper */
export function onPaper(xml,paper){
  let out=String(xml);
  if(paper?.size==='A4')out=out
    .replace(new RegExp(`<w:pgSz w:w="${PAGE_LETTER.w}" w:h="${PAGE_LETTER.h}"`,'g'),`<w:pgSz w:w="${PAGE_A4.w}" w:h="${PAGE_A4.h}"`)
    .replace(new RegExp(`<w:pgSz w:w="${PAGE_LETTER.h}" w:h="${PAGE_LETTER.w}"`,'g'),`<w:pgSz w:w="${PAGE_A4.h}" w:h="${PAGE_A4.w}"`);
  if(paper?.gray)out=out.replace(/(<w:color\b[^>]*\bw:val="|\bw:fill="|\bw:color=")([0-9A-Fa-f]{6})"/g,(_,lead,hex)=>`${lead}${grayOfHex(hex)}"`);
  return out;
}

export async function docxFromPackage(pkgXml,JSZipClass,io,{template=false,entries,title,fonts,onEmbedded,onNamed,layout,front,paper}={}){
  const parts=partsOf(pkgXml,io);
  const docPart=parts.find(p=>p.name==='/word/document.xml')?.xml??'';
  // The layout the author chose for the Word file (kit slice K6): page breaks, and the header and footer every section points at. A template carries none of it.
  const spec=template?null:layoutParts(layout,{title});
  // The title page and the copyright page the author turned on under Appearance (src/front-pages.mjs), each a section of its own before the guide.
  const opening=!template&&entries&&front?frontOfGuide(entries,{title,...front}):null;
  const kept=opening?opening.entries:entries;
  // The licence's badge on the copyright page (a Creative Commons licence or CC0): its picture is a part of the file.
  const badge=opening&&front.copyrightPage&&opening.words.badge?rightsBadge(opening.words.badge):null;
  const bodyOf=template?'':bodyWithLayoutRefs(layoutBody(withSection((opening?.xml??'')+(kept?bodyWithContents(layoutBlocks(kept,layout,io),xml=>cleanParagraphXml(xml,io).xml):/<w:body>([\s\S]*)<\/w:body>/.exec(docPart)?.[1]??'')),layout,{summaryHeading:SUMMARY_HEADING}),spec);
  onNamed?.(namedOnlyUsed(parts.find(p=>p.name==='/word/styles.xml')?.xml,bodyOf).map(f=>({family:f.family})));
  const zip=new JSZipClass();
  // No entries for folders: some services that open Word files refuse a file that has them.
  const put=(name,data,options)=>zip.file(name,data,{createFolders:false,...options});
  const overrides=[];
  const extensions=new Set();
  let hasSettings=false;
  // The program's own fonts that the guide uses, and their files: carried inside the file, so it looks right where the fonts are not installed.
  const used=typeof fonts==='function'?packFontsUsed(parts.find(p=>p.name==='/word/styles.xml')?.xml,bodyOf):[];
  const loaded=used.length?await fonts(used.map(f=>f.family)):{};
  /** @type {{font:any, files:Record<string,{rid:string,guid:string,target:string}>}[]} */
  const embedded=[];
  let total=0,count=0;
  for(const f of used){
    const have=loaded?.[f.family];
    if(!have)continue;
    /** @type {Record<string,{rid:string,guid:string,target:string}>} */
    const files={};
    for(const style of FONT_STYLES){
      const bytes=have[style];
      if(!(bytes instanceof Uint8Array)||!bytes.length)continue;
      if(bytes.length>EMBED_LIMITS.fontBytes||(total+=bytes.length)>EMBED_LIMITS.totalBytes)throw new Error('The fonts are too large to carry inside a Word file.');
      const guid=newGuid(),n=++count;
      put(`word/fonts/font${n}.odttf`,obfuscateFont(bytes,guid));
      files[style]={rid:`rId${n}`,guid,target:`fonts/font${n}.odttf`};
    }
    if(Object.keys(files).length)embedded.push({font:f,files});
  }
  for(const part of parts){
    const name=part.name.replace(/^\//,'');
    if(!/^[A-Za-z0-9_./-]+$/.test(name)||name.includes('..'))throw new Error('A part of the package has a name a Word file cannot hold.');
    if(part.name==='/word/document.xml'){
      const body=template?`<w:p/>${SECTION}`:bodyOf;
      const root=/^<w:document[^>]*>/.exec(part.xml)?.[0];
      if(!root)throw new Error('The document part of the package is not a document.');
      put(name,`${DECLARATION}${root}<w:body>${template?body:onPaper(body,paper)}</w:body></w:document>`);
      overrides.push([part.name,template?CT.template:CT.main]);
    }else if(part.xml!==undefined){
      let xml=part.xml;
      if(part.name==='/word/styles.xml'&&!template)xml=withContentsStyles(xml,bodyOf);
      if(part.name==='/word/_rels/document.xml.rels'&&!/settings\.xml/.test(xml))xml=xml.replace('</Relationships>',`<Relationship Id="rIdSettings" Type="${REL}/settings" Target="settings.xml"/></Relationships>`);
      if(part.name==='/word/_rels/document.xml.rels'&&spec?.rels.length)xml=xml.replace('</Relationships>',`${spec.rels.map(r=>`<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`).join('')}</Relationships>`);
      if(part.name==='/word/_rels/document.xml.rels'&&badge)xml=xml.replace('</Relationships>',`<Relationship Id="${BADGE_RID}" Type="${REL}/image" Target="media/licence-badge.png"/></Relationships>`);
      if(part.name==='/word/settings.xml'&&spec?.evenOdd)xml=withEvenAndOdd(xml);
      if(part.name==='/word/_rels/document.xml.rels'&&embedded.length)xml=xml.replace('</Relationships>',`<Relationship Id="rIdFontTable" Type="${REL}/fontTable" Target="fontTable.xml"/></Relationships>`);
      // Black and white reaches the styles and the theme's colors too; the header and footer parts are written below.
      if(!template&&paper?.gray&&/^\/word\/(styles|numbering|header\d*|footer\d*)\.xml$/.test(part.name))xml=onPaper(xml,{gray:true});
      put(name,DECLARATION+xml);
      if(/\.rels$/.test(name)){/* the default for rels covers it */}else overrides.push([part.name,part.type]);
      if(name==='word/settings.xml')hasSettings=true;
    }else if(part.base64!==undefined){
      if(template&&/^word\/media\//.test(name))continue;
      put(name,part.base64,{base64:true});
      const ext=name.split('.').pop().toLowerCase();
      if(EXTENSIONS[ext])extensions.add(ext);
    }
  }
  if(badge){
    if(!parts.some(p=>p.name==='/word/_rels/document.xml.rels'))throw new Error('The package has no relationships for the document, so the licence badge cannot be linked.');
    put('word/media/licence-badge.png',badge.png,{base64:true});extensions.add('png');
  }
  // The header and footer parts the layout asks for, with their relationships and content types.
  for(const p of spec?.parts??[]){put(p.name.replace(/^\//,''),onPaper(p.xml,{gray:!!paper?.gray}));overrides.push([p.name,p.type]);}
  if(spec?.rels.length&&!parts.some(p=>p.name==='/word/_rels/document.xml.rels'))throw new Error('The package has no relationships for the document, so the header and footer cannot be linked.');
  if(!hasSettings){put('word/settings.xml',DECLARATION+settingsXml(embedded.length>0,spec?.evenOdd));overrides.push(['/word/settings.xml',CT.settings]);}
  if(embedded.length){
    const tag={regular:'embedRegular',bold:'embedBold',italic:'embedItalic',boldItalic:'embedBoldItalic'};
    const attr=v=>esc(v).replace(/"/g,'&quot;');
    put('word/fontTable.xml',`${DECLARATION}<w:fonts xmlns:w="${W}" xmlns:r="${REL}">${embedded.map(e=>`<w:font w:name="${attr(e.font.family)}"><w:charset w:val="00"/><w:family w:val="${e.font.kind==='serif'?'roman':'swiss'}"/><w:pitch w:val="variable"/>${FONT_STYLES.filter(k=>e.files[k]).map(k=>`<w:${tag[k]} r:id="${e.files[k].rid}" w:fontKey="${e.files[k].guid}"/>`).join('')}</w:font>`).join('')}</w:fonts>`);
    put('word/_rels/fontTable.xml.rels',`${DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${embedded.flatMap(e=>FONT_STYLES.filter(k=>e.files[k]).map(k=>`<Relationship Id="${e.files[k].rid}" Type="${REL}/font" Target="${e.files[k].target}"/>`)).join('')}</Relationships>`);
    overrides.push(['/word/fontTable.xml',CT.fontTable]);
    extensions.add('odttf');
    onEmbedded?.(embedded.map(e=>({family:e.font.family,styles:FONT_STYLES.filter(k=>e.files[k]),bytes:FONT_STYLES.reduce((n,k)=>n+(loaded[e.font.family][k]?.length||0),0)})));
  }
  // The title is a property of the file: a screen reader says it, and Word and PDF files made from this one carry it.
  const heading=String(title??'').replace(/[\u0000-\u001f]/g,' ').trim().slice(0,200);
  if(heading){
    put('docProps/core.xml',`${DECLARATION}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${esc(heading)}</dc:title><dc:language>en-US</dc:language></cp:coreProperties>`);
    overrides.push(['/docProps/core.xml','application/vnd.openxmlformats-package.core-properties+xml']);
  }
  put('_rels/.rels',`${DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>${heading?'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>':''}</Relationships>`);
  const types=`${DECLARATION}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...extensions].map(e=>`<Default Extension="${e}" ContentType="${EXTENSIONS[e]}"/>`).join('')}${overrides.map(([n,t])=>`<Override PartName="${esc(n)}" ContentType="${t}"/>`).join('')}</Types>`;
  put('[Content_Types].xml',types);
  return zip.generateAsync({type:'uint8array',compression:'DEFLATE',mimeType:template?'application/vnd.openxmlformats-officedocument.wordprocessingml.template':'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}

/**
 * The styles part (and the theme's two fonts) of a Word file, or a message saying why it cannot be read. Nothing in the file is run or opened.
 * @returns {Promise<{stylesXml:string, themeFonts:{major?:string, minor?:string}}>}
 */
// A part of a zip as bytes, counted as it is inflated and stopped at `limit`. What a file says about its own size is not used: a crafted file can
// claim a few bytes and inflate to gigabytes, which would freeze the page. Rejects with {tooLarge:true} when the part is over the limit.
function readCapped(file,limit){
  return new Promise((resolve,reject)=>{
    const chunks=[];
    let total=0,finished=false;
    const fail=e=>{if(!finished){finished=true;reject(e);}};
    let helper;
    try{helper=file.internalStream('uint8array');}catch(e){fail(e);return;}
    helper.on('data',chunk=>{
      if(finished)return;
      total+=chunk.length;
      if(total>limit){fail(Object.assign(new Error('too large'),{tooLarge:true}));try{helper.pause();}catch{/* already stopped */}return;}
      chunks.push(chunk);
    });
    helper.on('error',fail);
    helper.on('end',()=>{
      if(finished)return;
      finished=true;
      const out=new Uint8Array(total);
      let at=0;
      for(const c of chunks){out.set(c,at);at+=c.length;}
      resolve(out);
    });
    helper.resume();
  });
}

export async function readDocxStyles(bytes,JSZipClass,io){
  if(!bytes||!bytes.length||bytes.length>DOCX_LIMITS.fileBytes)throw new Error(`Choose a Word file under ${DOCX_LIMITS.fileBytes/1048576} MB.`);
  let zip;
  try{zip=await JSZipClass.loadAsync(bytes);}catch{throw new Error('That is not a Word file (.docx or .dotx).');}
  const names=Object.keys(zip.files);
  if(names.length>DOCX_LIMITS.parts)throw new Error('That Word file has too many parts to read.');
  const file=zip.file('word/styles.xml');
  if(!file)throw new Error('That file has no styles in it. Choose a Word document or template.');
  let stylesXml;
  try{stylesXml=new TextDecoder().decode(await readCapped(file,DOCX_LIMITS.partBytes));}
  catch(e){throw new Error(e?.tooLarge?'The styles in that file are too large to read.':'The styles in that file could not be read.');}
  const root=io.parse(stylesXml).documentElement;
  if(!root||root.namespaceURI!==W||root.localName!=='styles')throw new Error('The styles in that file are not in a form this program can read.');
  const themeFonts={};
  const theme=zip.file('word/theme/theme1.xml');
  // The theme only names two fonts: one that is too large, or that cannot be read, is left out and the styles are still used.
  let themeXml=null;
  if(theme){try{themeXml=new TextDecoder().decode(await readCapped(theme,DOCX_LIMITS.partBytes));}catch{themeXml=null;}}
  if(themeXml){
    const doc=io.parse(themeXml);
    const A='http://schemas.openxmlformats.org/drawingml/2006/main';
    for(const [key,tag] of [['major','majorFont'],['minor','minorFont']]){
      const latin=Array.from(doc.getElementsByTagNameNS(A,tag)[0]?.childNodes||[]).find(n=>n.nodeType===1&&n.localName==='latin');
      const face=latin?.getAttribute('typeface');
      if(face&&/^[\p{L}\p{N} .,'()+-]{1,64}$/u.test(face))themeFonts[key]=face;
    }
  }
  return {stylesXml,themeFonts};
}

const PICTURE_TYPES={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif'};
const toBase64=bytes=>{let out='';for(let i=0;i<bytes.length;i+=0x8000)out+=String.fromCharCode(...bytes.subarray(i,i+0x8000));return btoa(out);};
/**
 * The parts of a Word document that making a guide from it needs (src/guide-import.mjs): its body, styles, relationships, properties and its pictures as base64.
 * Nothing in the file is run or opened. Every part is read with a limit on what it inflates to, whatever the file says about its own size; a picture that is too
 * large, or a kind this program does not hold, is not read.
 */
export async function readDocxParts(bytes,JSZipClass){
  if(!bytes||!bytes.length||bytes.length>DOCX_LIMITS.fileBytes)throw new Error(`Choose a Word file under ${DOCX_LIMITS.fileBytes/1048576} MB.`);
  let zip;
  try{zip=await JSZipClass.loadAsync(bytes);}catch{throw new Error('That is not a Word file (.docx).');}
  const names=Object.keys(zip.files);
  if(names.length>DOCX_LIMITS.parts)throw new Error('That Word file has too many parts to read.');
  const text=async(name,what,required)=>{
    const file=zip.file(name);
    if(!file){if(required)throw new Error(`That file has no ${what}. Choose a Word document.`);return null;}
    try{return new TextDecoder().decode(await readCapped(file,DOCX_LIMITS.partBytes));}
    catch(e){if(required)throw new Error(e?.tooLarge?`The ${what} in that file is too large to read.`:`The ${what} in that file could not be read.`);return null;}
  };
  const document=await text('word/document.xml','document',true);
  const styles=await text('word/styles.xml','styles',false),rels=await text('word/_rels/document.xml.rels','relationships',false),core=await text('docProps/core.xml','properties',false);
  const media={};
  let total=0;
  for(const name of names){
    const m=/^word\/media\/[^/]+\.(png|jpe?g|gif)$/i.exec(name);
    if(!m||zip.files[name].dir)continue;
    try{
      const data=await readCapped(zip.file(name),12*1024*1024);
      if((total+=data.length)>24*1024*1024)break;
      media[name]={mime:PICTURE_TYPES[m[1].toLowerCase()],base64:toBase64(data)};
    }catch{/* a picture that is too large or cannot be read is left out, and the guide is still made */}
  }
  return {document,styles,rels,core,media};
}
