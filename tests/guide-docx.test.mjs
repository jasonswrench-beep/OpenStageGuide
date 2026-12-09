// The guide as a Word file, its styles as a Word template, and the styles of a Word file read back. The files are checked as zips: the parts a
// Word file must have, the content types, the relationships, and that what is inside is what the guide holds.
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {createDemoAdapter} from '../src/guide-word.mjs';
import {startGuide,para,run} from '../src/guide-ooxml.mjs';
import {docxFromPackage,readDocxStyles,bodyWithContents,withContentsStyles,withSection,DOCX_LIMITS,frontOfGuide,NO_RIGHTS_NOTE} from '../src/guide-docx.mjs';
import {licenceBody} from '../src/guide-reference.mjs';
import {frontWords,titlePageXml,copyrightPageXml} from '../src/front-pages.mjs';
import {listStyles} from '../src/guide-styles-edit.mjs';

const io={parse:xml=>new DOMParser().parseFromString(xml,'application/xml'),serialize:el=>new XMLSerializer().serializeToString(el)};
const demo=()=>createDemoAdapter({DOMParserClass:DOMParser,SerializerClass:XMLSerializer});
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PNG='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

async function standardGuide(){
  const a=demo();
  await a.insert(c=>startGuide({title:'A guide',standard:true},c),{where:'start',select:'last'});
  return a;
}
const open=async bytes=>JSZip.loadAsync(bytes);
const text=async(zip,name)=>zip.file(name).async('string');
const wellFormed=xml=>{const d=io.parse(xml);assert.equal(d.getElementsByTagName('parsererror').length,0);return d;};

test('a Word file is a zip with the parts Word needs, each well formed and each named in the content types',async()=>{
  const a=await standardGuide();
  const bytes=await docxFromPackage(await a.sourcePackage(),JSZip,io,{entries:a.exportState().paragraphs});
  const zip=await open(bytes);
  for(const name of ['[Content_Types].xml','_rels/.rels','word/document.xml','word/_rels/document.xml.rels','word/styles.xml','word/settings.xml'])assert.ok(zip.file(name),`${name} is in the file`);
  for(const name of Object.keys(zip.files))if(/\.(xml|rels)$/.test(name))wellFormed(await text(zip,name));
  const types=await text(zip,'[Content_Types].xml');
  assert.match(types,/PartName="\/word\/document.xml" ContentType="application\/vnd.openxmlformats-officedocument.wordprocessingml.document.main\+xml"/);
  assert.match(types,/PartName="\/word\/styles.xml"/);
  assert.match(types,/PartName="\/word\/settings.xml"/);
  assert.match(await text(zip,'_rels/.rels'),/Target="word\/document.xml"/);
  assert.match(await text(zip,'word/_rels/document.xml.rels'),/relationships\/settings" Target="settings.xml"/,'the document names its settings');
  const doc=wellFormed(await text(zip,'word/document.xml'));
  const body=Array.from(doc.getElementsByTagNameNS(W,'body')[0].childNodes).filter(n=>n.nodeType===1);
  assert.equal(body.at(-1).localName,'sectPr','the body ends with the page setup Word needs');
  assert.equal(doc.getElementsByTagNameNS(W,'sectPr').length,1);
  assert.equal(Object.values(zip.files).filter(f=>f.dir).length,0,'no entries for folders, which some services that open Word files refuse');
});

test('the title of the guide is the title of the Word file, written so it cannot break the file',async()=>{
  const a=demo();
  const zip=await open(await docxFromPackage(await a.sourcePackage(),JSZip,io,{title:'Reframing <conflict> & "trust"'+String.fromCharCode(10)}));
  const core=wellFormed(await text(zip,'docProps/core.xml'));
  assert.equal(core.getElementsByTagName('dc:title')[0].textContent,'Reframing <conflict> & "trust"');
  assert.match(await text(zip,'_rels/.rels'),/core-properties" Target="docProps\/core.xml"/);
  assert.match(await text(zip,'[Content_Types].xml'),/PartName="\/docProps\/core.xml"/);
  const without=await open(await docxFromPackage(await a.sourcePackage(),JSZip,io));
  assert.equal(without.file('docProps/core.xml'),null,'no title, no property');
});

test('the styles in the file are the styles the guide holds, with the author\'s changes and styles of their own',async()=>{
  const a=await standardGuide();
  await a.setStyleEdits({overrides:{OSGCueBody:{font:{name:'Georgia',size:14,color:'#112233'}}},custom:[{id:'Callout',name:'Callout',type:'paragraph',basedOn:'OSGCueBody',spec:{shading:'#FFF4CE'}}]});
  const zip=await open(await docxFromPackage(await a.sourcePackage(),JSZip,io,{entries:a.exportState().paragraphs}));
  const styles=await text(zip,'word/styles.xml');
  assert.match(styles,/w:styleId="Callout"/);
  assert.match(styles,/w:ascii="Georgia"/);
  const names=listStyles(styles,io,new Set(['Callout']));
  assert.equal(names.find(s=>s.id==='Callout').name,'Callout');
  assert.equal(names.find(s=>s.id==='OSGCueBody').effective.font.name,'Georgia');
});

test('the contents of the guide become one real contents field, so Word can fill in the page numbers',async()=>{
  const a=await standardGuide();
  a.seed([]);
  await a.insert(()=>[
    para('Heading1',run('Contents')),
    para('Heading1',run('Module one')),
    para('Heading2',run('Lesson A')),
    para('Heading1',run('Module two')),
  ].join(''),{where:'start',spare:false});
  // The table of contents the program shows: plain lines with the styles TOC 1 and TOC 2.
  const entries=[
    {xml:'',text:'Module one\t1',style:'TOC 1'},
    {xml:'',text:'Lesson A\t1',style:'TOC 2'},
    {xml:'',text:'Module two\t1',style:'TOC 1'},
    {xml:para('Normal',run('After the table')),text:'After the table',style:'Normal'},
  ];
  const body=bodyWithContents(entries);
  assert.equal((body.match(/fldCharType="begin"/g)||[]).length,1,'one field');
  assert.equal((body.match(/fldCharType="separate"/g)||[]).length,1);
  assert.equal((body.match(/fldCharType="end"/g)||[]).length,1);
  assert.match(body,/TOC \\o "1-2" \\h \\z \\u/);
  assert.match(body,/w:pStyle w:val="TOC1"/);
  assert.match(body,/w:pStyle w:val="TOC2"/);
  assert.match(body,/Module one</);
  assert.doesNotMatch(body,/Module one\t/,'the cached lines carry no page number the program made up');
  assert.ok(body.indexOf('Module two')<body.indexOf('After the table'),'the paragraph after the table stays after it');
  assert.equal(bodyWithContents([{xml:para('Normal',run('x')),text:'x',style:'Normal'}]),para('Normal',run('x')),'a guide with no contents lines is left as it is');
});

test('the contents levels the body uses are defined in the styles, once',()=>{
  const styles='<w:styles xmlns:w="'+W+'"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';
  const once=withContentsStyles(styles,'<w:pStyle w:val="TOC1"/><w:pStyle w:val="TOC2"/>');
  assert.equal((once.match(/w:styleId="TOC1"/g)||[]).length,1);
  assert.equal((once.match(/w:styleId="TOC2"/g)||[]).length,1);
  assert.equal(withContentsStyles(once,'<w:pStyle w:val="TOC1"/>'),once,'a style already there is not added again');
  assert.equal(withContentsStyles(styles,'<w:p/>'),styles,'and none is added when the body has no contents');
});

test('page setup is added once',()=>{
  assert.match(withSection('<w:p/>'),/<w:sectPr>.*<\/w:sectPr>$/);
  assert.equal(withSection(withSection('<w:p/>')),withSection('<w:p/>'));
});

test('a Word template holds the styles and one empty paragraph, in the content type Word gives templates, and none of the guide\'s pictures',async()=>{
  const a=await standardGuide();
  const pkg=(await a.sourcePackage()).replace('</pkg:package>',`<pkg:part pkg:name="/word/media/image9.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>${PNG}</pkg:binaryData></pkg:part></pkg:package>`);
  const zip=await open(await docxFromPackage(pkg,JSZip,io,{template:true}));
  assert.match(await text(zip,'[Content_Types].xml'),/wordprocessingml\.template\.main\+xml/);
  assert.doesNotMatch(await text(zip,'[Content_Types].xml'),/document\.main\+xml/);
  const doc=wellFormed(await text(zip,'word/document.xml'));
  const body=Array.from(doc.getElementsByTagNameNS(W,'body')[0].childNodes).filter(n=>n.nodeType===1).map(n=>n.localName);
  assert.deepEqual(body,['p','sectPr']);
  assert.equal(Object.keys(zip.files).filter(n=>n.startsWith('word/media/')).length,0,'no pictures');
  assert.doesNotMatch(await text(zip,'word/_rels/document.xml.rels'),/relationships\/image/,'and no relationship to one');
  assert.match(await text(zip,'word/styles.xml'),/w:styleId="OSGFacilitatorNotes"|w:styleId="OSGNotes"/);
});

test('the pictures of a guide go into the file with their types named',async()=>{
  const a=demo();
  const pkg=(await a.sourcePackage()).replace('</pkg:package>',`<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>${PNG}</pkg:binaryData></pkg:part><pkg:part pkg:name="/word/media/image2.jpeg" pkg:contentType="image/jpeg" pkg:compression="store"><pkg:binaryData>${PNG}</pkg:binaryData></pkg:part></pkg:package>`);
  const zip=await open(await docxFromPackage(pkg,JSZip,io));
  assert.ok(zip.file('word/media/image1.png'));
  assert.equal((await zip.file('word/media/image1.png').async('base64')),PNG);
  const types=await text(zip,'[Content_Types].xml');
  assert.match(types,/Extension="png" ContentType="image\/png"/);
  assert.match(types,/Extension="jpeg" ContentType="image\/jpeg"/);
});

test('a part with an unsafe name is refused, and a package that is not a package is explained',async()=>{
  const a=demo();
  const evil=(await a.sourcePackage()).replace('</pkg:package>','<pkg:part pkg:name="/word/../../evil.xml" pkg:contentType="application/xml"><pkg:xmlData><x/></pkg:xmlData></pkg:part></pkg:package>');
  await assert.rejects(docxFromPackage(evil,JSZip,io),/name a Word file cannot hold/);
  await assert.rejects(docxFromPackage('<notapackage/>',JSZip,io),/not a Word package/);
});

test('a file made here can be read back: its styles and the same styles the guide had',async()=>{
  const a=await standardGuide();
  await a.setStyleEdits({overrides:{OSGCueBody:{font:{name:'Georgia',size:14}}},custom:[]});
  const bytes=await docxFromPackage(await a.sourcePackage(),JSZip,io,{template:true});
  const {stylesXml,themeFonts}=await readDocxStyles(bytes,JSZip,io);
  assert.deepEqual(themeFonts,{},'a file without a theme names no theme fonts');
  const read=listStyles(stylesXml,io,new Set());
  assert.equal(read.find(s=>s.id==='OSGCueBody').effective.font.name,'Georgia');
  assert.equal(read.length,a.listStyles().length,'every style the guide holds');
});

test('the theme\'s fonts are read, so a style that names "the body font" has one',async()=>{
  const zip=new JSZip();
  zip.file('word/styles.xml',`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`);
  zip.file('word/theme/theme1.xml','<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="x"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>');
  const {themeFonts}=await readDocxStyles(await zip.generateAsync({type:'uint8array'}),JSZip,io);
  assert.deepEqual(themeFonts,{major:'Calibri Light',minor:'Calibri'});
  const odd=new JSZip();
  odd.file('word/styles.xml',`<w:styles xmlns:w="${W}"/>`);
  odd.file('word/theme/theme1.xml','<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="x"><a:minorFont><a:latin typeface="&lt;script&gt;"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>');
  assert.deepEqual((await readDocxStyles(await odd.generateAsync({type:'uint8array'}),JSZip,io)).themeFonts,{},'a font name with markup in it is not taken');
});

test('a file that cannot be read is explained in words, and nothing in it is run',async()=>{
  await assert.rejects(readDocxStyles(new Uint8Array([1,2,3,4]),JSZip,io),/not a Word file/);
  await assert.rejects(readDocxStyles(new Uint8Array(0),JSZip,io),/Choose a Word file/);
  const none=new JSZip();none.file('hello.txt','hi');
  await assert.rejects(readDocxStyles(await none.generateAsync({type:'uint8array'}),JSZip,io),/no styles in it/);
  const wrong=new JSZip();wrong.file('word/styles.xml','<html/>');
  await assert.rejects(readDocxStyles(await wrong.generateAsync({type:'uint8array'}),JSZip,io),/not in a form/);
  const big=new JSZip();big.file('word/styles.xml',`<w:styles xmlns:w="${W}">${' '.repeat(DOCX_LIMITS.partBytes+10)}</w:styles>`);
  await assert.rejects(readDocxStyles(await big.generateAsync({type:'uint8array',compression:'DEFLATE'}),JSZip,io),/too large/);
});

// ---- reading styles from a file that may be hostile: the size is counted as the part is inflated, not taken from what the file says

async function docxWith(parts){
  const zip=new JSZip();
  for(const [name,data] of Object.entries(parts))zip.file(name,data,{compression:'DEFLATE'});
  return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
}
const STYLES_OK=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style></w:styles>`;
// A zip library whose named files claim to be tiny, as a crafted file can.
const liar=(...names)=>class extends JSZip{
  static async loadAsync(...args){
    const zip=await super.loadAsync(...args);
    for(const name of names){const file=zip.file(name);if(file?._data)file._data.uncompressedSize=10;}
    return zip;
  }
};
const LyingStyles=liar('word/styles.xml'),LyingTheme=liar('word/theme/theme1.xml');

test('a styles part that inflates to far more than the cap is refused even when the file claims it is small, and the inflating stops at the cap',async()=>{
  const huge=' '.repeat(DOCX_LIMITS.partBytes*3);
  const bytes=await docxWith({'[Content_Types].xml':'<Types/>','word/styles.xml':`<?xml version="1.0"?><w:styles xmlns:w="${W}">${huge}</w:styles>`});
  assert.ok(bytes.length<200*1024,'the file itself is small: '+bytes.length);
  await assert.rejects(readDocxStyles(bytes,JSZip,io),/too large to read/,'an honest file is refused');
  await assert.rejects(readDocxStyles(bytes,LyingStyles,io),/too large to read/,'and so is one whose size field lies');
  // the part that is read is never longer than the cap, so what was inflated cannot have been the whole of it
  let seen=0;
  class Counting extends LyingStyles{
    static async loadAsync(...args){
      const zip=await super.loadAsync(...args);
      const file=zip.file('word/styles.xml');
      const stream=file.internalStream.bind(file);
      file.internalStream=type=>{const helper=stream(type);helper.on('data',c=>{seen+=c.length;});return helper;};
      return zip;
    }
  }
  await assert.rejects(readDocxStyles(bytes,Counting,io),/too large to read/);
  assert.ok(seen<DOCX_LIMITS.partBytes*3,`the inflating stopped early (${seen} of ${DOCX_LIMITS.partBytes*3} bytes)`);
});

test('a theme that inflates to more than the cap is left out (its fonts are not used) and the styles still come through; a good file is unchanged',async()=>{
  const hugeTheme=`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${' '.repeat(DOCX_LIMITS.partBytes*2)}</a:theme>`;
  const bytes=await docxWith({'[Content_Types].xml':'<Types/>','word/styles.xml':STYLES_OK,'word/theme/theme1.xml':hugeTheme});
  const r=await readDocxStyles(bytes,LyingTheme,io);
  assert.match(r.stylesXml,/w:styleId="Normal"/);
  assert.deepEqual(r.themeFonts,{},'no theme fonts from a theme that was too large');
  const goodTheme='<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';
  const good=await readDocxStyles(await docxWith({'[Content_Types].xml':'<Types/>','word/styles.xml':STYLES_OK,'word/theme/theme1.xml':goodTheme}),JSZip,io);
  assert.deepEqual(good.themeFonts,{major:'Cambria',minor:'Calibri'});
  assert.equal(good.stylesXml,STYLES_OK);
});

// ---- the title page and the copyright page, turned on under Appearance (src/front-pages.mjs)
const DAY=new Date(2026,11,6,12);
const bodyParas=doc=>Array.from(doc.getElementsByTagNameNS(W,'body')[0].getElementsByTagNameNS(W,'p')).map(p=>Array.from(p.getElementsByTagNameNS(W,'t')).map(t=>t.textContent).join(''));
async function frontDoc(a,front,extra={}){
  const bytes=await docxFromPackage(await a.sourcePackage(),JSZip,io,{entries:a.exportState().paragraphs,title:'A guide',front:{date:DAY,...front},...extra});
  return wellFormed(await text(await open(bytes),'word/document.xml'));
}

test('without the front pages chosen, the Word file is the guide as it was, and a handout pack never has them',async()=>{
  const a=await standardGuide();
  const plain=await text(await open(await docxFromPackage(await a.sourcePackage(),JSZip,io,{entries:a.exportState().paragraphs,title:'A guide'})),'word/document.xml');
  const off=await frontDoc(a,{titlePage:false,copyrightPage:false});
  assert.equal(new XMLSerializer().serializeToString(off).replace(/^<\?xml[^>]*\?>\s*/,''),plain.replace(/^<\?xml[^>]*\?>\s*/,''));
  assert.equal(frontOfGuide(a.exportState().paragraphs,{}).xml,'');
});

test('the title page takes the guide\'s own title paragraph and its "Facilitator guide" line, and the copyright page follows on a page of its own',async()=>{
  const a=await standardGuide();
  const doc=await frontDoc(a,{titlePage:true,copyrightPage:true,look:{organization:'Acme Learning',copyright:'© 2026 Acme Learning',revised:'1 December 2026'}});
  const ps=bodyParas(doc);
  assert.deepEqual(ps.slice(0,5),['Acme Learning','A guide','Facilitator guide','Revised 1 December 2026','']);
  assert.deepEqual(ps.slice(5,12),['A guide','Facilitator guide','Acme Learning','© 2026 Acme Learning','All rights reserved. No part of this work may be copied, shared or changed without written permission from the copyright holder.','Revised 1 December 2026','This copy was made on December 6, 2026.']);
  assert.equal(ps.filter(t=>t==='A guide').length,2,'the title is not written a third time: the guide\'s own title paragraph moved onto the title page');
  assert.equal(ps.filter(t=>t==='Facilitator guide').length,2);
  assert.equal(ps[13],'Acknowledgements','the guide goes on after the copyright page');
  const s=Array.from(doc.getElementsByTagNameNS(W,'sectPr'));
  const v=x=>x.getElementsByTagNameNS(W,'vAlign')[0]?.getAttributeNS(W,'val');
  assert.deepEqual(s.slice(0,2).map(v),['center','bottom']);
  assert.deepEqual(s.slice(0,2).map(x=>x.getElementsByTagNameNS(W,'titlePg').length),[1,1],'no header or footer on the front pages');
  // vAlign comes before titlePg, as the schema has it.
  for(const x of s.slice(0,2)){const names=Array.from(x.childNodes).filter(n=>n.nodeType===1).map(n=>n.localName);assert.ok(names.indexOf('vAlign')<names.indexOf('titlePg'));}
  const ack=Array.from(doc.getElementsByTagNameNS(W,'p')).find(p=>/Acknowledgements/.test(p.textContent));
  assert.equal(ack.getElementsByTagNameNS(W,'pageBreakBefore').length,0,'after the section break the next page needs no page break of its own');
});

test('the copyright page quotes the guide\'s Licence and permissions page, and says so plainly when the guide states no rights',async()=>{
  const a=await standardGuide();
  const none=bodyParas(await frontDoc(a,{copyrightPage:true}));
  assert.ok(none.includes(NO_RIGHTS_NOTE));
  await a.insert(()=>licenceBody({licence:'all-rights',holder:'Acme Learning',year:'2026'}),{where:'after',after:(await a.paragraphs()).length-1,select:'last',spare:false});
  const ps=bodyParas(await frontDoc(a,{copyrightPage:true}));
  const words='© 2026 Acme Learning. All rights reserved. No part of this guide may be copied, shared or changed without the written permission of Acme Learning.';
  assert.ok(!ps.includes(NO_RIGHTS_NOTE));
  assert.equal(ps.filter(t=>t===words).length,2,'on the copyright page, and still on the licence page itself');
});

test('the front pages come through with a running header and footer: the guide\'s sections take them, the front pages show none',async()=>{
  const a=await standardGuide();
  const doc=await frontDoc(a,{titlePage:true,copyrightPage:true},{layout:{header:'title',footer:'plain'}});
  const s=Array.from(doc.getElementsByTagNameNS(W,'sectPr'));
  assert.ok(s.every(x=>x.getElementsByTagNameNS(W,'footerReference').length===1));
  assert.deepEqual(s.map(x=>x.getElementsByTagNameNS(W,'titlePg').length),[1,1,0]);
});

test('the front pages write each paragraph\'s properties in the order the Word schema has them (the spacing before the alignment)',()=>{
  const words=frontWords({title:'A guide',kind:'Facilitator guide',look:{organization:'Acme',copyright:'© 2026 Acme',revised:'May 2026'},date:DAY});
  const order=['pStyle','keepNext','keepLines','pageBreakBefore','pBdr','tabs','spacing','ind','jc'];
  for(const xml of [titlePageXml(words),copyrightPageXml(words)])
    for(const ppr of xml.match(/<w:pPr>[\s\S]*?<\/w:pPr>/g)){
      const names=[...ppr.matchAll(/<w:(\w+)[ />]/g)].map(m=>m[1]).filter(n=>order.includes(n));
      assert.deepEqual(names,[...names].sort((x,y)=>order.indexOf(x)-order.indexOf(y)),ppr);
    }
});

// The facilitator guide's Word file on A4, or in black and white (the Facilitator guide screen, 2026-12-08).
import {onPaper} from '../src/guide-docx.mjs';
test('A4 turns every page\'s size, landscape ones too, and black and white turns every color to its grey; Letter in color changes nothing',()=>{
  const xml='<w:pgSz w:w="12240" w:h="15840"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:color w:val="164B6B"/><w:shd w:val="clear" w:fill="F1EBDD"/><w:top w:val="single" w:color="FF0000"/><w:color w:val="auto"/>';
  assert.equal(onPaper(xml,null),xml);assert.equal(onPaper(xml,{size:'Letter',gray:false}),xml);
  const a4=onPaper(xml,{size:'A4'});
  assert.match(a4,/<w:pgSz w:w="11906" w:h="16838"\/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/);
  assert.match(a4,/w:val="164B6B"/,'A4 alone keeps the colors');
  const gray=onPaper(xml,{gray:true});
  assert.match(gray,/<w:color w:val="3F3F3F"\/><w:shd w:val="clear" w:fill="EBEBEB"\/><w:top w:val="single" w:color="4C4C4C"\/><w:color w:val="auto"\/>/);
  assert.match(gray,/w:w="12240"/,'black and white alone keeps the paper');
});
