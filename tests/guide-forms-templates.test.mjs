// The forms the program starts an author with (src/guide-forms-templates.mjs): each builds, reads back as a form, is numbered by Update guide,
// and is what the element builders make.
import test from 'node:test';
import assert from 'node:assert/strict';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {createDemoAdapter} from '../src/guide-word.mjs';
import {FORM_TEMPLATES,buildForm,templateById,certificateBody,CERTIFICATE_HEIGHT} from '../src/guide-forms-templates.mjs';
import JSZip from 'jszip';
import {docxFromPackage} from '../src/guide-docx.mjs';
import {startGuide,moduleHeading,lessonHeading,cueBlock} from '../src/guide-ooxml.mjs';
import {readSource,buildWorkbook} from '../src/guide-workbook.mjs';
import {leakCheck} from '../src/workbook-leak.mjs';
import {readForms,formPlan,newFormId,LABELS} from '../src/guide-forms.mjs';

const demo=()=>createDemoAdapter({DOMParserClass:DOMParser,SerializerClass:XMLSerializer});
async function add(a,spec){
  const id=newFormId(await a.paragraphs());
  await a.insert(ctx=>buildForm({id,...spec},ctx),{where:'start',spare:false});
  return id;
}

test('there are templates for the forms the author is likely to want, each with a name, a kind, a note and a body',()=>{
  assert.deepEqual(FORM_TEMPLATES.map(t=>t.id),['reading','worksheet','notes','checklist','rating','instrument','observer','evaluation','action','commitment','rolecards','matchup','twobytwo','forcefield','planning','timeline','techmaterials','roomsetup','roles','prework','followup','certificate']);
  for(const t of FORM_TEMPLATES){
    assert.ok(t.label&&t.note.length>10,t.id);
    assert.ok(LABELS.includes(t.kind),`${t.id}: ${t.kind} is a kind of form the guide knows`);
    assert.equal(typeof t.body,'function');
  }
  assert.equal(templateById('worksheet').label,'Blank worksheet');
  assert.equal(templateById('nope'),null);
});

test('every template makes a form that reads back as one, with its own id, the title it was given, and nothing the Review would stop it for',async()=>{
  const a=demo();
  const ids=[];
  for(const t of FORM_TEMPLATES)ids.push(await add(a,{template:t.id,title:`${t.label} for test`}));
  assert.equal(new Set(ids).size,FORM_TEMPLATES.length,'every id is its own');
  const paras=await a.paragraphs();
  const {forms}=readForms(paras);
  assert.equal(forms.length,FORM_TEMPLATES.length);
  for(const t of FORM_TEMPLATES)assert.ok(paras.some(p=>/^OSG Form Title/.test(p.style)&&p.text.endsWith(`: ${t.label} for test`)),t.id);
  const plan=formPlan(paras,{});
  assert.deepEqual(plan.issues.filter(i=>i.level==='fail'),[],'no issue that stops the guide');
  assert.ok(plan.issues.every(i=>i.rule==='FORM-PRINT-GROUP'),'only the ones about how many people there will be: '+JSON.stringify(plan.issues.map(i=>i.rule)));
});

test('Update guide numbers the forms the templates made, in the guide\'s order',async()=>{
  const a=demo();
  await add(a,{template:'worksheet',title:'First'});
  await add(a,{template:'checklist',title:'Second'});
  const plan=formPlan(await a.paragraphs(),{});
  assert.ok(plan.edits.length>=2,'there are titles to number');
  await a.applyEdits(plan.edits);
  const titles=(await a.paragraphs()).filter(p=>/^OSG Form Title/.test(p.style)).map(p=>p.text);
  assert.equal(titles.length,2);
  assert.ok(titles.every(t=>/^[A-Za-z]+ [A-Z0-9.]+: /.test(t)),'numbered: '+titles.join(' | '));
});

test('the kind and who it is for can be chosen; a kind that is not known falls back to the template\'s; a title is needed',async()=>{
  const a=demo();
  await add(a,{template:'worksheet',title:'Mine',label:'Cards',facilitator:true});
  await add(a,{template:'worksheet',title:'Theirs',label:'Not a kind'});
  const ps=(await a.paragraphs()).filter(p=>/^OSG Form Title/.test(p.style));
  const mine=ps.find(p=>p.text.endsWith(': Mine')),theirs=ps.find(p=>p.text.endsWith(': Theirs'));
  assert.match(mine.text,/^Cards/);
  assert.equal(mine.style,'OSG Form Title Facilitator','a form for the facilitator is marked so, and the workbook leaves it out');
  assert.match(theirs.text,/^Worksheet/);
  assert.equal(theirs.style,'OSG Form Title');
  const ctx={used:new Set(),docPr:1,lists:0,bullets:new Set(),sdt:0,pictures:[]};
  assert.throws(()=>buildForm({template:'worksheet',id:'f9',title:'   '},ctx),/Type a title/);
  assert.throws(()=>buildForm({template:'nope',id:'f9',title:'x'},ctx),/Choose a kind of form/);
});

test('a form made from a template has the print line, and its elements are the real thing: check boxes, a header row, lines and fields',async()=>{
  const a=demo();
  await add(a,{template:'observer',title:'Observed'});
  await add(a,{template:'worksheet',title:'Written'});
  const ps=await a.paragraphs();
  assert.equal(ps.filter(p=>p.style==='OSG Form Print').length,2);
  assert.match(ps.find(p=>p.style==='OSG Form Print').text,/^Print: 1 per person/);
  const xml=a.exportState().paragraphs.map(p=>p.xml).join('');
  assert.ok((xml.match(/<w14:checkbox/g)||[]).length>=6,'the observer form has check boxes in its Met and Not met columns');
  assert.match(xml,/<w:tblHeader/,'a header row');
  assert.equal(ps.filter(p=>p.style==='OSG Form Line').length,6,'six lines to write on in the worksheet');
  assert.ok(ps.some(p=>p.style==='OSG Form Field'),'a row of fields');
});

test('the planning kit templates are for the facilitator whatever was ticked, and pre-work and the follow-up roadmap are for everyone',()=>{
  const ctx={used:new Set(),docPr:1,lists:0,bullets:new Set(),sdt:0,pictures:[]};
  for(const id of ['timeline','techmaterials','roomsetup','roles'])assert.match(buildForm({template:id,id:'f9',title:'Mine',facilitator:false},ctx),/OSGFormTitleFacilitator/,id);
  for(const id of ['prework','followup','worksheet'])assert.doesNotMatch(buildForm({template:id,id:'f9',title:'Mine'},ctx),/OSGFormTitleFacilitator/,id);
  assert.ok(FORM_TEMPLATES.filter(t=>t.facilitator).length===4);
});

// ---- the certificate of completion: a whole landscape page, the same wherever it is opened
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const io={parse:x=>new DOMParser().parseFromString(x,'application/xml'),serialize:e=>new XMLSerializer().serializeToString(e)};
const PAGE={letter:{h:12240,w:15840},a4:{h:11906,w:16838}},MARGIN=1440;

test('the certificate is printed landscape, one to a person, and its frame has one exact height that fits landscape Letter and landscape A4',()=>{
  const t=templateById('certificate');
  assert.equal(t.orientation,'landscape');assert.equal(t.kind,'Form');
  const xml=buildForm({template:'certificate',id:'f1',title:'Certificate of completion'},{});
  assert.match(xml,/Print: 1 per person, landscape\./);
  const doc=io.parse(`<w:body xmlns:w="${W}">${certificateBody()}</w:body>`);
  const ps=Array.from(doc.getElementsByTagNameNS(W,'p'));
  // Every line has an exact height; with the frame's top and bottom space that is the whole frame.
  const sum=ps.reduce((n,p)=>{const s=p.getElementsByTagNameNS(W,'spacing')[0];assert.equal(s.getAttributeNS(W,'lineRule'),'exact');return n+Number(s.getAttributeNS(W,'before'))+Number(s.getAttributeNS(W,'line'))+Number(s.getAttributeNS(W,'after'));},0);
  assert.equal(sum+2*24*20,CERTIFICATE_HEIGHT);
  // The form's title and print line and the paragraph that ends the section take under an inch; the rest of the page is the frame's.
  for(const paper of Object.values(PAGE))assert.ok(CERTIFICATE_HEIGHT+1440<=paper.h-2*MARGIN,`fits ${paper.h}`);
  // One frame: every line has the same border and indents, so Word draws them as one box, and no line is typed underscores.
  const borders=new Set(ps.map(p=>io.serialize(p.getElementsByTagNameNS(W,'pBdr')[0])+io.serialize(p.getElementsByTagNameNS(W,'ind')[0])));
  assert.equal(borders.size,1);
  assert.ok(!/_{3}/.test(doc.documentElement.textContent));
  assert.equal(doc.getElementsByTagNameNS(W,'ptab').length,4,'the lines to write on are tabs with a leader');
  assert.equal(doc.getElementsByTagNameNS(W,'tbl').length,0,'a form never uses a table to place things');
});

async function guideWithCertificate(){
  const a=demo();
  await a.insert(c=>startGuide({title:'A guide',standard:false},c),{where:'start',select:'last'});
  const n=(await a.paragraphs()).length;
  await a.insert(c=>moduleHeading(1,'First')+lessonHeading(1,1,'Start')+cueBlock({cue:'say',text:'Welcome everyone.',notes:'Smile.'},c),{where:'after',after:n-1,select:'last',spare:false});
  const id=newFormId(await a.paragraphs()),m=(await a.paragraphs()).length;
  await a.insert(c=>buildForm({template:'certificate',id,title:'Certificate of completion'},c),{where:'after',after:m-1,select:'last',spare:false});
  const k=(await a.paragraphs()).length;
  await a.insert(c=>cueBlock({cue:'say',text:'Thank you for coming.',audience:'everyone'},c),{where:'after',after:k-1,select:'last',spare:false});
  return a;
}

test('in the guide\'s Word file the certificate is a landscape section of its own, and the pages around it stay portrait',async()=>{
  const a=await guideWithCertificate();
  const zip=await JSZip.loadAsync(await docxFromPackage(await a.sourcePackage(),JSZip,io,{entries:a.exportState().paragraphs,title:'A guide'}));
  const doc=io.parse(await zip.file('word/document.xml').async('string'));
  const sections=Array.from(doc.getElementsByTagNameNS(W,'sectPr')).map(s=>s.getElementsByTagNameNS(W,'pgSz')[0].getAttributeNS(W,'orient')||'portrait');
  assert.deepEqual(sections,['portrait','landscape','portrait']);
  const body=Array.from(doc.getElementsByTagNameNS(W,'p')).map(p=>p.textContent);
  const at=body.findIndex(t=>/Certificate of Completion/.test(t)),landscapeEnd=body.findIndex((t,i)=>i>at&&t===''&&doc.getElementsByTagNameNS(W,'p')[i].getElementsByTagNameNS(W,'sectPr').length);
  assert.ok(at>0&&landscapeEnd>at,'the certificate is inside the landscape section');
  assert.ok(body.slice(landscapeEnd).some(t=>/Thank you for coming/.test(t)),'what follows is back on a portrait page');
});

test('in the participant workbook the certificate keeps its landscape page and its wide footer, and the workbook passes its leak check',async()=>{
  const a=await guideWithCertificate();
  const built=buildWorkbook(readSource(await a.sourcePackage(),{DOMParserClass:DOMParser}),{},{DOMParserClass:DOMParser,SerializerClass:XMLSerializer});
  assert.ok(built.files.some(f=>f.name==='word/footer2.xml'),'the landscape footer is there');
  const doc=io.parse(built.files.find(f=>f.name==='word/document.xml').text);
  const orient=Array.from(doc.getElementsByTagNameNS(W,'sectPr')).map(s=>s.getElementsByTagNameNS(W,'pgSz')[0].getAttributeNS(W,'orient')||'portrait');
  assert.deepEqual(orient,['portrait','landscape','portrait']);
  assert.ok(doc.documentElement.textContent.includes('Certificate of Completion'));
  assert.ok(!doc.documentElement.textContent.includes('Print: 1 per person'),'the print line is for the facilitator');
  const leak=leakCheck({files:built.files,facilitatorTexts:built.facilitatorTexts,allowedTexts:built.allowedTexts,expectedTitle:built.workbookTitle},{DOMParserClass:DOMParser});
  assert.equal(leak.passed,true,leak.summary);
});
