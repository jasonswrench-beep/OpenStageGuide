// The Export list beside Make the workbook (src/guide-pane.mjs): in Word's pane it is not shown; in the program it makes the workbook itself and
// asks the program's page for the rest (program/ui/app.js, the same commands as File > Save as...). Not native Word.
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {DOMParser,XMLSerializer} from '@xmldom/xmldom';
import {dom} from './helpers/app-dom.mjs';
import {mountGuidePane,EXPORT_WORDS} from '../src/guide-pane.mjs';
import {createDemoAdapter} from '../src/guide-word.mjs';
import {started,click,addModule,addLesson,addBlock} from './helpers/guide-harness.mjs';
import fs from 'node:fs';

const OPTIONS=[...fs.readFileSync(new URL('../public/taskpane.html',import.meta.url),'utf8').matchAll(/<option value="([^"]+)">[^<]*<\/option>/g)].map(m=>m[1]);

test('the Export list offers the workbook and every file File > Save as... makes, and each has its words',()=>{
  for(const what of ['workbook','word','pdf','web','template','stats','backup'])assert.ok(OPTIONS.includes(what),what);
  for(const what of ['word','pdf','web','template','stats','backup'])assert.ok(EXPORT_WORDS[what],what);
  const app=fs.readFileSync(new URL('../program/ui/app.js',import.meta.url),'utf8');
  for(const what of Object.keys(EXPORT_WORDS))assert.match(app,new RegExp(`\\b${what}: \\(\\) =>`),what);
});

test('in Word\'s pane the Export list is not shown, and Export with the workbook chosen makes the workbook',async()=>{
  const a=await started('Reframing conflict');
  await addModule(a,'Recognize');await addLesson(a,'Listen','20');await addBlock(a,'ask','What is hard about it?');
  assert.equal(a.n('guide-export-box').hidden,true);
  await click(a,'guide-tab-workbook');
  a.n('guide-export-what').value='workbook';
  await click(a,'guide-export-go');
  assert.ok(a.adapter.openedDocuments()[0],a.n('guide-workbook-problem').textContent);
});

test('in the program the Export list is shown, and the guide\'s own files are asked of the program\'s page',async()=>{
  const ui=dom(),sent=[];
  ui.document.defaultView={parent:{postMessage:(m,origin)=>sent.push({m,origin})},location:{origin:'http://127.0.0.1:3850'}};
  const adapter=createDemoAdapter({DOMParserClass:DOMParser,SerializerClass:XMLSerializer});
  const p=mountGuidePane(ui.document,{adapter,soon:fn=>fn(),Zip:JSZip,xml:{DOMParserClass:DOMParser,SerializerClass:XMLSerializer}});
  await p.refresh();
  const n=id=>ui.nodes.get(id);
  assert.equal(n('guide-export-box').hidden,false);
  n('guide-export-what').value='pdf';
  await n('guide-export-go').onclick();
  assert.deepEqual(sent.at(-1),{m:{type:'osg-run',command:'export',what:'pdf'},origin:'http://127.0.0.1:3850'});
  n('guide-export-what').value='constructor';
  await n('guide-export-go').onclick();
  assert.equal(sent.length,1);
});
