// Where files are saved (scripts/save-places.mjs and the server's /api/export and /api/places), and the page's side (src/save-out.mjs,
// program/ui/places.js). The computer's own Save and folder windows are never opened here: each test hands the server a stand-in that answers
// as the person would have.
import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {EventEmitter} from 'node:events';
import {startProjectServer} from '../scripts/project-server.mjs';
import {SAVE_KINDS,kindOf,suggestedName,withExtension,createPlaces,nativeDialogs,PLACES_FILE} from '../scripts/save-places.mjs';
import {saveOut,savedNote,savedAs,downloadedTail,offered} from '../src/save-out.mjs';
import {placesWords} from '../program/ui/places.js';
import {SETTINGS_FILE} from '../src/program-settings.mjs';
import {serializeProject} from '../src/guide-project.mjs';

const snapshot={version:'0-test',buildId:'test-build',record:{},read:()=>null};
const b64=text=>Buffer.from(text).toString('base64');

// A stand-in for the computer's windows: each answer is taken from the list in turn; what each window was asked is kept.
function fakeDialogs(answers=[]){
  const asked=[];
  return {asked,available:true,
    async saveFile(o){asked.push({kind:'save',...o});const a=answers.shift();if(a instanceof Error)throw a;return typeof a==='function'?a(o):a??null;},
    async chooseFolder(o){asked.push({kind:'folder',...o});const a=answers.shift();if(a instanceof Error)throw a;return typeof a==='function'?a(o):a??null;},
    async reveal(folder){asked.push({kind:'reveal',folder});}
  };
}

async function withServer(fn,{dialogs=fakeDialogs(),rememberPlaces=false,file=null,before}={}){
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'osg-places-'));
  const folder=path.join(dir,'Guides'),data=path.join(dir,'Data'),downloads=path.join(dir,'Downloads');
  fs.mkdirSync(folder);fs.mkdirSync(downloads);
  await before?.({dir,folder,data,downloads});
  const s=await startProjectServer({...(file?{file:path.join(dir,file)}:{folder}),port:0,snapshot,dataFolder:data,dialogs,rememberPlaces,downloads,updateCheck:false});
  const call=(method,urlPath,body)=>new Promise((resolve,reject)=>{
    const req=http.request({host:'127.0.0.1',port:s.port,path:urlPath,method,headers:{Host:`127.0.0.1:${s.port}`,'Content-Type':'application/json'}},res=>{let d='';res.on('data',c=>d+=c);res.on('end',()=>resolve({status:res.statusCode,json:()=>JSON.parse(d)}));});
    req.on('error',reject);if(body!==undefined)req.write(JSON.stringify(body));req.end();
  });
  try{await fn({dir,folder,data,downloads,dialogs,server:s,get:p=>call('GET',`/api/${p}`),post:(p,b)=>call('POST',`/api/${p}`,b??{})});}
  finally{await s.close();fs.rmSync(dir,{recursive:true,force:true});}
}

test('only the kinds of file the program makes are saved, and a suggested name keeps no folder',()=>{
  for(const ext of ['docx','dotx','pdf','html','pptx','json','zip','txt','csv','pstat','openscroll'])assert.ok(SAVE_KINDS[ext],ext);
  assert.equal(kindOf('Guide.DOCX'),'docx');
  assert.equal(kindOf('Guide backup 2026-12-06.guide-project.json'),'json');
  assert.equal(kindOf('run.exe'),null);
  assert.equal(kindOf('noextension'),null);
  assert.equal(kindOf('x.constructor'),null);
  assert.equal(suggestedName('..\\..\\Windows\\evil.docx'),'evil.docx');
  assert.equal(suggestedName('a/b/c: "d".pdf'),'c d .pdf');
  assert.equal(suggestedName(''),'file');
  assert.equal(withExtension('C:\\x\\My guide','docx'),'C:\\x\\My guide.docx');
  assert.equal(withExtension('C:\\x\\My guide.DOCX','docx'),'C:\\x\\My guide.DOCX');
});

test('the places kept are full paths only, and a damaged file is read as none',async()=>{
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'osg-kept-'));
  try{
    const p=createPlaces(dir);
    assert.deepEqual(await p.read(),{});
    const abs=path.join(dir,'Out');
    await p.set('exports',abs);
    assert.deepEqual(await p.read(),{exports:abs});
    fs.writeFileSync(path.join(dir,PLACES_FILE),JSON.stringify({guides:'relative\\folder',exports:abs,other:'x'}));
    assert.deepEqual(await p.read(),{exports:abs});
    fs.writeFileSync(path.join(dir,PLACES_FILE),'{not json');
    assert.deepEqual(await p.read(),{});
    await p.set('exports',null);
    assert.deepEqual(await p.read(),{});
  }finally{fs.rmSync(dir,{recursive:true,force:true});}
});

test('a file the program made is written where the person chose, the Save window starts in Downloads, then where the last one went',async()=>{
  await withServer(async({dir,downloads,dialogs,post,get})=>{
    const out=path.join(dir,'Course files');fs.mkdirSync(out);
    dialogs.asked.length=0;
    const first=await post('export',{name:'Reframing conflict.docx',base64:b64('word bytes')});
    assert.equal(first.status,200);
    const saved=first.json();
    assert.equal(saved.saved,true);
    assert.equal(saved.path,path.join(out,'My copy.docx'));
    assert.equal(fs.readFileSync(saved.path,'utf8'),'word bytes');
    assert.equal(dialogs.asked[0].folder,downloads);
    assert.equal(dialogs.asked[0].name,'Reframing conflict.docx');
    assert.equal(dialogs.asked[0].ext,'docx');
    const second=await post('export',{name:'Reframing conflict.pdf',base64:b64('pdf bytes')});
    assert.equal(second.json().path,path.join(out,'Reframing conflict.pdf'));
    assert.equal(dialogs.asked[1].folder,out);
    const places=(await get('places')).json();
    assert.equal(places.exports,out);
    assert.equal(places.exportsChosen,true);
  },{dialogs:fakeDialogs([o=>path.join(path.dirname(o.folder),'Course files','My copy'),o=>path.join(o.folder,o.name)])});
});

test('closing the Save window saves nothing; a second window while one is open is refused',async()=>{
  let release;
  const slow=new Promise(r=>{release=r;});
  await withServer(async({dir,post})=>{
    const cancelled=await post('export',{name:'G.pdf',base64:b64('x')});
    assert.deepEqual(cancelled.json(),{cancelled:true});
    const pending=post('export',{name:'G.pdf',base64:b64('x')});
    await new Promise(r=>setTimeout(r,50));
    const busy=await post('export',{name:'G.pdf',base64:b64('x')});
    assert.equal(busy.status,409);
    assert.equal(busy.json().code,'busy');
    release(path.join(dir,'G.pdf'));
    assert.equal((await pending).json().saved,true);
  },{dialogs:fakeDialogs([null,()=>slow])});
});

test('a kind the program does not make is left to the browser, and bytes that are not whole are refused, before any window opens',async()=>{
  await withServer(async({post,dialogs})=>{
    const exe=await post('export',{name:'setup.exe',base64:b64('x')});
    assert.deepEqual(exe.json(),{download:true,code:'kind'});
    const broken=await post('export',{name:'G.docx',base64:'abc'});
    assert.equal(broken.status,400);
    assert.equal(dialogs.asked.length,0);
  });
});

test('the program\'s own data folder is never a place to save to',async()=>{
  let dataFolder='';
  await withServer(async({post,data})=>{
    const r=await post('export',{name:'G.docx',base64:b64('x')});
    assert.equal(r.status,400);
    assert.equal(fs.existsSync(path.join(data,'G.docx')),false);
    // Nor is a path that is not a full one (a window answers with full paths only).
    const relative=await post('export',{name:'G.docx',base64:b64('x')});
    assert.equal(relative.status,400);
  },{before:({data})=>{dataFolder=data;},dialogs:fakeDialogs([()=>path.join(dataFolder,'G.docx'),o=>o.name])});
});

test('without a window for choosing (no zenity, say) the page is told so, and makes it an ordinary download',async()=>{
  await withServer(async({post,get})=>{
    const r=await post('export',{name:'G.docx',base64:b64('x')});
    assert.deepEqual(r.json(),{download:true,code:'no-dialog'});
    assert.equal((await get('places')).json().canChoose,false);
  },{dialogs:{available:false}});
  await withServer(async({post})=>{
    const r=await post('export',{name:'G.docx',base64:b64('x')});
    assert.deepEqual(r.json(),{download:true,code:'no-dialog'});
  },{dialogs:fakeDialogs([Object.assign(new Error('none'),{code:'no-dialog'})])});
});

test('the folder the Save window starts in can be chosen, and each folder can be opened',async()=>{
  await withServer(async({dir,folder,post,get,dialogs})=>{
    const out=path.join(dir,'Handouts');fs.mkdirSync(out);
    assert.equal((await post('places',{action:'exports'})).json().cancelled,true);
    const r=(await post('places',{action:'exports'})).json();
    assert.equal(r.places.exports,out);
    assert.equal((await get('places')).json().exports,out);
    await post('places',{action:'reveal',which:'guides'});
    await post('places',{action:'reveal',which:'exports'});
    assert.deepEqual(dialogs.asked.filter(a=>a.kind==='reveal').map(a=>a.folder),[folder,out]);
    assert.equal((await post('places',{action:'reveal',which:'C:\\Windows'})).status,400);
    assert.equal((await post('places',{action:'delete'})).status,400);
  },{dialogs:fakeDialogs([null,o=>path.join(path.dirname(o.folder),'Handouts')])});
});

test('choosing another guides folder closes the open guide, brings the settings along, and is kept for the next start',async()=>{
  const dialogs=fakeDialogs();
  await withServer(async({dir,folder,data,post,get})=>{
    const next=path.join(dir,'Elsewhere');
    fs.mkdirSync(next);
    fs.writeFileSync(path.join(folder,SETTINGS_FILE),JSON.stringify({zoom:'1.25'}));
    const made=(await post('new',{name:'First guide'})).json();
    assert.equal(made.current,'First guide.guide-project.json');
    dialogs.answers=[next];
    const r=(await post('places',{action:'guides'})).json();
    assert.equal(r.places.guides,next);
    assert.equal(r.state.current,null);
    assert.deepEqual(r.state.guides,[]);
    assert.equal(JSON.parse(fs.readFileSync(path.join(next,SETTINGS_FILE),'utf8')).zoom,'1.25');
    // The old guide stays where it was.
    assert.ok(fs.existsSync(path.join(folder,'First guide.guide-project.json')));
    const second=(await post('new',{name:'Second guide'})).json();
    assert.equal(second.current,'Second guide.guide-project.json');
    assert.ok(fs.existsSync(path.join(next,'Second guide.guide-project.json')));
    assert.equal(JSON.parse(fs.readFileSync(path.join(data,PLACES_FILE),'utf8')).guides,next);
    // The program's own data folder is refused.
    dialogs.answers=[data];
    assert.equal((await post('places',{action:'guides'})).status,400);
    assert.equal((await get('places')).json().guides,next);
  },{dialogs:Object.assign(dialogs,{
    async chooseFolder(o){dialogs.asked.push({kind:'folder',...o});return dialogs.answers.shift()??null;}
  })});
});

test('the guides folder chosen is used at the next start only where the program is asked to remember it, and only while it is there',async()=>{
  const kept=async({dir,data})=>{fs.mkdirSync(path.join(dir,'Chosen'));fs.mkdirSync(data,{recursive:true});fs.writeFileSync(path.join(data,PLACES_FILE),JSON.stringify({guides:path.join(dir,'Chosen')}));};
  await withServer(async({dir,get})=>{assert.equal((await get('places')).json().guides,path.join(dir,'Chosen'));},{rememberPlaces:true,before:kept});
  await withServer(async({folder,get})=>{assert.equal((await get('places')).json().guides,folder);},{rememberPlaces:false,before:kept});
  await withServer(async({folder,get})=>{assert.equal((await get('places')).json().guides,folder);},{rememberPlaces:true,before:async o=>{await kept(o);fs.rmSync(path.join(o.dir,'Chosen'),{recursive:true});}});
});

test('a program started for one guide file cannot change its folder',async()=>{
  await withServer(async({post,get})=>{
    assert.equal((await get('places')).json().single,true);
    assert.equal((await post('places',{action:'guides'})).status,400);
  },{file:'One.guide-project.json',before:({dir})=>{fs.writeFileSync(path.join(dir,'One.guide-project.json'),serializeProject({title:'One',paragraphs:[]}));}});
});

// ---- the operating system's windows: what is run, with the person's words kept out of the script
function fakeSpawn(reply){
  const runs=[];
  const spawnFn=(command,args,opts)=>{
    runs.push({command,args,env:opts.env});
    const child=new EventEmitter();child.stdout=new EventEmitter();child.stderr=new EventEmitter();child.kill=()=>{};
    setImmediate(()=>{const r=reply(command,args,opts);if(r.error){child.emit('error',r.error);return;}if(r.out)child.stdout.emit('data',r.out);child.emit('close',r.code??0);});
    return child;
  };
  return {runs,spawnFn};
}
test('on Windows the Save window is PowerShell\'s, and the name and folder reach it through the environment, never inside the script',async()=>{
  const {runs,spawnFn}=fakeSpawn(()=>({out:'C:\\Out\\G.docx'}));
  const d=nativeDialogs({platform:'win32',spawnFn});
  const name='a\'; Remove-Item C:\\ -Recurse; \'.docx';
  assert.equal(await d.saveFile({title:'Save',name,folder:'C:\\Out',ext:'docx'}),'C:\\Out\\G.docx');
  const run=runs[0];
  assert.match(run.command,/powershell\.exe$/i);
  assert.ok(run.args.includes('-STA')&&run.args.includes('-EncodedCommand'));
  const script=Buffer.from(run.args.at(-1),'base64').toString('utf16le');
  assert.ok(script.includes('SaveFileDialog'));
  assert.ok(!script.includes('Remove-Item'));
  assert.equal(run.env.OSG_DLG_NAME,name);
  assert.equal(run.env.OSG_DLG_FILTER,'Word document (*.docx)|*.docx');
  const none=nativeDialogs({platform:'win32',spawnFn:fakeSpawn(()=>({out:''})).spawnFn});
  assert.equal(await none.chooseFolder({title:'x',folder:''}),null);
  const broken=nativeDialogs({platform:'win32',spawnFn:fakeSpawn(()=>({code:1,out:''})).spawnFn});
  await assert.rejects(()=>broken.saveFile({title:'x',name:'G.pdf',folder:'',ext:'pdf'}),/could not be shown/);
});
test('on Linux without zenity there is no window, and the page is told so',async()=>{
  const d=nativeDialogs({platform:'linux',spawnFn:fakeSpawn(()=>({error:Object.assign(new Error('spawn zenity ENOENT'),{code:'ENOENT'})})).spawnFn});
  await assert.rejects(()=>d.saveFile({title:'x',name:'G.pdf',folder:'/tmp',ext:'pdf'}),e=>e.code==='no-dialog');
});

// ---- the page's side
const answer=(status,body)=>async()=>({status,ok:status>=200&&status<300,json:async()=>body});
test('the page saves through the program, and falls back to the browser\'s download where there is no window or no program',async()=>{
  const downloads=[];
  const download=(bytes,name,type)=>downloads.push({text:new TextDecoder().decode(bytes),name,type});
  let sent=null;
  const saved=await saveOut('a,b\n1,2','Map.csv','text/csv',{download,fetchFn:async(url,init)=>{sent={url,body:JSON.parse(init.body)};return {status:200,ok:true,json:async()=>({saved:true,path:'C:\\Out\\Map.csv',name:'Map.csv'})};}});
  assert.deepEqual(saved,{how:'saved',path:'C:\\Out\\Map.csv',name:'Map.csv'});
  assert.equal(sent.url,'/api/export');
  assert.equal(Buffer.from(sent.body.base64,'base64').toString(),'a,b\n1,2');
  assert.equal(downloads.length,0);
  assert.deepEqual(await saveOut(new Uint8Array([1]),'G.pdf','application/pdf',{download,fetchFn:answer(200,{cancelled:true})}),{how:'cancelled'});
  for(const [status,body] of [[200,{download:true,code:'no-dialog'}],[404,null],[200,{download:true,code:'kind'}]]){
    assert.equal((await saveOut('x','G.docx','t',{download,fetchFn:answer(status,body)})).how,'downloaded');
  }
  assert.equal((await saveOut('x','G.docx','t',{download,fetchFn:async()=>{throw new TypeError('no server');}})).how,'downloaded');
  assert.equal(downloads.length,4);
  await assert.rejects(()=>saveOut('x','G.docx','t',{download,fetchFn:answer(409,{error:'A window for choosing a place is already open. Finish with it first.',code:'busy'})}),/already open/);
});
test('the messages say where the file went, or that nothing was saved',async()=>{
  assert.equal(savedNote({how:'saved',path:'C:\\Out\\G.docx'}),'It is saved as C:\\Out\\G.docx.');
  assert.match(savedNote({how:'cancelled'}),/^Nothing was saved/);
  assert.match(savedNote({how:'downloaded',name:'G.docx'}),/downloaded as "G\.docx"\. Open it from your Downloads folder/);
  assert.equal(savedAs({how:'saved',path:'C:\\G.pdf'},'G.pdf'),'C:\\G.pdf');
  assert.equal(savedAs({how:'downloaded',name:'G.pdf'},'G.pdf'),'G.pdf');
  assert.equal(downloadedTail({how:'saved'}),'');
  assert.match(downloadedTail({how:'downloaded'}),/Downloads folder/);
  // Word's pane says nothing back about its download: the tool keeps its own words.
  assert.equal(await offered(undefined),null);
  assert.equal((await offered(Promise.resolve({how:'saved',path:'p'}))).how,'saved');
});
test('the Where files are saved window names each folder and what happens when it changes',()=>{
  const w=placesWords({guides:'C:\\Docs\\OpenStage Guides',backups:'C:\\Docs\\OpenStage Guides',backupsKept:3,exports:'C:\\Users\\me\\Downloads',exportsChosen:false,canChoose:true,single:false});
  assert.equal(w.guides.path,'C:\\Docs\\OpenStage Guides');
  assert.match(w.guides.note,/closes the guide that is open/);
  assert.match(w.backups.note,/last 3 versions as files that end in \.bak/);
  assert.match(w.exports.note,/your Downloads folder, until you save somewhere else/);
  const fixed=placesWords({guides:'G',backups:'G',backupsKept:3,exports:'E',exportsChosen:true,canChoose:false,single:true});
  assert.match(fixed.guides.note,/cannot be changed here/);
  assert.match(fixed.exports.note,/no window for choosing a place/);
});

test('the installer carries every script the server imports, save-places.mjs among them',()=>{
  const server=fs.readFileSync(new URL('../scripts/project-server.mjs',import.meta.url),'utf8');
  const prepare=fs.readFileSync(new URL('../shell/prepare.mjs',import.meta.url),'utf8');
  const own=[...server.matchAll(/from '\.\/([^']+\.mjs)'/g)].map(m=>m[1]);
  assert.ok(own.includes('save-places.mjs'));
  for(const name of own)assert.ok(prepare.includes(`"${name}"`),name);
});
