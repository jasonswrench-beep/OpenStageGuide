// Real-browser check of the program (program/): the welcome page, a new guide, the tools beside it, a tool from a menu, Update guide, the guide
// drawn from the project, closing and opening again, the command search and the keys window, and what the page may not do.
// It needs Playwright, which this repository does not depend on: set PLAYWRIGHT_DIR to the playwright package folder
// (for example <your folder>/playwright-tools/node_modules/playwright), then run  node scripts/check-program-browser.mjs  from the repository
// root. It starts its own server on port 3852 with a scratch guides folder, and stops it again. Screenshots go to a temporary folder named
// in the last line.
import {createRequire} from 'node:module';
import {spawn,spawnSync} from 'node:child_process';
import fs from 'node:fs';
import JSZip from 'jszip';
import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {serializeProject} from '../src/guide-project.mjs';
import {findEdge} from './pdf-maker.mjs';
import {checkPstat,readPstat} from '@openstage/pstat';
const require=createRequire(import.meta.url);
if(!process.env.PLAYWRIGHT_DIR){console.error('Set PLAYWRIGHT_DIR to the playwright package folder.');process.exit(2);}
const {chromium}=require(process.env.PLAYWRIGHT_DIR);
const APP=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const RUN=fs.mkdtempSync(path.join(os.tmpdir(),'osg-program-check-'));
const SHOTS=path.join(RUN,'shots'),GUIDES=path.join(RUN,'guides');
fs.mkdirSync(SHOTS);
const PORT=3852,BASE=`http://127.0.0.1:${PORT}`;
let pass=0,fail=0;
const ok=(cond,what)=>{if(cond){pass++;console.log('PASS',what);}else{fail++;console.log('FAIL',what);}};

// (Check for updates is turned off for the run, so that nothing here reaches the network; its answer is then the one that says so.)
const server=spawn(process.execPath,['scripts/project-server.mjs','--folder',GUIDES,'--port',String(PORT)],{cwd:APP,stdio:['ignore','pipe','pipe'],env:{...process.env,OPENSTAGE_SAVE_WINDOW:'off',OPENSTAGE_UPDATE_CHECK:'off'}});
console.log('server pid',server.pid);
await new Promise((res,rej)=>{let t='';server.stdout.on('data',d=>{t+=d;if(/OpenStage Guide at/.test(t))res();});server.stderr.on('data',d=>rej(new Error(String(d))));setTimeout(()=>rej(new Error('server did not start')),15000);});

let browser;
try{
  browser=await chromium.launch();
  const page=await browser.newPage({viewport:{width:1280,height:800}});
  const problems=[];
  page.on('pageerror',e=>problems.push(String(e)));
  page.on('console',m=>{if(m.type()==='error'||/Refused|violat/i.test(m.text()))problems.push(m.text());});
  const shot=name=>page.screenshot({path:path.join(SHOTS,name)});
  // Who saves the guide: every request that stores the project, and the page it came from.
  const stores=[];
  page.on('request',r=>{if(r.method()==='PUT'&&r.url().endsWith('/project'))stores.push(new URL(r.frame().url()).pathname);});

  // ---- the welcome page
  await page.goto(`${BASE}/`);
  await page.waitForSelector('#welcome-new');
  ok(page.url().endsWith('/program/'),'the address / goes to the program');
  ok((await page.locator('h1').innerText())==='OpenStage Guide','the welcome page has its heading');
  ok(await page.locator('main#main').count()===1&&await page.locator('a.skip').count()===1,'a main region and a skip link');
  ok((await page.locator('[role=menubar] > .menubar-slot').count())===15,'fifteen menus: File, Edit, Insert, Format, View, Design, Start, Sections, Activities, Slides, Assessment, eLearning, Check & Plan, Make, Help');
  ok(await page.locator('#bar-buttons button').count()===0,'no guide buttons on the navy bar before a guide is open');
  ok(/no guides yet/i.test(await page.locator('.recent').innerText()),'it says there are no guides yet');
  await shot('1-welcome.png');

  // ---- a tool cannot be used with no guide
  await page.getByRole('menuitem',{name:/^Sections/}).click();
  const addModule=page.getByRole('menuitem',{name:/Add module/});
  ok((await addModule.getAttribute('aria-disabled'))==='true','Add module is dimmed with no guide open');
  await page.keyboard.press('Escape');
  // No menu lets a label run into its shortcut or out of its row. (The Edit menu's "Move module or lesson down" once did: the menu stayed at its
  // minimum width, worked out from the slot it hangs from, which is as narrow as the word "Edit".)
  {
    const faults=[];
    const slots=await page.locator('[role=menubar] > .menubar-slot').count();
    for(let i=0;i<slots;i++){
      const slot=page.locator('[role=menubar] > .menubar-slot').nth(i);
      await slot.locator('button.menubar-item').click();
      faults.push(...await slot.evaluate(s=>{
        const out=[];
        for(const item of s.querySelectorAll('.menu .menu-item')){
          const label=item.querySelector('.menu-label'),keys=item.querySelector('.menu-keys');
          if(!label||!keys)continue;
          const range=document.createRange();range.selectNodeContents(label);
          const t=range.getBoundingClientRect(),k=keys.getBoundingClientRect(),row=item.getBoundingClientRect();
          if((keys.textContent.trim()&&t.right>k.left-4)||t.right>row.right-6)out.push(label.textContent);
        }
        return out;
      }));
      await page.keyboard.press('Escape');
    }
    ok(slots===15&&faults.length===0,'no menu has a label running into its shortcut or out of its row'+(faults.length?': '+faults.join(', '):''));
  }

  // ---- a new guide
  await page.click('#welcome-new');
  ok(await page.locator('dialog[open] h2').innerText()==='New guide','the New guide dialog opens');
  ok(await page.evaluate(()=>document.activeElement?.id)==='dlg-name','focus starts in the name box');
  await page.getByRole('button',{name:'Create'}).click();
  ok(/Type a name first/.test(await page.locator('dialog[open] .problem').innerText()),'an empty name is refused in the dialog');
  // A name Windows does not allow is refused in the same dialog, which stays open with what was typed (it once closed and left a message behind).
  await page.fill('#dlg-name','Con');
  await page.press('#dlg-name','Enter');
  await page.waitForFunction(()=>/Windows does not allow that name/.test(document.querySelector('dialog[open] .problem')?.textContent||''),null,{timeout:10000});
  ok(await page.locator('dialog[open]').count()===1&&await page.inputValue('#dlg-name')==='Con'&&await page.locator('dialog[open] .problem').isVisible(),'a name Windows does not allow is refused in the dialog, which stays open with the name still in it');
  ok(!files(GUIDES).some(f=>/^con\./i.test(f)),'and no guide was made');
  // The server's refusal (400) is what the browser logs for it; that one message is expected here and is not a fault of the page.
  let refused=-1;
  for(let i=0;i<20&&refused<0;i++){refused=problems.findIndex(p=>/status of 400/.test(p));if(refused<0)await page.waitForTimeout(100);}
  ok(refused>=0,'the refusal was the server\'s 400, which the check expects');
  if(refused>=0)problems.splice(refused,1);
  await page.fill('#dlg-name','Reframing conflict');
  await shot('2-new-dialog.png');
  await page.press('#dlg-name','Enter');
  await page.waitForSelector('#tools-frame');
  const fr=page.frameLocator('#tools-frame');
  await fr.locator('#guide-start').waitFor({state:'visible',timeout:15000});
  ok((await page.locator('.bar-context-name').innerText())==='Reframing conflict','the navy bar names the open guide');
  ok(await page.locator('#bar-buttons button').count()===2&&await page.locator('#bar-buttons .primary').count()===0,'two buttons on the bar, Review guide and Update guide: the workbook and the facilitator guide are made from the Make menu');
  ok((await page.locator('#tools-frame').getAttribute('title'))==='Guide tools','the frame has a title');
  const frameDoc=page.frames().find(f=>f.url().includes('/program/tools'));
  ok(!!frameDoc&&!await frameDoc.evaluate(()=>!!document.querySelector('script[src*="appsforoffice"]')),'the tools page has no Office.js');
  ok(await frameDoc.evaluate(()=>getComputedStyle(document.querySelector('header')).display==='none'),'the pane\'s own header is not shown in the program');
  ok(files(GUIDES).includes('Reframing conflict.guide-project.json'),'the guide is a file in the guides folder');
  await shot('3-guide-open.png');
  // The tools beside the guide stay where they are when the content region takes focus, which a click on empty room beside the page does (main can be
  // focused). A focus rule once brought main's padding and its 1400-pixel width back, so the tools jumped to the left and the page grew a scrollbar.
  {
    const place=()=>page.evaluate(()=>{const t=document.querySelector('.work-tools').getBoundingClientRect();return {x:Math.round(t.x),right:Math.round(t.right),scrolls:document.documentElement.scrollHeight>document.documentElement.clientHeight};});
    const placed=await place();
    const room=await page.locator('#work-guide').boundingBox();
    await page.mouse.click(room.x+4,room.y+room.height-30);
    ok(await page.evaluate(()=>document.activeElement===document.querySelector('main')),'a click on empty room beside the guide puts focus on the content region');
    const kept=await place();
    ok(kept.x===placed.x&&kept.right===placed.right&&!kept.scrolls&&!placed.scrolls,'and the tools beside the guide stay where they were, with no scrollbar on the page');
    ok(await page.evaluate(()=>{const s=getComputedStyle(document.querySelector('main'));return s.paddingTop==='0px'&&s.maxWidth==='none'&&s.marginLeft==='0px';}),'because the content region keeps no padding, no width limit and no margin while it has focus');
  }

  // ---- write in the tools, see it in the guide
  await fr.locator('#guide-title').fill('Reframing conflict');
  await fr.locator('#guide-title').press('Enter');
  await fr.locator('#guide-build').waitFor({state:'visible',timeout:15000});
  await page.waitForFunction(()=>/Reframing conflict/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  ok(true,'the guide is drawn after the tools save: its title is on the page');
  await page.waitForFunction(()=>document.querySelector('.bar-context-state')?.getAttribute('data-state')==='saved',null,{timeout:10000});
  ok((await page.locator('.bar-context-state').innerText())==='Saved','the navy bar says Saved');
  ok(/Acknowledgements/.test(await page.locator('#work-guide').innerText()),'the standard pages are drawn');

  // ---- a tool from a menu
  await page.getByRole('menuitem',{name:/^Sections/}).click();
  ok((await page.getByRole('menuitem',{name:/Add module/}).getAttribute('aria-disabled'))!=='true','Add module can be used now');
  await shot('4-write-menu.png');
  await page.getByRole('menuitem',{name:/Add module/}).click();
  await fr.locator('#guide-new-title').waitFor({state:'visible',timeout:10000});
  await fr.locator('#guide-new-title').fill('Naming the feeling');
  await fr.locator('#guide-add-module').click();
  await page.waitForFunction(()=>/Module 1: Naming the feeling/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  ok(true,'a module added in the tools appears in the guide');
  // What the tools said stays pinned at the top of their pane while buttons are used, and stops being pinned while a box is typed in, so it never covers what is written.
  const pinned=()=>fr.locator('#guide-status').evaluate(e=>getComputedStyle(e).position);
  await fr.locator('#guide-status').waitFor({state:'visible',timeout:5000});
  ok(await pinned()==='sticky','what the tools said is pinned at the top of their pane');
  await fr.locator('#guide-new-title').focus();
  ok(await pinned()==='static','and is not pinned while a box is being typed in');
  await fr.locator('#guide-new-title').blur();
  ok(await pinned()==='sticky','and is pinned again when the box is left');
  await shot('5-module-added.png');

  // ---- a button on the navy bar
  await page.getByRole('button',{name:'Update guide'}).click();
  await page.waitForTimeout(600);
  ok(!problems.length,'nothing went wrong in the page so far: '+JSON.stringify(problems.slice(0,2)));
  // The contents table Update guide fills in is drawn under "Contents": an entry for each module, at its own level, with no page number (Word gives those).
  await page.waitForFunction(()=>[...document.querySelectorAll('#work-guide .g-toc')].some(e=>/Module 1: Naming the feeling/.test(e.textContent)),null,{timeout:10000});
  const toc=await page.locator('#work-guide .g-toc').evaluateAll(els=>els.map(e=>[e.className,e.textContent]));
  ok(toc.some(([c,t])=>c==='g-toc g-toc-1'&&t==='Module 1: Naming the feeling')&&toc.some(([c,t])=>c==='g-toc g-toc-2'&&t==='About This Guide')&&toc.every(([,t])=>!t.includes('	')),'Update guide fills the Contents list in, drawn in the guide at its levels, with no page numbers: '+JSON.stringify(toc.slice(0,3)));

  // ---- the workbook reaches the author: there is no Word to open it in, so it is a real download
  // (a workbook needs something for learners in the guide: a highlight block, added from the Activities menu)
  await page.getByRole('menuitem',{name:/^Activities/}).click();
  await page.getByRole('menuitem',{name:/Instructional cues/i}).click();
  await fr.locator('#guide-cue-highlight').evaluate(e=>{e.checked=true;e.dispatchEvent(new Event('change',{bubbles:true}));});
  await fr.locator('#guide-block-text').fill('Name the feeling first.');
  await fr.locator('#guide-block-form').evaluate(f=>f.requestSubmit());
  await page.waitForFunction(()=>/Name the feeling first\./.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  ok(true,'a block added in the tools appears in the guide');
  // its kind's picture is drawn in front of its name, from the program's own icon file, and it stays while the block's words are changed
  const iconOf=()=>page.evaluate(()=>{const row=[...document.querySelectorAll('#work-guide .g-cue')].find(r=>/Name the feeling first/.test(r.textContent||''));const img=row?.querySelector('img.g-icon');return img?{src:img.getAttribute('src'),alt:img.getAttribute('alt'),loaded:img.complete&&img.naturalWidth>0,w:Math.round(img.getBoundingClientRect().width),first:row.firstElementChild===img}:null;});
  let blockIcon=await iconOf();
  ok(!!blockIcon&&/^\/assets\/icons-doc\/highlight\.png$/.test(blockIcon.src)&&blockIcon.first,'the block has its kind\'s picture at the front: '+JSON.stringify(blockIcon));
  ok(!!blockIcon&&blockIcon.loaded&&blockIcon.w>16&&blockIcon.alt==='','and the picture is really there (it loads), a little bigger than the words, with no description of its own because the name beside it says it');
  await page.locator('#work-guide .g-cue',{hasText:'Name the feeling first'}).locator('.g-label').click();
  await page.waitForFunction(()=>document.activeElement?.isContentEditable===true,null,{timeout:5000});
  ok(await page.evaluate(()=>!!document.querySelector('#work-guide .g-editing > img.g-icon')),'while its words are changed the picture stays at the front');
  await page.keyboard.press('Escape');
  await page.waitForTimeout(300);
  ok(!!(await iconOf()),'and is there again afterwards');

  // ---- the menus of the tools, as the author listed them (2026-11-14), and the tools that are new
  const MENUS={Start:['Guide overview','Course settings','Course outline','Session templates'],Sections:['Add module','Learning outcomes','Add lesson','Lesson details'],Activities:['Add activity','Instructional cues','Activity library','Forms'],Slides:['Import slides','Update from slides'],Assessment:['Assessments','Learning alignment'],eLearning:['E-learning screens','E-learning cues'],'Check & Plan':['Review guide','Timing and agenda','Accessibility'],Make:['Delivery versions','Appearance','Generate materials','Session materials','Decks and slides','Reference pages','Layout','Facilitator guide','Participant workbook']};
  for(const [menu,names] of Object.entries(MENUS)){
    await page.getByRole('menuitem',{name:new RegExp('^'+menu.replace(/[&]/g,'\\$&'))}).click();
    const got=(await page.locator('[role=menu]:visible [role=menuitem]').allInnerTexts()).map(t=>t.replace(/\s+/g,' ').trim());
    ok(JSON.stringify(got)===JSON.stringify(names),menu+' menu: '+got.join(', '));
    await page.keyboard.press('Escape');
  }
  // Where each list lands, not only what it says: at the window's starting width (1360) and at 1140 and 1280 every list, the last menus' (Make, Help) included,
  // has to sit inside the page with its words whole. They used to hang from the left edge of their menu's name and ran off the right edge.
  const startSize=page.viewportSize();
  const MENU_NAMES=['File','Edit','Insert','Format','View','Start','Sections','Activities','Slides','Assessment','eLearning','Check','Make','Help'];
  for(const width of [1360,1280,1140]){
    await page.setViewportSize({width,height:startSize.height});await page.waitForTimeout(250);
    const out=[];
    for(const name of MENU_NAMES){
      await page.getByRole('menuitem',{name:new RegExp('^'+name)}).first().click();
      const box=await page.evaluate(()=>{const m=[...document.querySelectorAll('[role=menu]')].find(e=>e.getBoundingClientRect().width>0);if(!m)return null;const b=m.getBoundingClientRect();return {left:Math.round(b.left),right:Math.round(b.right),page:document.documentElement.clientWidth,cut:[...m.querySelectorAll('[role=menuitem],[role=menuitemcheckbox]')].filter(e=>e.scrollWidth>e.clientWidth+1).length};});
      if(!box||box.left<0||box.right>box.page||box.cut)out.push(name+' '+JSON.stringify(box));
      await page.keyboard.press('Escape');
    }
    ok(out.length===0,'at '+width+' px wide every menu list is inside the page with its words whole'+(out.length?': '+out.join('; '):''));
  }
  await page.setViewportSize(startSize);await page.waitForTimeout(250);
  const openFromMenu=async(menu,item)=>{await page.getByRole('menuitem',{name:new RegExp('^'+menu)}).click();await page.getByRole('menuitem',{name:item}).click();await page.waitForTimeout(300);};
  await openFromMenu('Sections',/Add lesson/);
  await fr.locator('#guide-lesson-title').waitFor({state:'visible',timeout:10000});
  ok(await fr.locator('#guide-new-title').isHidden(),'Add lesson shows the lesson\'s title and minutes and not the module\'s title');
  await openFromMenu('Sections',/Add module/);
  await fr.locator('#guide-new-title').waitFor({state:'visible',timeout:10000});
  ok(await fr.locator('#guide-lesson-title').isHidden(),'and Add module the module\'s title and not the lesson\'s');
  await openFromMenu('Sections',/Learning outcomes/);
  await fr.locator('#guide-cue-current',{hasText:/^Objective$/}).waitFor({timeout:10000});
  ok((await fr.locator('#guide-cue-current').innerText())==='Objective','Learning outcomes opens the block form on the Objective kind');
  await openFromMenu('eLearning',/E-learning cues/);
  await fr.locator('#guide-cue-current',{hasText:/^Screen title$/}).waitFor({timeout:10000});
  ok((await fr.locator('#guide-cue-current').innerText())==='Screen title','E-learning cues opens it on the e-learning kinds, at Screen title');
  await openFromMenu('Check',/Accessibility/);
  await fr.locator('#guide-review-heading',{hasText:/^Accessibility$/}).waitFor({timeout:15000});
  ok((await fr.locator('#guide-review-heading').innerText())==='Accessibility'&&await fr.locator('#guide-review-pdf-part').isHidden(),'Accessibility opens the document checks, without Save as PDF');
  await openFromMenu('Check',/Review guide/);
  await fr.locator('#guide-review-heading',{hasText:/^Review guide$/}).waitFor({timeout:15000});
  ok((await fr.locator('#guide-review-heading').innerText())==='Review guide','and Review guide the guide\'s own');
  await openFromMenu('Make',/^Participant workbook/);
  await fr.locator('#guide-workbook-go').waitFor({state:'visible',timeout:10000});
  const [download]=await Promise.all([page.waitForEvent('download',{timeout:20000}),fr.locator('#guide-workbook-go').click()]);
  ok(/\.docx$/.test(download.suggestedFilename()),'Make > Participant workbook downloads a Word file: '+download.suggestedFilename());
  const downloaded=await download.path();
  ok(!!downloaded&&fs.statSync(downloaded).size>2000,'the downloaded workbook is a real file');
  ok(/downloaded/i.test(await fr.locator('#guide-workbook-ok').innerText().catch(()=>'')),'the tools say it was downloaded');
  const zip=await JSZip.loadAsync(fs.readFileSync(downloaded));
  const media=Object.keys(zip.files).filter(n=>/^word\/media\//.test(n));
  const sizes=await Promise.all(media.map(async n=>(await zip.file(n).async('uint8array')).length));
  ok(media.length>=1&&sizes.every(n=>n>200),'the workbook\'s cue icons are the real pictures, not one-pixel stand-ins: '+JSON.stringify(sizes));
  await shot('5b-workbook.png');
  // The Export list beside Make workbook: in the program it is shown, and the guide's own files are made by the program's page. (This check runs
  // the server with OPENSTAGE_SAVE_WINDOW=off, so no Save window opens: the files are the browser's downloads, as where there is no such window.)
  ok(await fr.locator('#guide-export-box').isVisible(),'the Export list is shown beside Make workbook');
  await fr.locator('#guide-export-what').selectOption('web');
  const [webPage]=await Promise.all([page.waitForEvent('download',{timeout:20000}),fr.locator('#guide-export-go').click()]);
  ok(/\.html$/.test(webPage.suggestedFilename()),'Export with the web page chosen gives the guide as a web page: '+webPage.suggestedFilename());
  // File > Where files are saved: the guides folder, the backup copies beside each guide, and where made files go.
  await openFromMenu('File',/Where files are saved/);
  const places=page.locator('dialog[open]');
  await places.waitFor({state:'visible',timeout:10000});
  const placesText=await places.innerText();
  ok(/Where files are saved/.test(placesText)&&placesText.includes(GUIDES),'Where files are saved names the guides folder in full');
  ok(/last 3 versions as files that end in \.bak/.test(placesText),'and says where the backup copies are');
  ok(/no window for choosing a place, so the files the program makes go to your Downloads folder/.test(placesText)&&await places.getByRole('button',{name:/Choose/}).count()===0,'without a Save window it says made files go to Downloads, and offers no folder to choose');
  await shot('5c-places.png');
  await places.locator('.dialog-actions button.primary').click();
  ok(await page.locator('dialog[open]').count()===0,'Close closes it');

  // ---- the command search and the keys window
  await page.keyboard.press('Control+k');
  await page.locator('dialog.command-search').waitFor({state:'visible'});
  await page.keyboard.type('forms');
  await page.keyboard.press('Escape');
  await page.keyboard.press('Control+k');
  await page.keyboard.type('workbook');
  ok(/Participant workbook/.test(await page.locator('.cs-list').innerText()),'Ctrl+K finds a command by its name');
  await shot('6-search.png');
  await page.keyboard.press('Escape');
  ok(await page.locator('dialog[open]').count()===0,'Escape closes the search');
  await page.keyboard.press('Control+/');
  await page.locator('dialog.keys-dialog').waitFor({state:'visible'});
  ok((await page.locator('dialog.keys-dialog h2').innerText())==='Keyboard keys','Ctrl+/ opens the key list');
  await shot('7-keys.png');
  await page.keyboard.press('Escape');
  // The About window says the version, the license and what the program is made with, in a dialog with no sideways scrollbar.
  await page.getByRole('menuitem',{name:/^Help/}).click();
  await page.getByRole('menuitem',{name:/About OpenStage Guide/}).click();
  await page.locator('dialog[open] h2').waitFor({timeout:5000});
  const about=await page.evaluate(()=>{const d=document.querySelector('dialog[open]'),b=d.querySelector('.dialog-body');return {text:d.innerText,sideways:b.scrollWidth>b.clientWidth+1,fits:d.getBoundingClientRect().bottom<=innerHeight+1};});
  ok(/Version \d+\.\d+\.\d+, build [0-9a-f]{8}\./.test(about.text)&&!/prototype/i.test(about.text),'About says the version and the build');
  ok(/Apache License 2\.0/.test(about.text)&&/Made with/.test(about.text)&&/JSZip/.test(about.text)&&/SIL Open Font License/.test(about.text)&&/NOTICE file/.test(about.text),'and the license, what it is made with, and where the full notices are');
  ok(!about.sideways&&about.fits,'in a dialog with no sideways scrollbar that fits the window: '+JSON.stringify({sideways:about.sideways,fits:about.fits}));
  await page.keyboard.press('Escape');
  // Help > Check for updates: asks only when chosen, and says the answer in words (here: turned off, so nothing is asked of GitHub and no link is offered).
  await page.getByRole('menuitem',{name:/^Help/}).click();
  await page.getByRole('menuitem',{name:/Check for updates/}).click();
  await page.locator('dialog[open] h2').waitFor({timeout:5000});
  await page.waitForFunction(()=>/turned off on this computer/.test(document.querySelector('dialog[open]')?.textContent||''),null,{timeout:10000});
  const updates=await page.evaluate(()=>{const d=document.querySelector('dialog[open]'),b=d.querySelector('.dialog-body');return {title:d.querySelector('h2').textContent,text:d.innerText,links:d.querySelectorAll('a').length,sideways:b.scrollWidth>b.clientWidth+1};});
  ok(updates.title==='Check for updates'&&/Checking for updates is turned off on this computer\./.test(updates.text),'Check for updates says the answer in words: '+JSON.stringify(updates.text.slice(0,120)));
  ok(updates.links===0&&/asks GitHub only when you choose this/.test(updates.text)&&!updates.sideways,'with no link when it is off, a line saying what it does and does not do, and no sideways scrollbar');
  await page.keyboard.press('Escape');
  // And a search for "pdf" finds where a PDF comes from: Save as Word file, which Word can save as one.
  await page.keyboard.press('Control+k');
  await page.locator('dialog.command-search').waitFor({state:'visible'});
  await page.keyboard.type('pdf');
  ok(/Save as Word file/.test(await page.locator('.cs-list').innerText()),'a search for pdf finds Save as Word file');
  await page.keyboard.press('Escape');

  // ---- the keyboard reaches the menus
  await page.keyboard.press('F10');
  // (when the keyboard is in the tools' frame, F10 reaches the menus by a message to this page, so it is waited for, not read at once)
  const menus=await page.waitForFunction(()=>document.activeElement?.classList.contains('menubar-item'),null,{timeout:3000}).then(()=>true,()=>false);
  ok(menus,'F10 goes to the menus');
  await page.keyboard.press('Escape');

  // ---- a menu taller than the room under the bar (the Format menu in a short window) stays inside the window and scrolls, so its last command can be reached
  const normalSize=page.viewportSize();
  await page.setViewportSize({width:1000,height:600});
  await page.getByRole('menuitem',{name:/^Format/}).click();
  const tall=await page.evaluate(()=>{
    const m=document.querySelector('.menu:not([hidden])');
    const items=[...m.querySelectorAll('[role=menuitem]')];
    const box=m.getBoundingClientRect();
    m.scrollTop=m.scrollHeight;
    const last=items[items.length-1].getBoundingClientRect();
    return {bottom:Math.round(box.bottom),winH:innerHeight,scrolls:m.scrollHeight>m.clientHeight,lastShown:last.bottom<=innerHeight&&last.top>=0,lastText:items[items.length-1].textContent.trim()};
  });
  ok(tall.bottom<=tall.winH&&tall.scrolls&&tall.lastShown,'in a short window the Format menu stays inside it and scrolls to its last command ('+tall.lastText+'): '+JSON.stringify(tall));
  await page.keyboard.press('Escape');
  await page.setViewportSize(normalSize);

  // ---- close, and the guide is on the welcome page; open it again
  await page.getByRole('menuitem',{name:/^File/}).click();
  await page.getByRole('menuitem',{name:/Close guide/}).click();
  await page.waitForSelector('#welcome-new');
  ok(await page.locator('.recent li button').count()===1,'the closed guide is in the list');
  ok(await page.locator('#bar-buttons button').count()===0,'the bar has no guide buttons again');
  await page.locator('.recent li button').click();
  await page.waitForSelector('#tools-frame');
  await page.waitForFunction(()=>/Module 1: Naming the feeling/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  ok(true,'opened again, the guide is as it was');
  await page.getByRole('menuitem',{name:/^File/}).click();
  await page.getByRole('menuitem',{name:/Open guide/}).click();
  await page.locator('dialog[open] input[type=radio]').first().waitFor();
  ok(await page.locator('dialog[open] input[type=radio]').count()===1,'Open guide lists the guide');
  await shot('8-open-dialog.png');
  await page.keyboard.press('Escape');

  // ---- what the page may not do
  const before=problems.length;
  const csp=await page.evaluate(async()=>(await fetch('/program/')).headers.get('content-security-policy'));
  ok(/script-src 'self'/.test(csp||''),'the program\'s page has a content security policy');
  const bad=await page.evaluate(async()=>{
    const r=await fetch('/api/new',{method:'POST',headers:{'Content-Type':'text/plain'},body:'{"name":"x"}'});
    return r.status;
  });
  ok(bad===415,'a request in the wrong form is refused (415): '+bad);
  ok(files(GUIDES).filter(f=>f.endsWith('.guide-project.json')).length===1,'nothing refused made a guide');
  // (the one request above that was refused is the page's own probe, and the browser logs it)
  ok(stores.length>0&&stores.every(f=>f==='/program/'),'the guide is saved by the program page only, never by the tools frame: '+JSON.stringify([...new Set(stores)]));
  ok(problems.slice(0,before).length===0&&problems.slice(before).every(p=>/415/.test(p)),'no page errors or policy violations in the whole run: '+JSON.stringify(problems.slice(0,3)));

  // ---- a page left over from another tab: another guide is opened elsewhere, and this page's next save is refused and writes to neither guide
  const first=path.join(GUIDES,files(GUIDES).find(f=>f.endsWith('.guide-project.json')));
  const firstBefore=fs.readFileSync(first,'utf8');
  const other=await browser.newPage();
  await other.goto(`${BASE}/`);
  const made=await other.evaluate(async()=>(await fetch('/api/new',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name:'Opened in another tab'})})).status);
  ok(made===200,'a second tab makes and opens another guide');
  const second=path.join(GUIDES,'Opened in another tab.guide-project.json');
  const secondBefore=fs.readFileSync(second,'utf8');
  await page.getByRole('menuitem',{name:/^Sections/}).click();
  await page.getByRole('menuitem',{name:/Add module/}).click();
  await fr.locator('#guide-new-title').waitFor({state:'visible',timeout:10000});
  await fr.locator('#guide-new-title').fill('Written by a page that is out of date');
  await fr.locator('#guide-add-module').click();
  await page.waitForFunction(()=>/Nothing more is saved from this page/.test(document.querySelector('#status')?.textContent||''),null,{timeout:10000});
  ok(true,'the page left over from the first tab says it no longer saves');
  ok(fs.readFileSync(first,'utf8')===firstBefore&&fs.readFileSync(second,'utf8')===secondBefore,'and neither guide was written to');
  await other.close();

  // ---- a long guide scrolls inside its own pane and never makes the whole page scroll (a paragraph for screen readers inside the guide, positioned
  // absolutely, once stretched the page by what the guide was longer than the window, so scrolling past the end of the guide moved the page and left
  // empty space below the guide and the tools)
  fs.writeFileSync(path.join(GUIDES,'Long guide.guide-project.json'),serializeProject({title:'Long guide',paragraphs:Array.from({length:150},(_,i)=>({xml:`<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t xml:space="preserve">Paragraph ${i+1} of a long guide.</w:t></w:r></w:p>`,text:`Paragraph ${i+1} of a long guide.`,style:'Normal'}))}));
  const long=await browser.newPage({viewport:{width:1920,height:1009}});
  await long.goto(`${BASE}/`);
  await long.waitForSelector('#welcome-new,#work-guide');
  if(await long.locator('#work-guide').count()){
    await long.getByRole('menuitem',{name:/^File/}).click();
    await long.getByRole('menuitem',{name:/Close guide/}).click();
    await long.waitForSelector('#welcome-new');
  }
  await long.getByRole('button',{name:/Long guide/}).click();
  await long.waitForSelector('#work-guide .page');
  const layout=()=>long.evaluate(()=>{const g=document.querySelector('#work-guide'),w=document.querySelector('.work').getBoundingClientRect();return {inner:innerHeight,page:document.scrollingElement.scrollHeight,pageTop:document.scrollingElement.scrollTop,guideInner:g.scrollHeight,guideShown:g.clientHeight,workBottom:Math.round(w.bottom)};});
  for(const [w,h] of [[1920,1009],[1360,900],[1100,700]]){
    await long.setViewportSize({width:w,height:h});
    await long.waitForTimeout(300);
    const m=await layout();
    ok(m.guideInner>m.guideShown+500,`${w} x ${h}: the guide is longer than its pane, so it scrolls inside the pane`);
    ok(m.page<=m.inner,`${w} x ${h}: the page itself does not scroll (page ${m.page}, window ${m.inner})`);
    ok(m.workBottom===m.inner,`${w} x ${h}: the guide and the tools reach the bottom of the window (${m.workBottom} of ${m.inner})`);
  }
  await long.setViewportSize({width:1920,height:1009});
  await long.locator('#work-guide').evaluate(e=>{e.scrollTop=e.scrollHeight;});
  await long.mouse.move(700,500);
  await long.mouse.wheel(0,3000);
  await long.waitForTimeout(400);
  ok((await layout()).pageTop===0,'scrolling on past the end of the guide does not move the page');

  // ---- zoom: the guide's page is drawn bigger or smaller, and nothing else is (the menus and the tools keep their size)
  const zoomSizes=()=>long.evaluate(()=>{const p=document.querySelector('#work-guide .page'),q=e=>Math.round(document.querySelector(e).getBoundingClientRect().height*10)/10,w=e=>Math.round(document.querySelector(e).getBoundingClientRect().width*10)/10;
    return {zoom:getComputedStyle(p).zoom,pageWidth:Math.round(p.getBoundingClientRect().width),menus:q('#menu-row'),bar:q('.shell'),tools:w('.work-tools'),status:document.querySelector('#status').textContent,docScroll:document.scrollingElement.scrollHeight,inner:innerHeight};});
  const settingsNow=()=>long.evaluate(async()=>(await (await fetch('/api/settings')).json()).values['osg.zoom.v1']??null);
  const menuView=async name=>{await long.getByRole('menuitem',{name:/^View/}).click();await long.getByRole('menuitem',{name}).click();await long.waitForTimeout(250);};
  const s100=await zoomSizes();
  ok(s100.zoom==='1'&&s100.pageWidth>=780&&s100.pageWidth<=782,'the guide\'s page starts at 100% ('+JSON.stringify([s100.zoom,s100.pageWidth])+')');
  await menuView(/Zoom in/);
  let z=await zoomSizes();
  ok(z.zoom==='1.1'&&Math.abs(z.pageWidth-Math.round(s100.pageWidth*1.1))<=2,'View, Zoom in draws the guide\'s page at 110%: '+z.pageWidth+' wide');
  ok(z.menus===s100.menus&&z.bar===s100.bar&&z.tools===s100.tools,'the menus, the navy bar and the tools keep their size');
  ok(/Zoom 110%/.test(z.status),'it says so: '+z.status);
  await long.keyboard.press('Control+Alt+=');z=await zoomSizes();
  ok(z.zoom==='1.25','Ctrl+Alt+= goes on to 125%');
  await long.keyboard.press('Control+Alt+-');z=await zoomSizes();
  ok(z.zoom==='1.1','Ctrl+Alt+- goes back to 110%');
  await long.mouse.move(700,500);await long.keyboard.down('Control');await long.mouse.wheel(0,-120);await long.keyboard.up('Control');await long.waitForTimeout(250);
  ok((await zoomSizes()).zoom==='1.25','the mouse wheel with Ctrl held, over the guide, zooms in');
  await long.mouse.move(1700,500);await long.keyboard.down('Control');await long.mouse.wheel(0,-120);await long.keyboard.up('Control');await long.waitForTimeout(250);
  ok((await zoomSizes()).zoom==='1.25','but not over the tools');
  await long.locator('#tools-frame').waitFor({state:'visible'});
  const toolsFrame=long.frames().find(f=>f.url().includes('/program/tools'));
  const inTools=toolsFrame.locator('button:visible, input:visible, select:visible').first();
  await inTools.waitFor({state:'visible',timeout:10000});
  await inTools.focus();
  await long.keyboard.press('Control+Alt+=');await long.waitForTimeout(300);
  ok((await zoomSizes()).zoom==='1.5','Ctrl+Alt+= pressed in the tools zooms the guide\'s page');
  await long.keyboard.press('Control+=');await long.waitForTimeout(200);
  ok((await zoomSizes()).zoom==='1.5','Ctrl+= does not zoom (it is subscript in the guide\'s words)');
  ok(await settingsNow()==='1.5','the size is kept in the program\'s settings');
  ok((await zoomSizes()).docScroll<=(await zoomSizes()).inner,'a bigger page scrolls inside the guide\'s pane, not the window');
  // a paragraph can still be chosen and its words changed on a page that is drawn bigger
  await long.locator('#work-guide .page .g-para').nth(4).click();
  await long.keyboard.press('Home');
  await long.keyboard.type('ZOOMED ');
  await long.keyboard.press('Escape');
  await long.waitForTimeout(500);
  ok(/ZOOMED Paragraph 5 of a long guide\./.test(await long.locator('#work-guide .page').innerText()),'on a page drawn at 150% a paragraph is chosen by clicking it and its words are changed');
  await long.reload();
  await long.waitForSelector('#work-guide .page');
  ok((await zoomSizes()).zoom==='1.5','after the page is loaded again the size is still 150%');
  // the same zoom, as buttons at the right end of the formatting bar
  const zbar=long.getByRole('toolbar',{name:'Text formatting'});
  const zlevel=zbar.locator('.format-zoom-level');
  ok(await zbar.getByRole('group',{name:'Zoom'}).count()===1,'the formatting bar has a Zoom group');
  ok((await zlevel.innerText())==='150%','it shows the size the page is drawn at: 150%');
  const rightEdge=await long.evaluate(()=>{const b=document.querySelector('.format-bar').getBoundingClientRect(),g=document.querySelector('.format-zoom').getBoundingClientRect();return b.right-g.right;});
  ok(rightEdge>=0&&rightEdge<24,'at the right end of the bar ('+Math.round(rightEdge)+' px from its edge)');
  await zbar.getByRole('button',{name:'Zoom in'}).click();await long.waitForTimeout(250);
  ok((await zoomSizes()).zoom==='1.75'&&(await zlevel.innerText())==='175%','the Zoom in button goes to 175% and the bar says so');
  await zbar.getByRole('button',{name:'Zoom out'}).click();await long.waitForTimeout(250);
  ok((await zoomSizes()).zoom==='1.5'&&(await zlevel.innerText())==='150%','the Zoom out button goes back to 150%');
  await long.keyboard.press('Control+Alt+=');await long.waitForTimeout(250);
  ok((await zlevel.innerText())==='175%','the number follows the keys and the menu too');
  ok(/Zoom 175%/.test(await zlevel.getAttribute('aria-label')),'and the button says it to a screen reader: '+await zlevel.getAttribute('aria-label'));
  await zlevel.click();await long.waitForTimeout(250);
  ok((await zoomSizes()).zoom==='1'&&(await zlevel.innerText())==='100%','the number is a button: it goes back to 100%');
  await long.keyboard.press('Control+Alt+=');await long.waitForTimeout(150);
  ok((await zlevel.innerText())==='110%','(and on again)');
  await long.keyboard.press('Control+Alt+0');
  z=await zoomSizes();
  // the page is drawn at once, and the setting is cleared a moment later (the program asks its server to forget it): wait for that, as the other steps do
  let zoomKept=await settingsNow();for(let i=0;i<20&&zoomKept!==null;i++){await long.waitForTimeout(150);zoomKept=await settingsNow();}
  ok(z.zoom==='1'&&z.pageWidth===s100.pageWidth&&zoomKept===null,'Ctrl+Alt+0 is back to the actual size, which is not kept as a setting'+(z.zoom==='1'&&z.pageWidth===s100.pageWidth&&zoomKept===null?'':' (zoom '+z.zoom+', page '+z.pageWidth+' of '+s100.pageWidth+', kept '+zoomKept+')'));
  await menuView(/Zoom out/);
  ok((await zoomSizes()).zoom==='0.9','View, Zoom out draws the page smaller');
  await long.getByRole('menuitem',{name:/^File/}).click();
  await long.getByRole('menuitem',{name:/Close guide/}).click();
  await long.waitForSelector('#welcome-new');
  await long.getByRole('menuitem',{name:/^View/}).click();
  ok((await long.getByRole('menuitem',{name:/Zoom in/}).getAttribute('aria-disabled'))==='true','with no guide open the zoom commands are dimmed');
  await long.keyboard.press('Escape');
  await long.close();

  // ---- the Forms tool, in a guide of its own so nothing above depends on it
  const fpage=await browser.newPage({viewport:{width:1360,height:900}});
  await fpage.goto(`http://127.0.0.1:${PORT}/`);
  await fpage.click('#welcome-new');
  await fpage.fill('#dlg-name','Forms check');
  await fpage.press('#dlg-name','Enter');
  await fpage.waitForSelector('#tools-frame');
  const ff=fpage.frameLocator('#tools-frame');
  await ff.locator('#guide-title').fill('Forms check');
  await ff.locator('#guide-title').press('Enter');
  await ff.locator('#guide-build').waitFor({state:'visible',timeout:15000});
  await fpage.getByRole('menuitem',{name:/^Activities/}).click();
  ok((await fpage.locator('[role=menu]:visible [role=menuitem]').allInnerTexts()).map(t=>t.replace(/\s+/g,' ').trim()).includes('Forms'),'Forms is in the Activities menu');
  await fpage.getByRole('menuitem',{name:/^Forms$/}).click();
  await ff.locator('#guide-forms-summary').waitFor({state:'visible',timeout:10000});
  await fpage.waitForTimeout(500);
  ok(/^There are no forms in this guide yet/.test(await ff.locator('#guide-forms-summary').innerText()),'the Forms tool opens from the menu and says the guide has no forms');
  ok((await ff.locator('#tool-title').innerText())==='Forms','its heading says what its menu says');
  await ff.locator('#guide-forms-new').click();
  const dlg=fpage.locator('dialog[open]');
  await dlg.waitFor({timeout:10000});
  ok(/New form/.test(await dlg.innerText()),'New form in the tool opens the New form dialog of the program');
  await dlg.getByLabel('Title of the form').fill('Goals');
  await dlg.getByRole('button',{name:'Insert'}).click();
  await ff.locator('#guide-forms-list li').first().waitFor({timeout:15000});
  ok(/Goals/.test(await ff.locator('#guide-forms-list li').first().innerText()),'the new form is listed: '+(await ff.locator('#guide-forms-list li').first().innerText()).replace(/\s+/g,' '));
  ok(/Print: 1 per person/.test(await ff.locator('#guide-forms-list li').first().innerText()),'with the print line the template gave it');
  ok(/cannot be added up yet/.test(await ff.locator('#guide-forms-copies-summary').innerText()),'which cannot be added up until the number of people is said');
  await ff.locator('#guide-forms-people').fill('18');
  await ff.locator('#guide-forms-people').press('Tab');
  await ff.locator('#guide-forms-copies-summary',{hasText:/18 copies to make in all/}).waitFor({timeout:10000});
  ok(true,'saying there will be 18 people adds the print line up to 18 copies');
  await fpage.screenshot({path:path.join(SHOTS,'forms-panel.png')});
  // a Handout block cites the form by choosing it
  await fpage.getByRole('menuitem',{name:/^Activities/}).click();
  await fpage.getByRole('menuitem',{name:/Instructional cues/}).click();
  await ff.locator('#guide-cue-toggle').click();
  await ff.locator('#guide-cue-group').selectOption('');
  await ff.locator('label.guide-cue:has(#guide-cue-handout)').click();
  await ff.locator('#guide-block-which-part').waitFor({state:'visible',timeout:10000});
  ok((await ff.locator('#guide-block-which option').allInnerTexts()).some(t=>/Goals/.test(t)),'the Handout block offers the form to cite');
  await ff.locator('#guide-block-which').selectOption({index:1});
  await ff.locator('#guide-block-text').fill('Give out');
  await ff.locator('#guide-block-go').click();
  await fpage.waitForFunction(()=>/Give out\s+Handout: Goals/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:15000});
  ok(true,'and the block on the page says Give out, then the name of the form');
  await fpage.getByRole('menuitem',{name:/^Check/}).click();
  await fpage.getByRole('menuitem',{name:/Review guide/}).click();
  await ff.locator('#guide-review-heading',{hasText:/^Review guide$/}).waitFor({timeout:15000});
  ok(!/how many people there will be/.test(await ff.locator('#guide-review-look').innerText()),'and the Review no longer asks how many people there will be');
  // the handout pack: the forms for everyone, as a Word file, with no print line
  await fpage.getByRole('menuitem',{name:/^Activities/}).click();
  await fpage.getByRole('menuitem',{name:/^Forms$/}).click();
  await ff.locator('#guide-forms-pack-scope').waitFor({state:'visible',timeout:10000});
  await ff.locator('#guide-forms-pack-scope').selectOption('guide');
  const [packDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:20000}),ff.locator('#guide-forms-pack').click()]);
  const packPath=path.join(RUN,'pack.docx');
  await packDownload.saveAs(packPath);
  ok(/ - handouts\.docx$/.test(packDownload.suggestedFilename()),'Make handout pack gives a Word file: '+packDownload.suggestedFilename());
  const packXml=await (await JSZip.loadAsync(fs.readFileSync(packPath))).file('word/document.xml').async('string');
  ok(/Handout[^<]*Goals/.test(packXml)&&!/Print:/.test(packXml),'it holds the form and not its print line');
  // Ctrl+Z pressed in the tools, on a button, is the guide's Undo: it takes back the block that cited the form
  ok(/Give out\s+Handout/.test(await fpage.locator('#work-guide').innerText()),'the block that cites the form is on the page');
  await ff.locator('#guide-forms-new').focus();
  await fpage.keyboard.press('Control+z');
  await fpage.waitForFunction(()=>!/Give out\s+Handout/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  ok(true,'Ctrl+Z pressed in the tools takes back the last change to the guide');
  // File > Save a backup is a copy of the guide's own file, and File > Restore a backup opens it as a new guide
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [backupDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:20000}),fpage.getByRole('menuitem',{name:/Save a backup/}).click()]);
  const backupPath=path.join(RUN,'backup.guide-project.json');
  await backupDownload.saveAs(backupPath);
  ok(/ backup \d{4}-\d\d-\d\d\.guide-project\.json$/.test(backupDownload.suggestedFilename()),'Save a backup gives a file named for the guide and the day: '+backupDownload.suggestedFilename());
  const backupJson=JSON.parse(fs.readFileSync(backupPath,'utf8'));
  ok(backupJson.format&&Array.isArray(backupJson.guide?.paragraphs)&&backupJson.guide.paragraphs.some(p=>/Goals/.test(p.text)),'it is the guide as a project file, with the form in it');
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/Restore a backup/}).click();
  await fpage.locator('dialog[open] input[type=file]').setInputFiles(backupPath);
  await fpage.locator('dialog[open]').getByRole('button',{name:'Read the backup'}).click();
  await fpage.locator('dialog[open] #dlg-name').waitFor({timeout:10000});
  ok(/restored/.test(await fpage.locator('dialog[open] #dlg-name').inputValue()),'the restored guide is offered a name of its own: '+await fpage.locator('dialog[open] #dlg-name').inputValue());
  await fpage.locator('dialog[open]').getByRole('button',{name:'Restore'}).click();
  await fpage.waitForFunction(()=>/\(restored\)/.test(document.title)&&/Goals/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:20000});
  ok(files(GUIDES).some(f=>/\(restored\)\.guide-project\.json$/.test(f))&&files(GUIDES).some(f=>f==='Forms check.guide-project.json'),'the backup is a new guide beside the first, which is not changed');
  const nowOpen=await fpage.evaluate(()=>fetch('/api/state').then(r=>r.json()));
  ok(/\(restored\)\.guide-project\.json$/.test(String(nowOpen.current)),'and it is the one that is open: '+nowOpen.current);
  // File > Save for PrismStatistics: a rating grid becomes variables in a .pstat file, with its scale's points as value labels and empty rows to enter answers in
  await fpage.getByRole('menuitem',{name:/^Insert/}).click();
  await fpage.getByRole('menuitem',{name:/Rating grid/}).click();
  await fpage.locator('dialog[open] #dlg-f-statements').fill('The session met its goals.\nI can use what I learned.');
  await fpage.locator('dialog[open] #dlg-f-scale').fill('Disagree, Neutral, Agree');
  await fpage.getByRole('button',{name:'Insert'}).click();
  await fpage.waitForFunction(()=>/I can use what I learned\./.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:15000});
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/Save for PrismStatistics/}).click();
  await fpage.locator('dialog[open] #dlg-f-rows').waitFor({timeout:10000});
  ok(/Each statement becomes a variable/.test(await fpage.locator('dialog[open]').innerText()),'File > Save for PrismStatistics says what the file will hold');
  await fpage.locator('dialog[open] #dlg-f-rows').fill('4');
  const [statsDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:20000}),fpage.getByRole('button',{name:'Save file'}).click()]);
  const statsPath=path.join(RUN,'made.pstat');
  await statsDownload.saveAs(statsPath);
  ok(/ - instruments\.pstat$/.test(statsDownload.suggestedFilename()),'it gives a .pstat file named for the guide: '+statsDownload.suggestedFilename());
  const statsBytes=new Uint8Array(fs.readFileSync(statsPath));
  ok(checkPstat(statsBytes).length===0,'the shared core checker finds nothing wrong with it: '+JSON.stringify(checkPstat(statsBytes).slice(0,2)));
  const statsProject=readPstat(statsBytes);
  ok(statsProject.dataset.variables.map(v=>v.name).join(',')==='respondent,q01,q02','a variable for each statement, after the respondent');
  ok(statsProject.dataset.variables[1].value_labels.map(l=>l.label).join('|')==='Disagree|Neutral|Agree'&&statsProject.dataset.columns[0].values.length===4,'the points of the scale are its value labels, and there are four empty rows');
  ok(/saved/.test(await fpage.locator('#status').innerText()),'and the program says it was saved');
  // File > Save as web page is one page with its pictures inside it: it opens on its own, reaches nowhere, and has the structure a screen reader needs
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [webDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as web page/}).click()]);
  const webPath=path.join(RUN,'made.html');
  await webDownload.saveAs(webPath);
  ok(/\.html$/.test(webDownload.suggestedFilename()),'Save as web page gives an .html file: '+webDownload.suggestedFilename());
  // What a PDF holds, read with pypdf when Python has it: its pages, its words, and whether it is tagged (has a structure tree) and says its language.
  const NL=String.fromCharCode(10);
  const pdfReader=['import sys,json','from pypdf import PdfReader','r=PdfReader(sys.argv[1]);root=r.trailer["/Root"]',
    'def kinds(n,out):',
    '    n=n.get_object() if hasattr(n,"get_object") else n',
    '    if isinstance(n,dict):',
    '        if n.get("/S"): out.add(str(n["/S"]))',
    '        k=n.get("/K")',
    '        for c in (k if isinstance(k,list) else ([k] if k is not None else [])):',
    '            if hasattr(c,"get_object") or isinstance(c,dict): kinds(c,out)',
    '    return out',
    'tags=sorted(kinds(root["/StructTreeRoot"],set())) if "/StructTreeRoot" in root else []',
    'print(json.dumps({"pages":len(r.pages),"text":" ".join((p.extract_text() or "") for p in r.pages),"markinfo":"/MarkInfo" in root,"struct":"/StructTreeRoot" in root,"lang":str(root.get("/Lang","")),"title":str((r.metadata or {}).get("/Title","")),"tags":tags}))'].join(NL);
  const readPdf=file=>{const r=spawnSync(process.env.PYTHON||'python',['-I','-c',pdfReader,file],{encoding:'utf8'});return r.status===0?JSON.parse(r.stdout):{unread:String(r.stderr).split(NL).filter(Boolean).pop()||'Python did not run'};};
  const webText=fs.readFileSync(webPath,'utf8');
  ok(!/(?:src|href)="(?:https?:)?\/\//i.test(webText)&&!/url\(/.test(webText),'the page holds no address of anywhere else');
  const wp=await browser.newPage({viewport:{width:900,height:700}});
  const webRequests=[];
  wp.on('request',r=>webRequests.push(r.url()));
  await wp.goto('file:///'+webPath.replace(/\\/g,'/'));
  ok(webRequests.every(u=>/^(file|data):/.test(u)),'opened on its own, it asks for nothing but itself: '+webRequests.length+' requests');
  ok(await wp.locator('html[lang=en]').count()===1&&await wp.locator('main#main').count()===1&&await wp.locator('a.skip[href="#main"]').count()===1,'a language, one main region and a way past the top');
  ok(/Goals/.test(await wp.locator('main').innerText()),'the guide\'s words are in it');
  const picturesLoaded=await wp.evaluate(()=>Array.from(document.images).map(i=>i.complete&&i.naturalWidth>0));
  ok(picturesLoaded.every(Boolean),'the '+picturesLoaded.length+' pictures it has are inside it and draw');
  await wp.emulateMedia({colorScheme:'dark'});
  const dark=await wp.evaluate(()=>getComputedStyle(document.body).backgroundColor);
  ok(dark!=='rgb(255, 255, 255)','it follows a dark setting: '+dark);
  // Made into a PDF with the tags asked for, the page's structure and its language go into the PDF
  const webPdf=path.join(RUN,'web-tagged.pdf');
  fs.writeFileSync(webPdf,await wp.pdf({format:'Letter',tagged:true}));
  const webPdfInfo=readPdf(webPdf);
  if(webPdfInfo.unread)console.log('INFO the web page as a PDF was not read: '+webPdfInfo.unread);
  else ok(webPdfInfo.markinfo&&webPdfInfo.struct&&webPdfInfo.lang==='en'&&/Goals/.test(webPdfInfo.text),'printed to a tagged PDF, the web page keeps its structure and its language ('+webPdfInfo.pages+' page'+(webPdfInfo.pages===1?'':'s')+')');
  await wp.close();
  // File > Print: with the print style the guide prints alone, over as many sheets as it needs; the PDF the engine makes of it is looked at, not assumed
  await fpage.emulateMedia({media:'print'});
  const printed=await fpage.evaluate(()=>{
    const cs=sel=>getComputedStyle(document.querySelector(sel));
    return {top:cs('.top').display,tools:cs('.work-tools').display,overflow:cs('.work-guide').overflowY,border:cs('.page').borderTopWidth,bg:cs('body').backgroundColor};
  });
  ok(printed.top==='none'&&printed.tools==='none','printing leaves off the menus and the tools beside the guide');
  ok(printed.overflow==='visible'&&printed.border==='0px'&&printed.bg==='rgb(255, 255, 255)','the guide flows over the sheets on plain white paper: '+JSON.stringify(printed));
  const pdfPath=path.join(RUN,'printed.pdf');
  fs.writeFileSync(pdfPath,await fpage.pdf({format:'Letter'}));
  await fpage.emulateMedia({media:null});
  // Ctrl+P is File > Print, from the page and from the tools beside the guide (the window's print is stood in for here, so no dialog opens)
  await fpage.evaluate(()=>{window.__printAsked=0;window.print=()=>{window.__printAsked++;};});
  await fpage.keyboard.press('Control+p');
  await fpage.waitForFunction(()=>window.__printAsked>=1,null,{timeout:10000}).catch(()=>{});
  ok(await fpage.evaluate(()=>window.__printAsked)===1,'Ctrl+P on the page asks the window to print the guide, once');
  await ff.locator('#guide-title,#guide-build,body').first().focus().catch(()=>{});
  await ff.locator('body').press('Control+p').catch(()=>{});
  await fpage.waitForFunction(()=>window.__printAsked>=2,null,{timeout:10000}).catch(()=>{});
  ok(await fpage.evaluate(()=>window.__printAsked)===2,'and so does Ctrl+P pressed in the tools beside the guide');
  const info=readPdf(pdfPath);
  if(info.unread)console.log('INFO the printed PDF was not read: '+info.unread);
  else{
    ok(info.pages>=1&&/Goals/.test(info.text)&&!/Guide tools|Search for a command/.test(info.text),'the printed PDF has the guide ('+info.pages+' page'+(info.pages===1?'':'s')+') and not the menus or the tools');
    console.log(`INFO the PDF this engine makes by itself is ${info.markinfo&&info.struct?'tagged':'NOT tagged'} (MarkInfo ${info.markinfo}, StructTreeRoot ${info.struct}, language "${info.lang}"); this is the engine's own PDF call, not the window's print dialog`);
  }
  // File > Save as PDF: a PDF made on this computer, tagged: its headings and paragraphs are marked, and it says its language and its title
  if(!findEdge())console.log('INFO File > Save as PDF was not tried: Edge is not on this computer');
  else{
    await fpage.getByRole('menuitem',{name:/^File/}).click();
    const [pdfDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:120000}),fpage.getByRole('menuitem',{name:/Save as PDF/}).click()]);
    const madePdf=path.join(RUN,'made.pdf');
    await pdfDownload.saveAs(madePdf);
    ok(/\.pdf$/.test(pdfDownload.suggestedFilename()),'Save as PDF gives a .pdf file: '+pdfDownload.suggestedFilename());
    const made=readPdf(madePdf);
    if(made.unread)console.log('INFO the PDF the program made was not read: '+made.unread);
    else{
      ok(made.markinfo&&made.struct&&made.lang==='en'&&made.title.length>0,'the PDF is tagged, names its language and has a title: '+JSON.stringify({lang:made.lang,title:made.title,tags:made.tags}));
      ok(/Goals/.test(made.text)&&!/Guide tools|Search for a command/.test(made.text),'it holds the guide ('+made.pages+' page'+(made.pages===1?'':'s')+') and not the menus');
      ok(made.tags.includes('/H1')||made.tags.includes('/H2'),'its headings are marked as headings: '+made.tags.join(' '));
    }
    await fpage.waitForFunction(()=>/is tagged/.test(document.querySelector('#status')?.innerText||''),null,{timeout:10000}).then(()=>ok(true,'and the program says the PDF is tagged'),()=>ok(false,'and the program says the PDF is tagged'));
  }
  // File > Save as Word file, then File > Import a Word file opens that file as a new guide beside the others, and nothing is written over
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [wordDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as Word file/}).click()]);
  const docxPath=path.join(RUN,'made.docx');
  await wordDownload.saveAs(docxPath);
  const guideFiles=()=>files(GUIDES).filter(f=>/\.guide-project\.json$/.test(f));
  const guidesBefore=guideFiles().length;
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/Import a Word file/}).click();
  await fpage.locator('dialog[open] input[type=file]').setInputFiles(docxPath);
  await fpage.locator('dialog[open]').getByRole('button',{name:'Read the file'}).click();
  await fpage.locator('dialog[open] #dlg-name').waitFor({timeout:15000}).catch(async e=>{console.log('THE DIALOG SAYS: '+await fpage.locator('dialog[open]').innerText());throw e;});
  ok(/Forms check/.test(await fpage.locator('dialog[open] #dlg-name').inputValue()),'the guide is offered the title the Word file held: '+await fpage.locator('dialog[open] #dlg-name').inputValue());
  await fpage.locator('dialog[open] #dlg-name').fill('Word import');
  await fpage.locator('dialog[open]').getByRole('button',{name:'Make the guide'}).click();
  await fpage.waitForFunction(()=>/^Word import/.test(document.title),null,{timeout:20000});
  await fpage.waitForFunction(()=>/Goals/.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:20000});
  ok(guideFiles().length===guidesBefore+1&&guideFiles().includes('Word import.guide-project.json'),'the Word file is a new guide beside the others: '+guideFiles().join(', '));
  const afterWord=await fpage.evaluate(()=>fetch('/api/state').then(r=>r.json()));
  ok(afterWord.current==='Word import.guide-project.json','and it is the one that is open: '+afterWord.current);
  // File > Paste text makes a guide from lines
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/Paste text/}).click();
  await fpage.locator('dialog[open] textarea').fill(['Pasted workshop','Module 1: Welcome','Lesson 1.1: Hello (10 min)','Say hello to everyone.'].join(String.fromCharCode(10)));
  await fpage.locator('dialog[open]').getByRole('button',{name:'Make the guide'}).click();
  await fpage.locator('dialog[open] #dlg-name').waitFor({timeout:15000});
  ok(await fpage.locator('dialog[open] #dlg-name').inputValue()==='Pasted workshop','the pasted guide is offered the first line as its name');
  await fpage.locator('dialog[open]').getByRole('button',{name:'Make the guide'}).click();
  await fpage.waitForFunction(()=>/^Pasted workshop/.test(document.title)&&/Module 1: Welcome/.test(document.querySelector('#work-guide')?.innerText||'')&&/Say hello to everyone\./.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:20000});
  // (the page draws the new guide more than once while it opens: read it again until it holds the lines, rather than once at the moment the wait ended)
  let pasted='';for(let i=0;i<40&&!(/Lesson 1\.1: Hello/.test(pasted)&&/Say hello to everyone\./.test(pasted));i++){pasted=await fpage.locator('#work-guide').innerText();if(!/Say hello to everyone\./.test(pasted))await fpage.waitForTimeout(250);}
  ok(/Lesson 1\.1: Hello/.test(pasted)&&/Say hello to everyone\./.test(pasted),'the pasted lines are the guide: a module, a lesson and a plain line: '+pasted.replace(/\s+/g,' ').slice(0,160));
  ok(files(GUIDES).some(f=>/^Pasted workshop\.guide-project\.json$/.test(f))&&files(GUIDES).some(f=>f==='Forms check.guide-project.json'),'it is a new guide beside the first, which is not changed');
  // ---- the kit's tools in the program: lesson details, reference pages, the layout of the Word file and the materials list
  const kitTool=async(menu,item)=>{await fpage.getByRole('menuitem',{name:new RegExp('^'+menu)}).click();await fpage.getByRole('menuitem',{name:item}).click();await fpage.waitForTimeout(400);};
  const guideHas=re=>fpage.waitForFunction(src=>new RegExp(src).test(document.querySelector('#work-guide')?.innerText||''),re.source,{timeout:15000});
  await fpage.locator('#work-guide [data-index]').filter({hasText:/^Lesson 1\.1: Hello/}).first().click();
  await kitTool('Sections',/Lesson details/);
  await ff.locator('#guide-details-purpose').waitFor({state:'visible',timeout:10000});
  await fpage.waitForTimeout(500);
  ok(/Lesson 1\.1: Hello/.test(await ff.locator('#guide-details-where').innerText()),'Lesson details names the lesson the cursor is in');
  await ff.locator('#guide-details-purpose').fill('Greet people by name');
  await ff.locator('#guide-details-materials').fill('Name tags and markers');
  await ff.locator('#guide-details-method').selectOption('Discussion');
  await ff.locator('#guide-details-save').click();
  await guideHas(/Greet people by name/);
  await guideHas(/Name tags and markers/);
  ok(true,'the facts are written into the guide, under the lesson');
  await kitTool('Make',/Reference pages/);
  await ff.locator('#guide-ref-term').waitFor({state:'visible',timeout:10000});
  await ff.locator('#guide-ref-term').fill('Agenda');
  await ff.locator('#guide-ref-meaning').fill('The plan for the time.');
  await ff.locator('#guide-ref-term-add').click();
  await guideHas(/Glossary[\s\S]*Agenda:\s*The plan for the time\./);
  ok(true,'Reference pages starts the glossary at the end of the guide and the term is in it');
  await kitTool('Make',/^Layout/);
  await ff.locator('#guide-layout-dividers').waitFor({state:'visible',timeout:10000});
  await ff.locator('#guide-layout-dividers').check();
  await ff.locator('#guide-layout-header').selectOption('module');
  await ff.locator('#guide-layout-footer').selectOption('mirrored');
  await ff.locator('#guide-layout-footertext').fill('Acme Training');
  await ff.locator('#guide-layout-footertext').press('Tab');
  await fpage.waitForTimeout(900);
  ok(/each module starts on a new page/.test(await ff.locator('#guide-layout-says').innerText()),'the Layout tool says what the choices do: '+(await ff.locator('#guide-layout-says').innerText()));
  await ff.locator('#guide-build-summary').click();
  await guideHas(/One-page summary/).catch(async e=>{console.log('THE TOOL SAYS: '+await ff.locator('#guide-status').innerText()+' | '+await ff.locator('#guide-summary-note').innerText()+' | '+await fpage.locator('#status').innerText());throw e;});
  ok(true,'the one-page summary is built into the guide');
  await kitTool('Make',/Generate materials/);
  await ff.locator('#guide-build-materials').waitFor({state:'visible',timeout:10000});
  await ff.locator('#guide-build-materials').click();
  await guideHas(/Materials list[\s\S]*Name tags and markers/);
  ok(true,'the materials list gathers what the lesson names');
  // (the Word file is made from the guide as it is saved: wait until the footer words the Layout tool was given are in the guide's file)
  for(let i=0;i<40&&!fs.readFileSync(path.join(GUIDES,'Pasted workshop.guide-project.json'),'utf8').includes('Acme Training');i++)await fpage.waitForTimeout(250);
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [layoutDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as Word file/}).click()]);
  const layoutPath=path.join(RUN,'layout.docx');
  await layoutDownload.saveAs(layoutPath);
  const layoutZip=await JSZip.loadAsync(fs.readFileSync(layoutPath));
  const layoutDoc=await layoutZip.file('word/document.xml').async('string');
  ok(layoutZip.file('word/headerLayout1.xml')&&layoutZip.file('word/footerLayout2.xml')&&/<w:evenAndOddHeaders\/>/.test(await layoutZip.file('word/settings.xml').async('string')),'the Word file made from this guide has the header and the mirrored footers the Layout tool chose');
  ok(/Acme Training/.test(await layoutZip.file('word/footerLayout1.xml').async('string')),'and the author\'s words are in the footer');
  ok(/OSGModule"\/><w:pageBreakBefore\/>/.test(layoutDoc),'and each module starts on a page of its own');
  ok(/One-page summary/.test(layoutDoc)&&/Materials list/.test(layoutDoc),'and it holds the pages the tools built');
  ok(!/Layout of a block/.test(layoutDoc),'and no block is a table while the icon column and the slide picture are not chosen');
  // the icon column: a cue block becomes a table with its icon on the left, and the guide on the page does not change
  // (the pasted guide has no cue block of its own: a highlight block is added from the Activities menu, as in the workbook step above)
  await fpage.getByRole('menuitem',{name:/^Activities/}).click();
  await fpage.getByRole('menuitem',{name:/Instructional cues/i}).click();
  await ff.locator('#guide-cue-highlight').evaluate(e=>{e.checked=true;e.dispatchEvent(new Event('change',{bubbles:true}));});
  await ff.locator('#guide-block-text').fill('Remember the names.');
  await ff.locator('#guide-block-form').evaluate(f=>f.requestSubmit());
  await fpage.waitForFunction(()=>/Remember the names\./.test(document.querySelector('#work-guide')?.innerText||''),null,{timeout:10000});
  await kitTool('Make',/^Layout/);
  await ff.locator('#guide-layout-icons').waitFor({state:'visible',timeout:10000});
  ok(await ff.locator('#guide-layout-icons').isChecked()===false&&await ff.locator('#guide-layout-slides').isChecked()===false,'the Layout tool offers the icon column and the slide picture, both off to begin with');
  await ff.locator('#guide-layout-icons').check();
  const iconsKept=()=>/marginIcons\\*":true/.test(fs.readFileSync(path.join(GUIDES,'Pasted workshop.guide-project.json'),'utf8'));
  for(let i=0;i<40&&!iconsKept();i++)await fpage.waitForTimeout(250);
  ok(iconsKept(),'the choice is kept in the guide\'s file');
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [iconsDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as Word file/}).click()]);
  const iconsPath=path.join(RUN,'layout-icons.docx');
  await iconsDownload.saveAs(iconsPath);
  const iconsZip=await JSZip.loadAsync(fs.readFileSync(iconsPath));
  const iconsDoc=await iconsZip.file('word/document.xml').async('string');
  ok(/<w:tblCaption w:val="Layout of a block"\/>/.test(iconsDoc),'the Word file holds the block as a layout table when the icon column is chosen');
  const blockTable=(iconsDoc.match(/<w:tbl[ >][\s\S]*?<\/w:tbl>/g)||[]).find(t=>/Layout of a block/.test(t))||'';
  ok(/Remember the names\./.test(blockTable)&&/<w:drawing>/.test(blockTable.split('</w:tc>')[0])&&!/<w:drawing>/.test(blockTable.split('</w:tc>')[1]||''),'with the icon in the left cell and the words in the right');
  ok(!/Layout of a block/.test(await fpage.locator('#work-guide').innerText()),'while the guide on the page is as it was');
  // ---- Appearance: a title page and a copyright page at the front of the Word file, with the organization and copyright line typed there
  await kitTool('Make',/^Appearance/);
  await ff.locator('#guide-look-box summary').click();
  await ff.locator('#guide-look-titlepage').waitFor({state:'visible',timeout:10000});
  ok(await ff.locator('#guide-look-titlepage').isChecked()===false&&await ff.locator('#guide-look-copyrightpage').isChecked()===false,'Appearance offers a title page and a copyright page, both off to begin with');
  await ff.locator('#guide-look-org').fill('Acme Training');
  await ff.locator('#guide-look-copyright').fill('© 2026 Acme Training');
  await ff.locator('#guide-look-titlepage').check();await ff.locator('#guide-look-copyrightpage').check();
  await ff.locator('#guide-look-apply').click();
  const frontKept=()=>/copyrightPage\\*":true/.test(fs.readFileSync(path.join(GUIDES,'Pasted workshop.guide-project.json'),'utf8'));
  for(let i=0;i<40&&!frontKept();i++)await fpage.waitForTimeout(250);
  ok(frontKept(),'the choices are kept with the guide\'s look, in its file');
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [frontDownload]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as Word file/}).click()]);
  const frontPath=path.join(RUN,'front-pages.docx');
  await frontDownload.saveAs(frontPath);
  const frontDoc=await (await JSZip.loadAsync(fs.readFileSync(frontPath))).file('word/document.xml').async('string');
  const firstSections=frontDoc.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g)||[];
  ok(/<w:vAlign w:val="center"\/>/.test(firstSections[0]||'')&&/<w:vAlign w:val="bottom"\/>/.test(firstSections[1]||''),'the Word file opens with a centred title page and a copyright page, each a section of its own');
  const front=frontDoc.slice(0,frontDoc.indexOf(firstSections[1])).replace(/<[^>]+>/g,' ');
  ok(/Acme Training[\s\S]*Facilitator guide[\s\S]*© 2026 Acme Training[\s\S]*This copy was made on/.test(front),'with the organization, what the guide is, the copyright line and the day it was made');
  ok(/not shown in the guide here: they open the Word file, the PDF, the web page, a printed copy and the workbook/.test(await ff.locator('#guide-look-note').innerText()),'Apply says where the two pages are, since the guide on the screen does not show them');
  // The web page (and the PDF, which is printed from it) and File > Print open with the same two pages (asked on 2026-12-08: the PDF had neither).
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  const [frontWeb]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),fpage.getByRole('menuitem',{name:/Save as web page/}).click()]);
  const frontWebPath=path.join(RUN,'front-pages.html');
  await frontWeb.saveAs(frontWebPath);
  const webMain=fs.readFileSync(frontWebPath,'utf8').split('<main')[1]||'';
  ok(/^[^>]*>\s*<section class="g-front g-front-title" aria-label="Title page"><p class="g-front-org">Acme Training<\/p>/.test(webMain)&&/aria-label="Copyright page">[\s\S]*© 2026 Acme Training[\s\S]*This copy was made on/.test(webMain),'the web page and the PDF open with the title page and the copyright page');
  await fpage.evaluate(()=>{window.__printed=0;window.print=()=>{window.__printed++;};});
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/^Print/}).click();
  await fpage.waitForFunction(()=>window.__printed===1,null,{timeout:10000});
  ok(await fpage.locator('.print-front section').count()===2&&!(await fpage.locator('.print-front').isVisible()),'File > Print puts the two pages first on paper, and not on the screen');
  await fpage.evaluate(()=>window.dispatchEvent(new Event('afterprint')));
  ok(await fpage.locator('.print-front').count()===0,'and takes them away once printing is over');
  // ---- Make > Facilitator guide: the guide as a file of its own, with its front pages, paper and colors (asked for on 2026-12-08)
  await kitTool('Make',/^Facilitator guide/);
  await ff.locator('#guide-facilitator-heading').waitFor({state:'visible',timeout:10000});
  ok(await ff.locator('#guide-fg-titlepage').isChecked()&&await ff.locator('#guide-fg-copyrightpage').isChecked()&&await ff.locator('#guide-fg-org').inputValue()==='Acme Training','the Facilitator guide screen shows the front page choices made under Appearance');
  ok(await ff.locator('#guide-fg-rights option').count()===9&&await ff.locator('#guide-fg-rights').inputValue()==='all-rights','the kinds of copyright are offered, traditional © first and chosen unless another is: six Creative Commons licences, CC0 and public domain');
  await ff.locator('#guide-fg-authors').fill('Ann Lee\nBo Park, editor');await ff.locator('#guide-fg-rights').selectOption('cc-by');
  await ff.locator('#guide-fg-page-a4').check();await ff.locator('#guide-fg-print-gray').check();await ff.locator('#guide-fg-format-word').check();
  const [fgWord]=await Promise.all([fpage.waitForEvent('download',{timeout:30000}),ff.locator('#guide-fg-go').click()]);
  const fgWordPath=path.join(RUN,'facilitator-a4.docx');await fgWord.saveAs(fgWordPath);
  const fgDoc=await (await JSZip.loadAsync(fs.readFileSync(fgWordPath))).file('word/document.xml').async('string');
  ok(/<w:pgSz w:w="11906" w:h="16838"/.test(fgDoc)&&!/<w:pgSz w:w="12240"/.test(fgDoc)&&/Acme Training/.test(fgDoc),'its Word file is on A4, every page of it, and opens with the front pages');
  ok(/>Ann Lee<[\s\S]*>Bo Park, editor<[\s\S]*Authors: Ann Lee; Bo Park, editor[\s\S]*Creative Commons Attribution 4\.0 International License/.test(fgDoc),'the title page names the authors, and the copyright page the authors and the kind of copyright');
  ok(!!(await JSZip.loadAsync(fs.readFileSync(fgWordPath))).file('word/media/licence-badge.png')&&/r:embed="rIdCcBadge"/.test(fgDoc),'and the licence badge is a picture on it');
  await kitTool('Make',/^Appearance/);
  ok(await ff.locator('#guide-look-authors').inputValue()==='Ann Lee\nBo Park, editor'&&await ff.locator('#guide-look-rights').inputValue()==='cc-by','and they are kept with the guide: Appearance shows them');
  await kitTool('Make',/^Facilitator guide/);
  ok(/being made as a Word file, on A4, in black and white, with a title page and a copyright page/.test(await ff.locator('#guide-fg-note').innerText()),'the screen says what is being made');
  if(findEdge()){
    await ff.locator('#guide-fg-format-pdf').check();
    const [fgPdf]=await Promise.all([fpage.waitForEvent('download',{timeout:120000}),ff.locator('#guide-fg-go').click()]);
    const fgPdfBytes=fs.readFileSync(await fgPdf.path());
    ok(/MediaBox\s*\[0 0 59[45]\.\d+ 84[12]\.\d+\]/.test(fgPdfBytes.toString('latin1'))&&/\.pdf$/.test(fgPdf.suggestedFilename()),'its PDF is printed on A4');
    // ---- the workbook as a PDF: printed from the same checked files as its Word file
    await kitTool('Make',/^Participant workbook/);
    await ff.locator('#guide-workbook-heading').waitFor({state:'visible',timeout:10000});
    ok(await ff.locator('#guide-wb-format-box').isVisible(),'the workbook can be made as a Word file or a PDF');
    await ff.locator('#guide-wb-format-pdf').check();
    const [wbPdf]=await Promise.all([fpage.waitForEvent('download',{timeout:120000}),ff.locator('#guide-workbook-go').click()]);
    ok(/Participant workbook\.pdf$/.test(wbPdf.suggestedFilename())&&fs.readFileSync(await wbPdf.path()).subarray(0,5).toString()==='%PDF-','the workbook is given as a PDF: '+wbPdf.suggestedFilename());
    await ff.locator('#guide-workbook-ok').waitFor({state:'visible',timeout:10000});
    ok(/made as a PDF[\s\S]*Leak check passed/.test(await ff.locator('#guide-workbook-ok').innerText()),'after the same leak check as the Word file');
    await ff.locator('#guide-wb-format-word').check();
  }else console.log('INFO the PDFs of the Facilitator guide screen and the workbook were not tried: Edge is not on this computer');
  // ---- the home screen: Clear previous guides leaves the guides off the list and deletes nothing; Open guide still lists them; the list can be brought back
  await fpage.getByRole('menuitem',{name:/^File/}).click();
  await fpage.getByRole('menuitem',{name:/Close guide/}).click();
  await fpage.waitForSelector('#welcome-new');
  const listedGuides=()=>fpage.locator('.recent li button').count();
  const filesBeforeClear=guideFiles().length,sizeBefore=guideFiles().map(f=>fs.statSync(path.join(GUIDES,f)).size).join(',');
  ok(await listedGuides()===filesBeforeClear&&filesBeforeClear>=5,'the home screen lists the '+filesBeforeClear+' guides');
  ok(await fpage.locator('#welcome-clear').count()===1&&/Clear previous guides/.test(await fpage.locator('#welcome-clear').innerText()),'a "Clear previous guides" button is on the home screen');
  ok(await fpage.locator('#welcome-show-all').count()===0,'and no button to bring guides back while none is left off');
  await fpage.locator('#welcome-clear').click();
  await fpage.locator('.recent-empty').waitFor({timeout:10000});
  ok(await listedGuides()===0&&/The list is cleared/.test(await fpage.locator('.recent-empty').innerText()),'the list is empty and says it was cleared: '+await fpage.locator('.recent-empty').innerText());
  ok(/No guide was deleted/.test(await fpage.locator('#status').innerText()),'and the program says no guide was deleted');
  ok(guideFiles().length===filesBeforeClear&&guideFiles().map(f=>fs.statSync(path.join(GUIDES,f)).size).join(',')===sizeBefore,'every guide file is still in the folder, as it was');
  ok(await fpage.evaluate(()=>document.activeElement?.id)==='recent-title','the keyboard is on the list\'s heading');
  await fpage.reload();
  await fpage.waitForSelector('#welcome-new');
  ok(await listedGuides()===0,'the list stays cleared when the program is started again');
  await fpage.locator('#welcome-open').click();
  await fpage.locator('dialog[open] .dialog-list li').first().waitFor({timeout:10000});
  ok(await fpage.locator('dialog[open] .dialog-list li').count()===filesBeforeClear,'Open guide still lists all '+filesBeforeClear+' guides');
  await fpage.locator('dialog[open]').getByRole('button',{name:'Cancel'}).click();
  ok(new RegExp('^Show the '+filesBeforeClear+' guides left off$').test((await fpage.locator('#welcome-show-all').innerText()).trim()),'a button offers to show the guides left off: '+(await fpage.locator('#welcome-show-all').innerText()).trim());
  await fpage.locator('#welcome-show-all').click();
  await fpage.waitForFunction(n=>document.querySelectorAll('.recent li button').length===n,filesBeforeClear,{timeout:10000});
  ok(await fpage.locator('#welcome-show-all').count()===0&&await fpage.locator('#welcome-clear').count()===1,'the guides are on the list again, and the clear button is back');
  await fpage.screenshot({path:path.join(SHOTS,'forms-tool.png')});
  await fpage.close();
}finally{
  if(browser)await browser.close();
  server.kill();
}
function files(dir){try{return fs.readdirSync(dir);}catch{return [];}}
console.log(`\n${pass} passed, ${fail} failed (screenshots in ${SHOTS})`);
process.exitCode=fail?1:0;
