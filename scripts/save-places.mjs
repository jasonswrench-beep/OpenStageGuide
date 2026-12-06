// Where the program saves things, and the computer's own windows for choosing where (the Save As window and the folder window). The program's page
// cannot choose a place on the disk itself, and its window (shell/) has no Save dialog, so the server asks the operating system: Windows through
// PowerShell's Windows Forms, a Mac through AppleScript, Linux through zenity when it is installed. A request from the page never names a path:
// the paths come from what the person chose in those windows, and are kept in the program's data folder (never among the guides).
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {spawn} from 'node:child_process';

// The kinds of file the program gives the person, by extension: what the Save As window calls them. Nothing else is written.
export const SAVE_KINDS=Object.freeze({
  docx:'Word document',dotx:'Word template',pdf:'PDF document',html:'Web page',pptx:'PowerPoint presentation',json:'OpenStage Guide backup',
  zip:'Zip file',txt:'Text file',csv:'Comma-separated values',pstat:'PrismStatistics file',sav:'Statistics file',openscroll:'OpenScroll project'
});
export const PLACES_FILE='places.json';
export const EXPORT_MAX_CHARS=140*1024*1024; // base64 of about 100 MB

/** The extension of a file name the program made, or null when it is not one the program gives. */
export function kindOf(name){
  const m=/\.([A-Za-z0-9]{1,10})$/.exec(String(name||''));
  const ext=m?m[1].toLowerCase():'';
  return Object.hasOwn(SAVE_KINDS,ext)?ext:null;
}
/** A file name the page suggests, made safe to offer: no folder in it, nothing Windows refuses, and the extension it must keep. */
export function suggestedName(name){
  const base=path.basename(String(name||'').replace(/\\/g,'/')).replace(/[<>:"|?*\u0000-\u001f]/g,' ').replace(/\s+/g,' ').trim();
  return base.slice(-200)||'file';
}
/** The path the person chose, with the right extension on it (a name typed without one gets it). */
export function withExtension(chosen,ext){return new RegExp(`\\.${ext}$`,'i').test(chosen)?chosen:`${chosen}.${ext}`;}

export const downloadsFolder=(home=os.homedir())=>path.join(home,'Downloads');

// ---- remembered places: the guides folder the person chose and the last folder something was saved to
export function createPlaces(dataDir){
  const file=path.join(dataDir,PLACES_FILE);
  const clean=v=>{
    const out={};
    for(const key of ['guides','exports'])if(typeof v?.[key]==='string'&&path.isAbsolute(v[key])&&!/[\u0000-\u001f]/.test(v[key]))out[key]=path.normalize(v[key]);
    return out;
  };
  return {
    file,
    async read(){try{return clean(JSON.parse(await fs.readFile(file,'utf8')));}catch{return {};}},
    async set(key,value){
      const now=await this.read();
      if(value===null)delete now[key];else now[key]=value;
      await fs.mkdir(dataDir,{recursive:true});
      const tmp=`${file}.${process.pid}.tmp`;
      await fs.writeFile(tmp,JSON.stringify(clean(now),null,1));
      await fs.rename(tmp,file);
      return clean(now);
    }
  };
}
/** A folder that is there now: the folder kept, or null. */
export async function folderThere(folder){
  if(!folder)return null;
  try{return (await fs.stat(folder)).isDirectory()?folder:null;}catch{return null;}
}

// ---- the operating system's windows
// Each answer is the chosen path, or null when the person closed the window without choosing. `available` is false where there is no window to show.
const run=(command,args,env,{spawnFn=spawn,timeoutMs=30*60*1000}={})=>new Promise((resolve,reject)=>{
  const child=spawnFn(command,args,{env:{...process.env,...env},windowsHide:true,stdio:['ignore','pipe','pipe']});
  let out='',err='';
  child.stdout.on('data',d=>{out+=d;});child.stderr.on('data',d=>{err+=d;});
  const timer=setTimeout(()=>child.kill(),timeoutMs);
  child.on('error',e=>{clearTimeout(timer);reject(e);});
  child.on('close',code=>{clearTimeout(timer);resolve({code,out:out.trim(),err:err.trim()});});
});

// Windows: the words come in through the environment, never inside the script, so nothing the person typed can become PowerShell. The window that owns
// the dialog is shown first (invisible, on top), so the dialog opens in front of the program and not behind it, and the hidden console does not hide it.
const PS_PRELUDE=`$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$owner=New-Object System.Windows.Forms.Form
$owner.TopMost=$true;$owner.ShowInTaskbar=$false;$owner.Opacity=0;$owner.FormBorderStyle='None';$owner.StartPosition='CenterScreen';$owner.Size=New-Object System.Drawing.Size(1,1)
$owner.Show();$owner.Activate()
`;
const PS_SAVE=`${PS_PRELUDE}$d=New-Object System.Windows.Forms.SaveFileDialog
$d.Title=$env:OSG_DLG_TITLE;$d.FileName=$env:OSG_DLG_NAME;$d.Filter=$env:OSG_DLG_FILTER;$d.DefaultExt=$env:OSG_DLG_EXT;$d.AddExtension=$true;$d.OverwritePrompt=$true
if($env:OSG_DLG_FOLDER -and (Test-Path -LiteralPath $env:OSG_DLG_FOLDER -PathType Container)){$d.InitialDirectory=$env:OSG_DLG_FOLDER}
if($d.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK){[Console]::Out.Write($d.FileName)}
$owner.Close()`;
const PS_FOLDER=`${PS_PRELUDE}$d=New-Object System.Windows.Forms.FolderBrowserDialog
$d.Description=$env:OSG_DLG_TITLE;$d.ShowNewFolderButton=$true
if($env:OSG_DLG_FOLDER -and (Test-Path -LiteralPath $env:OSG_DLG_FOLDER -PathType Container)){$d.SelectedPath=$env:OSG_DLG_FOLDER}
if($d.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK){[Console]::Out.Write($d.SelectedPath)}
$owner.Close()`;
const encoded=script=>Buffer.from(script,'utf16le').toString('base64');
const powershell=()=>path.win32.join(process.env.SystemRoot||process.env.windir||'C:\\Windows','System32','WindowsPowerShell','v1.0','powershell.exe');

// A Mac: AppleScript reads the words from the environment too ("system attribute"). Cancel is error -128, which is "nothing chosen".
const AS_SAVE='tell me to activate\nset f to system attribute "OSG_DLG_FOLDER"\ntry\nset p to choose file name with prompt (system attribute "OSG_DLG_TITLE") default name (system attribute "OSG_DLG_NAME") default location (POSIX file f)\non error number n\nif n is -128 then return ""\nset p to choose file name with prompt (system attribute "OSG_DLG_TITLE") default name (system attribute "OSG_DLG_NAME")\nend try\nreturn POSIX path of p';
const AS_FOLDER='tell me to activate\nset f to system attribute "OSG_DLG_FOLDER"\ntry\nset p to choose folder with prompt (system attribute "OSG_DLG_TITLE") default location (POSIX file f)\non error number n\nif n is -128 then return ""\nset p to choose folder with prompt (system attribute "OSG_DLG_TITLE")\nend try\nreturn POSIX path of p';

export function nativeDialogs({platform=process.platform,spawnFn=spawn}={}){
  const opts={spawnFn};
  const answer=r=>{if(r.code!==0&&!r.out)throw new Error(`The window for choosing a place could not be shown${r.err?`: ${r.err.split('\n').pop()}`:''}.`);return r.out||null;};
  if(platform==='win32'){
    return {available:true,
      async saveFile({title,name,folder,ext}){
        const env={OSG_DLG_TITLE:title,OSG_DLG_NAME:name,OSG_DLG_FOLDER:folder||'',OSG_DLG_EXT:ext,OSG_DLG_FILTER:`${SAVE_KINDS[ext]} (*.${ext})|*.${ext}`};
        return answer(await run(powershell(),['-NoProfile','-NonInteractive','-STA','-ExecutionPolicy','Bypass','-EncodedCommand',encoded(PS_SAVE)],env,opts));
      },
      async chooseFolder({title,folder}){
        return answer(await run(powershell(),['-NoProfile','-NonInteractive','-STA','-ExecutionPolicy','Bypass','-EncodedCommand',encoded(PS_FOLDER)],{OSG_DLG_TITLE:title,OSG_DLG_FOLDER:folder||''},opts));
      },
      async reveal(folder){await run(path.win32.join(process.env.SystemRoot||process.env.windir||'C:\\Windows','explorer.exe'),[folder],{},opts);}
    };
  }
  if(platform==='darwin'){
    return {available:true,
      async saveFile({title,name,folder}){return answer(await run('/usr/bin/osascript',['-e',AS_SAVE],{OSG_DLG_TITLE:title,OSG_DLG_NAME:name,OSG_DLG_FOLDER:folder||os.homedir()},opts));},
      async chooseFolder({title,folder}){return answer(await run('/usr/bin/osascript',['-e',AS_FOLDER],{OSG_DLG_TITLE:title,OSG_DLG_FOLDER:folder||os.homedir()},opts));},
      async reveal(folder){await run('/usr/bin/open',[folder],{},opts);}
    };
  }
  // Linux and the rest: zenity, if it is there. Without it there is no window, and the page falls back to its own download.
  return {available:true,
    async saveFile({title,name,folder}){
      try{const r=await run('zenity',['--file-selection','--save','--confirm-overwrite',`--title=${title}`,`--filename=${path.join(folder||os.homedir(),name)}`],{},opts);return r.code===0?r.out||null:null;}
      catch(e){if(e.code==='ENOENT')throw Object.assign(new Error('There is no window for choosing a place on this computer.'),{code:'no-dialog'});throw e;}
    },
    async chooseFolder({title,folder}){
      try{const r=await run('zenity',['--file-selection','--directory',`--title=${title}`,`--filename=${(folder||os.homedir())+path.sep}`],{},opts);return r.code===0?r.out||null:null;}
      catch(e){if(e.code==='ENOENT')throw Object.assign(new Error('There is no window for choosing a place on this computer.'),{code:'no-dialog'});throw e;}
    },
    async reveal(folder){try{await run('xdg-open',[folder],{},opts);}catch{/* nothing to open it with */}}
  };
}
