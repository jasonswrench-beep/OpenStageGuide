// Giving the person a file the program made (a Word file, a PDF, a workbook, a backup): the program's server shows the computer's own Save As window and
// writes the file where the person chooses (scripts/save-places.mjs). Where there is no such window (the Word add-in, which has no server of its own,
// or a computer without one), the file is the browser's ordinary download, as it always was. Used by the program's page and by its tools frame.

const toBase64=bytes=>{let out='';for(let i=0;i<bytes.length;i+=0x8000)out+=String.fromCharCode(...bytes.subarray(i,i+0x8000));return btoa(out);};

/** The browser's own download. */
export function browserDownload(bytes,name,type){
  const url=URL.createObjectURL(new Blob([bytes],{type}));
  const a=document.createElement('a');a.href=url;a.download=name;a.hidden=true;document.body.append(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),60000);
}

/**
 * Save a file the program made. `data` is bytes, or text (a CSV file, a web page).
 * @returns {Promise<{how:'saved',path:string,name:string}|{how:'cancelled'}|{how:'downloaded',name:string}>}
 */
export async function saveOut(data,name,type='application/octet-stream',{fetchFn=globalThis.fetch,download=browserDownload}={}){
  const bytes=typeof data==='string'?new TextEncoder().encode(data):data;
  const base64=toBase64(bytes);
  const fallback=()=>{download(bytes,name,type);return {how:'downloaded',name};};
  let r;
  try{r=await fetchFn('/api/export',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({name,base64}),cache:'no-store'});}
  catch{return fallback();}
  let answer=null;
  try{answer=await r.json();}catch{answer=null;}
  // No server (404 from a page that is not the program's), or the program says to (no window to choose with): the ordinary download.
  if(r.status===404||r.status===405||!answer||answer.download===true)return fallback();
  if(!r.ok)throw new Error(answer.error||`The program answered ${r.status}`);
  if(answer.cancelled)return {how:'cancelled'};
  return {how:'saved',path:String(answer.path),name:String(answer.name||name)};
}

/**
 * What a pane tool's offerDownload gave back: in the program, where the file went ({how}); in Word's pane (whose download says nothing back), null,
 * and the tool keeps the words it always had.
 */
export async function offered(pending){const r=await pending;return r&&typeof r==='object'&&r.how?r:null;}

/** The name to lead a message with: the whole path where it was saved, or the file's name when it was downloaded. */
export const savedAs=(result,name)=>result?.how==='saved'?result.path:name;
/** The words that end a message about a downloaded file (nothing when it was saved where the person chose). */
export const downloadedTail=result=>result?.how==='downloaded'?' It is in your Downloads folder.':'';

/** What to tell the person about where the file went: one sentence. */
export function savedNote(result,name=''){
  if(result?.how==='saved')return `It is saved as ${result.path}.`;
  if(result?.how==='cancelled')return 'Nothing was saved: the Save window was closed without choosing a place.';
  return `It was downloaded as "${result?.name||name}". Open it from your Downloads folder.`;
}
