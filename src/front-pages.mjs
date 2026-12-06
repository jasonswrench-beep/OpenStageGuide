// The title page and the copyright page that open the guide's Word file and the participant workbook, when the author turns them on under
// Appearance. Nothing here is a new field: the words come from what the guide already holds. The title is the guide's title, the organization,
// the copyright line and the revision date are the ones typed under Appearance (the look), the licence lines are those of the guide's own
// Licence and permissions page (guide-reference.mjs), and the date is the day the file is made. Pure functions: words in, Word-format paragraphs out.
// Each page is a section of its own, so the caller adds the section's page setup (its paper, its footer) with `vAlign` and `titlePg` from here.
import {para,run} from './guide-ooxml.mjs';
import {STYLE_IDS} from './guide-styles.mjs';
import {findLicence} from './guide-reference.mjs';

export const FRONT_DEFAULTS=Object.freeze({titlePage:false,copyrightPage:false});
const oneLine=(s,max=400)=>String(s??'').replace(/[\u0000-\u001f\u007f]+/g,' ').replace(/\s+/g,' ').trim().slice(0,max);
const CENTRE='<w:jc w:val="center"/>';
const sized=(text,halfPoints,{bold=false}={})=>`<w:r><w:rPr>${bold?'<w:b/>':''}<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/></w:rPr><w:t xml:space="preserve">${String(text).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')}</w:t></w:r>`;

/** The day a copy is made, written out in the guide's language ("December 6, 2026" in en-US). */
export function madeOn(date=new Date(),language='en-US'){
  const d=date instanceof Date&&!Number.isNaN(date.getTime())?date:new Date();
  try{return new Intl.DateTimeFormat(language||'en-US',{year:'numeric',month:'long',day:'numeric'}).format(d);}
  catch{return new Intl.DateTimeFormat('en-US',{year:'numeric',month:'long',day:'numeric'}).format(d);}
}
export const madeLine=(date,language)=>`This copy was made on ${madeOn(date,language)}.`;
export const revisedLine=revised=>oneLine(revised,40)?`Revised ${oneLine(revised,40)}`:'';

/** The lines of the guide's Licence and permissions page (not its heading), from the guide's paragraphs ({text,style,builtIn}); [] when it has none. */
export function licenceLines(paras){
  const l=findLicence(paras||[]);
  if(!l)return [];
  return paras.slice(l.start+1,l.end+1).map(p=>oneLine(p.text,2000)).filter(Boolean);
}

/**
 * The words of the two pages, as lines, so the caller (and its checks) can see exactly what will be written.
 * kind: 'Facilitator guide' or 'Participant workbook'. look: {organization,copyright,revised}. licence: lines from licenceLines.
 * `missingNote` is written on the copyright page when it has no copyright line and no licence (the guide says so; the workbook does not).
 */
export function frontWords({title,kind,look={},licence=[],date=new Date(),language='en-US',missingNote=''}){
  const name=oneLine(title,2000)||'Guide',organization=oneLine(look.organization,120),copyright=oneLine(look.copyright,120),revised=revisedLine(look.revised);
  const rights=[copyright,...licence].filter(Boolean);
  return {
    title:name,kind,organization,revised,
    titlePage:[organization,name,kind,revised].filter(Boolean),
    copyrightPage:[name,kind,organization,...(rights.length?rights:(missingNote?[missingNote]:[])),revised,madeLine(date,language)].filter(Boolean),
    rights,made:madeLine(date,language)
  };
}

/**
 * The paragraphs of the title page: the organization, the title (in the guide's title style), what the document is, and the revision date,
 * centred. `extra` is any paragraph XML the caller puts at the foot of the page (the workbook's "Name:" line).
 */
export function titlePageXml(words,{titleStyle=STYLE_IDS.guideTitle,extra=''}={}){
  return [
    words.organization?para(null,sized(words.organization,28),`<w:spacing w:after="480"/>${CENTRE}`):'',
    para(titleStyle,run(words.title),CENTRE),
    para(null,sized(words.kind,32),`<w:spacing w:before="240" w:after="480"/>${CENTRE}`),
    words.revised?para(null,sized(words.revised,22),CENTRE):'',
    extra
  ].join('');
}

/** The paragraphs of the copyright page: the title and what it is, the organization, the copyright line and the licence, the revision and the day made. */
export function copyrightPageXml(words,{missingNote=''}={}){
  const small=t=>para(null,sized(t,20),'<w:spacing w:after="120"/>');
  const rights=words.rights.length?words.rights:(missingNote?[missingNote]:[]);
  return [
    para(null,sized(words.title,24),'<w:spacing w:after="0"/>'),
    small(words.kind),
    words.organization?small(words.organization):'',
    ...rights.map(small),
    words.revised?small(words.revised):'',
    small(words.made)
  ].join('');
}

/** What goes inside a section's page setup for each page: the title page centred top to bottom, the copyright page at the foot. Both have no footer. */
export const FRONT_SECTION={title:'<w:vAlign w:val="center"/><w:titlePg/>',copyright:'<w:vAlign w:val="bottom"/><w:titlePg/>'};
