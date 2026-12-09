// The title page and the copyright page that open the guide's Word file and the participant workbook, when the author turns them on under
// Appearance. Nothing here is a new field: the words come from what the guide already holds. The title is the guide's title, the organization,
// the copyright line and the revision date are the ones typed under Appearance (the look), the licence lines are those of the guide's own
// Licence and permissions page (guide-reference.mjs), and the date is the day the file is made. Pure functions: words in, Word-format paragraphs out.
// Each page is a section of its own, so the caller adds the section's page setup (its paper, its footer) with `vAlign` and `titlePg` from here.
import {para,run} from './guide-ooxml.mjs';
import {STYLE_IDS} from './guide-styles.mjs';
import {findLicence} from './guide-reference.mjs';
import {CC_BADGES} from './cc-badges.mjs';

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

/**
 * The kinds of copyright an author can choose (asked for on 2026-12-09): each one's label for the choice, a few words on what it lets others do,
 * and the sentence the copyright page says. Traditional copyright (all rights reserved) is the default. The Creative Commons ones name the
 * licence and give its address, as Creative Commons asks a marked work to do, and carry its badge (cc-badges.mjs).
 */
const cc=(code,name,help)=>({label:`CC ${code.toUpperCase()} 4.0 (${name})`,help,statement:`This work is licensed under the Creative Commons ${name} 4.0 International License (CC ${code.toUpperCase()} 4.0). To see a copy of the licence, visit https://creativecommons.org/licenses/${code}/4.0/`,holder:true});
export const RIGHTS=Object.freeze({
  'all-rights':{label:'© All rights reserved (traditional copyright)',help:'Traditional copyright, used unless you choose another kind. Nobody may copy, share or change the work without your written permission.',statement:'All rights reserved. No part of this work may be copied, shared or changed without written permission from the copyright holder.',holder:true},
  'cc-by':cc('by','Attribution','This license lets others distribute, remix, tweak, and build upon your work, even commercially, as long as they credit you for the original creation. This is the most accommodating of licenses offered. Recommended for maximum dissemination and use of licensed materials.'),
  'cc-by-sa':cc('by-sa','Attribution-ShareAlike','This license lets others remix, tweak, and build upon your work even for commercial purposes, as long as they credit you and license their new creations under the identical terms. This license is often compared to “copyleft” free and open source software licenses. All new works based on yours will carry the same license, so any derivatives will also allow commercial use. This is the license used by Wikipedia, and is recommended for materials that would benefit from incorporating content from Wikipedia and similarly licensed projects.'),
  'cc-by-nc':cc('by-nc','Attribution-NonCommercial','This license lets others remix, tweak, and build upon your work non-commercially, and although their new works must also acknowledge you and be non-commercial, they don’t have to license their derivative works on the same terms.'),
  'cc-by-nc-sa':cc('by-nc-sa','Attribution-NonCommercial-ShareAlike','This license lets others remix, tweak, and build upon your work non-commercially, as long as they credit you and license their new creations under the identical terms.'),
  'cc-by-nd':cc('by-nd','Attribution-NoDerivatives','This license lets others reuse the work for any purpose, including commercially; however, it cannot be shared with others in adapted form, and credit must be provided to you.'),
  'cc-by-nc-nd':cc('by-nc-nd','Attribution-NonCommercial-NoDerivatives','This license is the most restrictive of our six main licenses, only allowing others to download your works and share them with others as long as they credit you, but they can’t change them in any way or use them commercially.'),
  'cc0':{label:'CC0 1.0 (no rights reserved)',help:'Our CC0 tool allows licensors to waive all rights and place a work in the public domain.',statement:'To the extent possible under law, the authors have waived all copyright and related rights to this work under CC0 1.0 Universal. To see a copy of the dedication, visit https://creativecommons.org/publicdomain/zero/1.0/',holder:false},
  'public-domain':{label:'Public domain',help:'Our Public Domain Mark allows any web user to “mark” a work as being in the public domain.',statement:'This work is in the public domain: it is free of known copyright restrictions.',holder:false}
});
export const RIGHTS_IDS=Object.freeze(Object.keys(RIGHTS));
// The descriptions of the Creative Commons licences, CC0 and the Public Domain Mark are Creative Commons' own words, from
// https://creativecommons.org/share-your-work/use-remix/cc-licenses/ (retrieved December 9, 2026), used under CC BY 4.0; the panel says so.
export const RIGHTS_HELP_CREDIT='The descriptions of the Creative Commons licences are from creativecommons.org, used under CC BY 4.0.';
export const DEFAULT_RIGHTS='all-rights';
export const cleanRights=v=>RIGHTS_IDS.includes(v)?v:DEFAULT_RIGHTS;
/** The badge picture of a kind of copyright ({width,height,png} at 93 px high), or null for traditional copyright. */
export const rightsBadge=id=>CC_BADGES[id]||null;
export const badgeAlt=id=>`${RIGHTS[id]?.label||''} badge`.trim();
// The badge on the page: 31 points high (its usual size), its width kept in proportion. EMU: 12700 to the point.
export const BADGE_RID='rIdCcBadge';
/** The badge of the licence the guide's own Licence and permissions page names ("CC BY-NC 4.0", "CC0"), or '' when it names none. */
export function badgeOfWords(lines){
  const text=lines.join(' ');
  const m=/\bCC (BY(?:-NC)?(?:-SA|-ND)?) 4\.0\b/.exec(text);
  if(m)return `cc-${m[1].toLowerCase()}`;
  return /\bCC0\b/.test(text)?'cc0':'';
}
export function badgeRun(id,docPr=900){
  const b=rightsBadge(id);
  if(!b)return '';
  const cy=31*12700,cx=Math.round(cy*b.width/b.height),alt=badgeAlt(id).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;');
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${docPr}" name="Licence badge" descr="${alt}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="licence-badge.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${BADGE_RID}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

/** A typed copyright line always carries its sign: "(c)" becomes ©, and a line with neither © nor the word copyright gets © in front. */
export function withCopyrightSign(v){
  const line=oneLine(v,120).replace(/\((c|C)\)/g,'©');
  if(!line)return '';
  return /©|copyright/i.test(line)?line:`© ${line}`.slice(0,120);
}
/** The authors as a list of names (or "name, role"), from what was typed one to a line, or stored: at most 12, each one line. */
export function authorList(v){
  const items=Array.isArray(v)?v:String(v??'').split(/[\r\n;]+/);
  return items.map(a=>oneLine(a,120)).filter(Boolean).slice(0,12);
}
/** The authors in a sentence: "Ann Lee and Bo Park"; with a role in any name ("Ann Lee, editor") they are set apart with semicolons. */
export function authorsInWords(list,language='en-US'){
  if(!list.length)return '';
  if(list.some(a=>a.includes(',')))return list.join('; ');
  try{return new Intl.ListFormat(language||'en-US',{style:'long',type:'conjunction'}).format(list);}
  catch{return new Intl.ListFormat('en-US',{style:'long',type:'conjunction'}).format(list);}
}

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
  const name=oneLine(title,2000)||'Guide',organization=oneLine(look.organization,120),revised=revisedLine(look.revised);
  const authors=authorList(look.authors),rightsId=cleanRights(look.rights),kindOf=RIGHTS[rightsId];
  // The guide's own Licence and permissions page, when it has one, is its licence: its words are used, and the kind chosen here adds only its badge.
  // Without one, the kind chosen here says the licence. With a kind that has a holder and no copyright line typed, the line is made from the year and
  // the organization (or else the authors); with no holder named at all, the caller's note says so.
  const ownPage=licence.length>0;
  const holder=organization||authorsInWords(authors,language);
  const year=(date instanceof Date&&!Number.isNaN(date.getTime())?date:new Date()).getFullYear();
  const typed=withCopyrightSign(look.copyright);
  const copyright=typed||(!ownPage&&kindOf.holder&&holder?`© ${year} ${holder}`:'');
  const statement=ownPage?'':kindOf.statement;
  const rights=[copyright,statement,...licence].filter(Boolean);
  const unnamed=!ownPage&&kindOf.holder&&!copyright;
  const authorsLine=authors.length?`${authors.length>1?'Authors':'Author'}: ${authorsInWords(authors,language)}`:'';
  return {
    title:name,kind,organization,revised,authors,authorsLine,
    titlePage:[organization,name,kind,...authors,revised].filter(Boolean),
    copyrightPage:[name,kind,authorsLine,organization,...rights,...(unnamed&&missingNote?[missingNote]:[]),revised,madeLine(date,language)].filter(Boolean),
    rights,made:madeLine(date,language),copyrightLine:copyright,rightsId,badge:ownPage?badgeOfWords(licence):(rightsBadge(rightsId)?rightsId:''),statement,ownPage,unnamed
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
    para(null,sized(words.kind,32),`<w:spacing w:before="240" w:after="${words.authors?.length?240:480}"/>${CENTRE}`),
    ...(words.authors||[]).map((a,i,all)=>para(null,sized(a,26),`<w:spacing w:after="${i===all.length-1?480:60}"/>${CENTRE}`)),
    words.revised?para(null,sized(words.revised,22),CENTRE):'',
    extra
  ].join('');
}

/** The paragraphs of the copyright page: the title and what it is, the organization, the copyright line and the licence, the revision and the day made. */
export function copyrightPageXml(words,{missingNote='',badge=false}={}){
  const small=t=>para(null,sized(t,20),'<w:spacing w:after="120"/>');
  // The badge goes after the copyright line, before the licence's words (only when the file carries the picture: `badge`).
  const rights=[...words.rights,...(words.unnamed&&missingNote?[missingNote]:[])];
  const at=badge&&words.badge?(words.copyrightLine?1:0):-1;
  return [
    para(null,sized(words.title,24),'<w:spacing w:after="0"/>'),
    small(words.kind),
    words.authorsLine?small(words.authorsLine):'',
    words.organization?small(words.organization):'',
    ...rights.map((r,i)=>(i===at?para(null,badgeRun(words.badge),'<w:spacing w:before="120" w:after="120"/>'):'')+small(r)),
    words.revised?small(words.revised):'',
    small(words.made)
  ].join('');
}

/** What goes inside a section's page setup for each page: the title page centred top to bottom, the copyright page at the foot. Both have no footer. */
export const FRONT_SECTION={title:'<w:vAlign w:val="center"/><w:titlePg/>',copyright:'<w:vAlign w:val="bottom"/><w:titlePg/>'};
