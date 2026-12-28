/* Step 1A only: retain physical image positions; preliminary OCR is injected. */
(function(root){
'use strict';
const clean=s=>String(s||'').trim();
const cidKey=s=>{let v=clean(s).replace(/^cid:/i,'').replace(/^<|>$/g,'');try{v=decodeURIComponent(v)}catch(_){}return v.toLowerCase()};
const blockTags=new Set(['P','DIV','LI','TR','TABLE','BLOCKQUOTE','SECTION','ARTICLE','ADDRESS','HR','H1','H2','H3','H4','H5','H6']);
const ignoreTags=new Set(['SCRIPT','STYLE','NOSCRIPT','HEAD','META','LINK','TITLE','XML']);
// Explicit client-generated signature markers are boundary evidence, not
// requirements for discovery. Never deduplicate a repeated HTML id.
function signatureMarker(node){
 const hint=clean(node.getAttribute('data-signature-name'));
 const id=clean(node.getAttribute('id'));
 const classes=clean(node.getAttribute('class')).split(/\s+/);
 if(hint||/^(?:x_)*signature$/i.test(id)||/^(?:x_)*ms-outlook-mobile-signature$/i.test(id)||
    classes.some(c=>/^(?:gmail_signature|AppleMailSignature|moz-signature)$/i.test(c)))
  return {hint,marker:hint?'data-signature-name':id||classes.find(c=>/^(?:gmail_signature|AppleMailSignature|moz-signature)$/i.test(c))};
 return null;
}
function inventory(html,Parser=root.DOMParser){
 const template=root.document?.createElement('template');
 let source;
 if(template){template.innerHTML=String(html||'');source=template.content;}
 else source=new Parser().parseFromString(String(html||''),'text/html').body;
 const rows=[''],images=[],links=[],containers=[],occupied=new Set();let row=0,containerIndex=0;
 const next=()=>{if(clean(rows[row])||occupied.has(row)){rows.push('');row++}};
 const add=s=>{rows[row]+=String(s||'').replace(/[\r\n\t]+/g,' ')};
 function walk(node){
  if(node.nodeType===3){add(node.nodeValue);return}
  if(node.nodeType!==1)return;
  const tag=node.tagName.toUpperCase();if(ignoreTags.has(tag))return;
  if(tag==='BR'){next();return}
  if(tag==='IMG'){
   const original=clean(node.getAttribute('originalsrc'));
   const src=/^cid:/i.test(original)?original:clean(node.getAttribute('src')),anchor=node.closest('a');
   const img={id:'img-'+images.length,position:row,src,alt:clean(node.getAttribute('alt')),href:clean(anchor?.getAttribute('href')),width:parseInt(node.getAttribute('width')||node.style?.width||'0',10)||0,height:parseInt(node.getAttribute('height')||node.style?.height||'0',10)||0};
   images.push(img);occupied.add(row);return;
  }
  const marker=signatureMarker(node);
  const block=blockTags.has(tag);
  if(block||marker)next();
  const start=row,firstImage=images.length,firstLink=links.length;
  const containerId=marker?'sig-'+containerIndex++:'';
  const childContainerStart=containers.length;
  if(tag==='A')links.push({position:row,href:clean(node.getAttribute('href')),text:clean(node.textContent)});
  for(const child of node.childNodes)walk(child);
  if(tag==='TD'||tag==='TH')add(' ');
  if(marker){
   let end=row;
   while(end>start&&!clean(rows[end])&&!occupied.has(end))end--;
   containers.push({...marker,id:containerId,start,end,imageIds:images.slice(firstImage).map(im=>im.id),
    links:links.slice(firstLink),children:containers.slice(childContainerStart).map(c=>c.id)});
  }
  if(block||marker)next();
 }
 for(const child of source.childNodes)walk(child);
 return {body:rows.join('\n'),rows,images,links,containers,format:'html'};
}
function matchAttachment(im,attachments){
 if(im.attachmentId){
  const matches=attachments.filter(a=>a.isInline===true&&String(a.id)===String(im.attachmentId));
  return matches.length===1?matches[0]:null;
 }
 if(!/^cid:/i.test(im.src))return null;
 const cid=cidKey(im.src),inline=attachments.filter(a=>a.isInline!==false);
 const exact=inline.filter(a=>cidKey(a.contentId||a.cid)===cid);
 if(exact.length===1)return exact[0];
 if(exact.length>1)return null;
 const named=inline.filter(a=>clean(a.name||a.fn).toLowerCase()===cid.split('@')[0]);
 return named.length===1?named[0]:null;
}
// A plain representation may still carry explicit CID placeholders. Keep
// original row positions, and do not infer an attachment's position from its
// order in Outlook's attachment collection.
function plainInventory(body){
 const rows=String(body||'').replace(/\r\n?/g,'\n').split('\n'),images=[];
 for(let position=0;position<rows.length;position++){
  for(const m of rows[position].matchAll(/\[cid:([^\]\s]+)\]/gi)){
   images.push({id:'plain-img-'+images.length,position,src:'cid:'+m[1],width:0,height:0});
  }
 }
 return {rows,body:rows.join('\n'),images,links:[],containers:[],format:'plain'};
}
// Independently inspect inline attachments that were not referenced in the
// available body markup. Their position/occurrence count cannot be inferred.
function addUnplacedInline(inv,attachments){
 const images=[...inv.images];
 const referenced=new Set(images.map(im=>matchAttachment(im,attachments)?.id).filter(Boolean).map(String));
 for(const att of attachments){
  if(att.isInline!==true||!att.id||referenced.has(String(att.id)))continue;
  if(!/^image\//i.test(att.contentType||'')&&!/\.(?:png|jpe?g|gif|bmp|webp)$/i.test(att.name||''))continue;
  images.push({id:'unplaced-'+images.length,attachmentId:att.id,src:'',position:inv.rows.length+images.length,
   width:0,height:0,unplaced:true});
  referenced.add(String(att.id));
 }
 return {...inv,images};
}
async function observe(inv,attachments,recognize){
 const cache=new Map(),out=[];
 for(const im of inv.images){
  const item={...im,discoveryText:'',status:'unread'};
  if(im.width&&im.height&&im.width<=24&&im.height<=24){out.push({...item,status:'tiny'});continue}
  const att=matchAttachment(im,attachments);
  const inlineData=/^data:image\/(?:png|jpe?g|gif|webp|bmp);base64,/i.test(im.src);
  if(!att&&!inlineData){out.push({...item,status:'unavailable'});continue}
  const key=att?(att.id||att.contentId||att.cid||att.name||att.fn):im.src;
  if(!cache.has(key)){
   try{const result=await recognize(att||null,im);cache.set(key,{discoveryText:clean(result?.text??result),status:'examined',imageFingerprint:result?.imageFingerprint||''});}
   catch(_){cache.set(key,{discoveryText:'',status:'unread'});}
  }
  out.push({...item,...cache.get(key)});
 }
 return out;
}
function combine(inv,observations,core,own={}){
 const ranges=[],choices=[];
 const owns=text=>{
  const v=clean(text).toLowerCase();
  return !!((own.ownEmail&&v.includes(clean(own.ownEmail).toLowerCase()))||
   (own.ownName&&v.split(/\r?\n/).some(line=>clean(line)===clean(own.ownName).toLowerCase())));
 };
 // A wrapper around several distinct marked signatures is not itself a
 // further occurrence. A single nested marker may describe one physical
 // signature: preserve the outer extent if no quoted-message boundary is
 // crossed, and the explicit names (when both supplied) agree.
 const containers=(inv.containers||[]).filter(c=>!inv.rows.slice(c.start,c.end+1).some(line=>/^(?:From|Sent|Subject):\s/i.test(clean(line))));
 const leaves=containers.filter(c=>!containers.some(x=>c.children?.includes(x.id)));
 const eligible=containers.filter(c=>{
  const descendants=leaves.filter(x=>x.id===c.id||c.children?.includes(x.id));
  if(descendants.length!==1)return false;
  return !c.hint||!descendants[0].hint||clean(c.hint).toLowerCase()===clean(descendants[0].hint).toLowerCase();
 });
 const marked=eligible.filter(c=>!eligible.some(x=>x.id!==c.id&&x.children?.includes(c.id))).sort((a,b)=>a.start-b.start||a.end-b.end);
 const assignedImages=new Set();
 for(const c of marked){
  const text=inv.rows.slice(c.start,c.end+1).map(clean).filter(Boolean).join('\n');
  const images=observations.filter(im=>c.imageIds.includes(im.id)&&im.status!=='tiny');
  const ocr=images.map(im=>clean(im.discoveryText)).filter(Boolean).join('\n');
  if(!text&&!ocr&&!images.length)continue;
  // The name attribute is supporting evidence and never replaces the
  // actual signature contents or the individual physical occurrence.
  const first=text.split('\n').find(line=>clean(line))||'';
  const ownHint=own.ownName&&clean(c.hint).toLowerCase()===clean(own.ownName).toLowerCase();
  const isOwn=owns(text)||owns(ocr)||ownHint;
  // A misleading marker wrapping mail headers is not an authoritative span.
  if(text.split('\n').some(line=>/^(?:From|Sent|Subject):\s/i.test(line)))continue;
  ranges.push({start:c.start,end:c.end});
  for(const im of images)assignedImages.add(im.id);
  if(isOwn)continue;
  const kind=images.length?(text?'hybrid':ocr?'image':'possible-image'):'text';
  choices.push({id:'container:'+c.id,kind,start:c.start,end:c.end,
   preview:text||ocr||'Original marked signature image requires review.',
   label:clean(c.hint)||first||ocr.split('\n')[0]||'Possible signature',
   imageIds:images.map(im=>im.id),links:c.links||[],boundarySource:c.marker,review:true});
 }
 // Analyze every unclaimed interval, preserving original row indices.
 // A marked span is a hard boundary, not a blank line that joins two runs.
 let start=0;
 const addInterval=(a,b)=>{
  if(b<a)return;
  for(const c of core.textChoices(inv.rows.slice(a,b+1).join('\n'),own))
   choices.push({...c,id:c.id+'@'+a,start:c.start+a,end:c.end+a,imageIds:[]});
 };
 for(const range of ranges){addInterval(start,range.start-1);start=Math.max(start,range.end+1);}
 addInterval(start,inv.rows.length-1);
 for(const im of observations){
  if(assignedImages.has(im.id))continue;
  const normalized=clean(im.discoveryText).toLowerCase();
  if((own.ownEmail&&normalized.includes(clean(own.ownEmail).toLowerCase()))||(own.ownName&&normalized.split(/\r?\n/).some(line=>clean(line)===clean(own.ownName).toLowerCase())))continue;
  // A contact-rich image is its own candidate unless it shares explicit email
  // evidence with a text block on the same physical row. Never infer ownership
  // merely from proximity or a matching company logo.
  const candidate=core.imageChoice(im,own);
  const local=choices.filter(c=>['text','hybrid'].includes(c.kind)&&c.start<=im.position&&im.position<=c.end);
  const adjacent=choices.filter(c=>['text','hybrid'].includes(c.kind)&&Math.min(Math.abs(c.start-im.position),Math.abs(c.end-im.position))<=1);
  const related=[...new Set([...local,...adjacent])];
  if(im.unplaced){
   if(candidate)choices.push({...candidate,alignmentUncertain:true,representation:'inline image — position unknown'});
   continue;
  }
  if(candidate){
   const emails=s=>String(s||'').toLowerCase().match(/[\w.+-]+@[\w.-]+\.[a-z]{2,}/g)||[];
   const same=related.filter(c=>emails(c.preview).some(e=>emails(im.discoveryText).includes(e)));
   if(same.length===1){same[0].kind='hybrid';same[0].imageIds.push(im.id);}
   else choices.push(candidate);
  }else if(im.status==='examined'&&im.discoveryText){
   // Attach an inline logo only if the exact row has text within this choice.
   // The logo transcription is not inserted into Notes or interpreted here.
   const brandKey=t=>String(t||'').toLowerCase().replace(/[^a-z0-9]/g,'');
   const brand=brandKey(im.discoveryText), matching=related.filter(c=>brand.length>=4&&brand.length<=70&&brandKey(c.preview).includes(brand));
   const target=local.length===1&&clean(inv.rows[im.position])?local[0]:matching.length===1?matching[0]:null;
   if(target){target.kind='hybrid';target.imageIds.push(im.id);}
  }else if(im.status==='unavailable'||im.status==='unread'){
   // Keep an uncertain, unreadable occurrence distinct from confirmed contacts.
   const before=clean(inv.rows[im.position-1]),onRow=clean(inv.rows[im.position]);
   const after=clean(inv.rows[im.position+1]);
   const explicit=/(?:contact (?:information|details)|(?:his|her|their|my) contact (?:is|details)|(?:business|contact) card)\s*[:.]?$/i.test(before+' '+onRow);
   const footer=(!after||/^(?:From:|Sent:|Subject:|On .+wrote:|Notice:|Confidential|Please consider)/i.test(after));
   if((explicit||(im.href&&footer))&&(!im.width||im.width>=80)&&(!im.height||im.height>=30))choices.push({id:'possible:'+im.id,kind:'possible-image',start:im.position,end:im.position,imageIds:[im.id],label:'Possible image signature (unreadable)',preview:'The original image could not be retrieved or read. Verify the image in the email.',review:true});
  }
 }
 return choices.sort((a,b)=>a.start-b.start||a.id.localeCompare(b.id));
}

// Comparison-only normalization. The chosen source text itself is untouched.
function rowKey(raw){
 return clean(raw).replace(/[\u00ad\u200b-\u200d\ufeff]/g,'')
  .replace(/<\s*(?:https?:\/\/|mailto:|tel:)[^>]*>/gi,' ')
  .replace(/^\[cid:[^\]]+\]$/i,'')
  .replace(/\s+/g,' ').trim().toLowerCase();
}
// Align the two representations by their physical reading order, not by
// global email/name identity. Repeated identical rows are matched one-to-one.
function alignRows(htmlRows,plainRows){
 const seq=rows=>rows.map((v,i)=>({i,k:rowKey(v)})).filter(x=>x.k);
 const a=seq(htmlRows),b=seq(plainRows),out=new Map();
 const cols=b.length+1,cells=(a.length+1)*cols;
 if(cells<=3000000&&Math.min(a.length,b.length)<65535){
  const dp=new Uint16Array(cells);
  for(let i=a.length-1;i>=0;i--)for(let j=b.length-1;j>=0;j--){
   const p=i*cols+j;dp[p]=a[i].k===b[j].k?1+dp[p+cols+1]:Math.max(dp[p+cols],dp[p+1]);
  }
  let i=0,j=0;
  while(i<a.length&&j<b.length){
   if(a[i].k===b[j].k){out.set(b[j].i,a[i].i);i++;j++;}
   else if(dp[(i+1)*cols+j]>dp[i*cols+j+1])i++;else j++;
  }
 }else{
  // Bounded conservative fallback for unusually large chains: only unique
  // exact row anchors, in source order. Unaligned choices remain reviewable.
  const index=new Map(),counts=new Map();
  for(const x of a){if(index.has(x.k))index.set(x.k,-1);else index.set(x.k,x.i);}
  for(const x of b)counts.set(x.k,(counts.get(x.k)||0)+1);
  let cursor=-1;
  for(const x of b){const h=index.get(x.k);if(counts.get(x.k)===1&&h!==undefined&&h>cursor){out.set(x.i,h);cursor=h;}}
 }
 return out;
}
function reconcileRepresentations(inv,htmlChoices,plainBody,core,own={}){
 if(!clean(plainBody))return htmlChoices;
 const rows=String(plainBody).replace(/\r\n?/g,'\n').split('\n');
 const aligned=alignRows(inv.rows,rows);
 const choices=htmlChoices.map(c=>({...c,order:c.start}));
 // These coordinates remain fixed even if the preferred capture text changes.
 const spans=choices.filter(c=>['text','hybrid'].includes(c.kind)).map(c=>({c,start:c.start,end:c.end}));
 const plain=core.textChoices(rows.join('\n'),own);
 const positions=(a,b)=>{
  const hits=[];
  for(let i=a;i<=b;i++)if(aligned.has(i))hits.push({p:i,h:aligned.get(i),key:rowKey(rows[i])});
  return hits;
 };
 const addPlain=p=>{
  const hits=positions(p.start,p.end),known=hits.length?hits[0].h:null;
  choices.push({...p,id:'plain:'+p.start+':'+p.end,imageIds:[],sourceRows:rows,
   order:known===null?inv.rows.length+p.start:known,
   representation:'plain-text only',alignmentUncertain:known===null});
 };
 const independent=(a,b)=>{
  if(b<a)return [];
  return core.textChoices(rows.slice(a,b+1).join('\n'),own).filter(c=>{
   const ev=core.evidence(c.preview);return ev.email||ev.phone;
  }).map(c=>({...c,start:c.start+a,end:c.end+a}));
 };
 for(const p of plain){
  const hits=positions(p.start,p.end);
  const overlaps=spans.map(span=>({...span,hits:hits.filter(h=>h.h>=span.start&&h.h<=span.end)})).filter(x=>x.hits.length);
  const strong=overlaps.filter(x=>x.hits.length>=2||x.hits.some(h=>{const e=core.evidence(h.key);return e.email||e.phone;}));
  if(!strong.length){addPlain(p);continue;}
  // Claim only the physically aligned extent of known signatures. Re-scan
  // the remainder for independently recognizable contact blocks first.
  const ranges=strong.map(x=>({start:x.hits[0].p,end:x.hits.at(-1).p})).sort((a,b)=>a.start-b.start);
  let at=p.start;const remainder=[];
  for(const x of ranges){remainder.push(...independent(at,x.start-1));at=Math.max(at,x.end+1);}
  remainder.push(...independent(at,p.end));
  let expanded=false;
  if(strong.length===1&&overlaps.length===1&&!remainder.length){
   const x=strong[0],c=x.c;
   const htmlKeys=c.preview.split('\n').map(rowKey).filter(Boolean),plainKeys=p.preview.split('\n').map(rowKey).filter(Boolean);
   // Test ordered inclusion, not merely a bag of repeated lines.
   let j=0;for(const k of plainKeys)if(k===htmlKeys[j])j++;
   const contained=j===htmlKeys.length;
   const other=hits.some(h=>h.h<x.start||h.h>x.end);
   if(!c.boundarySource&&c.kind==='text'&&contained&&plainKeys.length>htmlKeys.length&&!other&&!c.sourceRows){
    Object.assign(c,{preview:p.preview,label:p.label,sourceRows:rows,start:p.start,end:p.end,representation:'plain-text extension'});
    expanded=true;
   }
  }
  if(!expanded)for(const c of remainder)addPlain(c);
 }
 return choices.sort((a,b)=>a.order-b.order||a.id.localeCompare(b.id));
}


// Step 1A final selection-list filter. Compare full content, never name/email
// alone. Keep each physical discovery internally and select the first
// occurrence in the already established source order as representative.
function distinctChoices(inv,choices,observations,attachments=[]){
 const byId=new Map(observations.map(im=>[im.id,im]));
 // Do not normalize case, punctuation, internal whitespace, addresses,
 // phone formatting, or any other captured signature content here.
 const exactText=v=>String(v??'').replace(/\r\n?/g,'\n');
 const keyFor=c=>{
  if(c.alignmentUncertain||c.kind==='possible-image')return null;
  const ids=c.imageIds||[],images=ids.map(id=>byId.get(id));
  if(images.some(im=>!im||im.unplaced||im.status!=='examined'))return null;
  // If graphics in this span were not confidently assigned, the complete
  // contents cannot be compared. Even tiny unread images are not proof
  // of equality. Preserve the choice rather than making an assumption.
  if(!c.sourceRows&&observations.some(im=>!im.unplaced&&im.position>=c.start&&im.position<=c.end&&!ids.includes(im.id)))return null;
  const rows=c.sourceRows||inv.rows;
  const slot=position=>Number.isInteger(position)&&Array.isArray(rows)
   ?rows.slice(c.start,Math.max(c.start,position)).filter(v=>String(v??'').trim()).length:null;
  const graphics=[];
  for(const im of images){
   const att=matchAttachment(im,attachments);
   const asset=im.imageFingerprint?['bytes',im.imageFingerprint]:
    att?.id?['attachment',String(att.id)]:
    /^data:image\/(?:png|jpe?g|gif|webp|bmp);base64,/i.test(im.src||'')?['data',im.src]:null;
   if(!asset)return null;
   graphics.push([asset,exactText(im.href),exactText(im.alt),im.width??null,im.height??null,c.kind==='image'?null:slot(im.position)]);
  }
  const links=c.links||(!c.sourceRows?(inv.links||[]).filter(l=>l.position>=c.start&&l.position<=c.end):[]);
  const linkKeys=links.map(l=>[exactText(l.text),exactText(l.href),slot(l.position)]);
  const content=c.kind==='image'?'':exactText(c.preview);
  if(c.kind==='image'&&!graphics.length||c.kind!=='image'&&!content)return null;
  // Include original nonblank rows as a second equality check, including
  // URL wrappers the display text may omit. Ignore only blank padding and
  // leading/trailing row whitespace used for layout by the inventory.
  const raw=c.kind==='image'||!Array.isArray(rows)?null:rows.slice(c.start,c.end+1).map(v=>exactText(v).trim()).filter(Boolean);
  const source=c.sourceRows?'plain':inv.format||'inventory';
  return JSON.stringify([source,c.kind,content,raw,graphics,linkKeys]);
 };
 const groups=new Map(),out=[];
 for(const c of choices){
  const key=keyFor(c);
  if(key!==null&&groups.has(key)){
   const representative=groups.get(key);
   representative.duplicateCount++;
   representative.duplicateOccurrenceIds.push(c.id);
   continue;
  }
  const item={...c,duplicateCount:1,duplicateOccurrenceIds:[c.id]};
  out.push(item);
  if(key!==null)groups.set(key,item);
 }
 return out;
}

const api={inventory,plainInventory,addUnplacedInline,matchAttachment,observe,combine,signatureMarker,reconcileRepresentations,alignRows,distinctChoices};if(typeof module==='object'&&module.exports)module.exports=api;else root.Step1AImageInventory=api;
})(typeof window!=='undefined'?window:globalThis);
