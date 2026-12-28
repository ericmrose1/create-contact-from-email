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
 return {body:rows.join('\n'),rows,images,links,containers};
}
function matchAttachment(im,attachments){
 if(!/^cid:/i.test(im.src))return null;
 const cid=cidKey(im.src),inline=attachments.filter(a=>a.isInline!==false);
 const exact=inline.filter(a=>cidKey(a.contentId||a.cid)===cid);
 if(exact.length===1)return exact[0];
 if(exact.length>1)return null;
 const named=inline.filter(a=>clean(a.name||a.fn).toLowerCase()===cid.split('@')[0]);
 return named.length===1?named[0]:null;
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
   try{const result=await recognize(att||null,im);cache.set(key,{discoveryText:clean(result?.text??result),status:'examined'});}
   catch(_){cache.set(key,{discoveryText:'',status:'unread'});}
  }
  out.push({...item,...cache.get(key)});
 }
 return out;
}
function combine(inv,observations,core,own={}){
 const choices=core.textChoices(inv.body,own).map(c=>({...c,imageIds:[]}));
 for(const im of observations){
  const normalized=clean(im.discoveryText).toLowerCase();
  if((own.ownEmail&&normalized.includes(clean(own.ownEmail).toLowerCase()))||(own.ownName&&normalized.split(/\r?\n/).some(line=>clean(line)===clean(own.ownName).toLowerCase())))continue;
  // A contact-rich image is its own candidate unless it shares explicit email
  // evidence with a text block on the same physical row. Never infer ownership
  // merely from proximity or a matching company logo.
  const candidate=core.imageChoice(im,own);
  const local=choices.filter(c=>['text','hybrid'].includes(c.kind)&&c.start<=im.position&&im.position<=c.end);
  const adjacent=choices.filter(c=>['text','hybrid'].includes(c.kind)&&Math.min(Math.abs(c.start-im.position),Math.abs(c.end-im.position))<=1);
  const related=[...new Set([...local,...adjacent])];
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
const api={inventory,matchAttachment,observe,combine,signatureMarker};if(typeof module==='object'&&module.exports)module.exports=api;else root.Step1AImageInventory=api;
})(typeof window!=='undefined'?window:globalThis);
