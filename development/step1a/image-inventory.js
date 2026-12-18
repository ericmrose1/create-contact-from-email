/* Step 1A only: retain physical image positions; preliminary OCR is injected. */
(function(root){
'use strict';
const clean=s=>String(s||'').trim();
const cidKey=s=>{let v=clean(s).replace(/^cid:/i,'').replace(/^<|>$/g,'');try{v=decodeURIComponent(v)}catch(_){}return v.toLowerCase()};
const blockTags=new Set(['P','DIV','LI','TR','TABLE','BLOCKQUOTE','SECTION','ARTICLE','ADDRESS','HR','H1','H2','H3','H4','H5','H6']);
const ignoreTags=new Set(['SCRIPT','STYLE','NOSCRIPT','HEAD','META','LINK','TITLE','XML']);
function inventory(html,Parser=root.DOMParser){
 const doc=new Parser().parseFromString(String(html||''),'text/html');
 const rows=[''],images=[],occupied=new Set();let row=0;
 const next=()=>{if(clean(rows[row])||occupied.has(row)){rows.push('');row++}};
 const add=s=>{rows[row]+=String(s||'').replace(/[\r\n\t]+/g,' ')};
 function walk(node){
  if(node.nodeType===3){add(node.nodeValue);return}
  if(node.nodeType!==1)return;
  const tag=node.tagName.toUpperCase();if(ignoreTags.has(tag))return;
  if(tag==='BR'){next();return}
  if(tag==='IMG'){
   const src=clean(node.getAttribute('src')),anchor=node.closest('a');
   const img={id:'img-'+images.length,position:row,src,alt:clean(node.getAttribute('alt')),href:clean(anchor?.getAttribute('href')),width:parseInt(node.getAttribute('width')||node.style?.width||'0',10)||0,height:parseInt(node.getAttribute('height')||node.style?.height||'0',10)||0};
   images.push(img);occupied.add(row);return;
  }
  const block=blockTags.has(tag);if(block)next();
  for(const child of node.childNodes)walk(child);
  if(tag==='TD'||tag==='TH')add(' ');
  if(block)next();
 }
 walk(doc.body);
 return {body:rows.join('\n'),rows,images};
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
  const local=choices.filter(c=>c.kind!=='image'&&c.start<=im.position&&im.position<=c.end);
  if(candidate){
   const emails=s=>String(s||'').toLowerCase().match(/[\w.+-]+@[\w.-]+\.[a-z]{2,}/g)||[];
   const same=local.filter(c=>emails(c.preview).some(e=>emails(im.discoveryText).includes(e)));
   if(same.length===1){same[0].kind='hybrid';same[0].imageIds.push(im.id);}
   else choices.push(candidate);
  }else if(im.status==='examined'&&im.discoveryText&&local.length===1&&local[0].kind!=='image'){
   // Attach an inline logo only if the exact row has text within this choice.
   // The logo transcription is not inserted into Notes or interpreted here.
   if(clean(inv.rows[im.position])){local[0].kind='hybrid';local[0].imageIds.push(im.id);}
  }
 }
 return choices.sort((a,b)=>a.start-b.start||a.id.localeCompare(b.id));
}
const api={inventory,matchAttachment,observe,combine};if(typeof module==='object'&&module.exports)module.exports=api;else root.Step1AImageInventory=api;
})(typeof window!=='undefined'?window:globalThis);
