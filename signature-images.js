/* OCR discovery and selected-signature reconciliation. No remote image fetch. */
(function(root){
"use strict";
const same=(a,b)=>String(a||"").trim().toLowerCase()===String(b||"").trim().toLowerCase();
function attachmentForCid(item,src){
 if(!/^cid:/i.test(src))return null;
 const cid=String(src).replace(/^cid:/i,"").replace(/^<|>$/g,"").toLowerCase();
 const local=cid.split("@")[0];
 const inline=Array.from(item?.attachments||[]).filter(a=>a.isInline);
 const exact=inline.filter(a=>same(String(a.contentId||"").replace(/^<|>$/g,""),cid));
 if(exact.length===1)return exact[0];
 const named=inline.filter(a=>same(a.name,local));
 return named.length===1?named[0]:null;
}
async function imageBytes(item,image,api){
 if(/^cid:/i.test(image.src)){
  const att=attachmentForCid(item,image.src);
  return att?await api.attachmentImageDataUrl(item,att):"";
 }
 if(/^(?:https?:\/\/|data:image\/)/i.test(image.src))
  return api.sourceToDataUrl(image.src);
 return "";
}

function key(s){
 return String(s||"").toLowerCase().replace(/[^a-z0-9@]/g,"");
}
function phoneKey(s){
 const m=String(s||"").trim().match(/^(?:(?:p|t|tel|telephone|phone|office|business|o|b|mobile|cell|m|c|fax|f|dd|direct dial)\s*[:.]?\s*)?(\+?[\d(). -]{10,})(?:\s*(?:x|ext\.?|extension)\s*(\d+))?$/i);
 if(!m)return "";
 const digits=m[1].replace(/\D/g,"");
 if(digits.length<10||digits.length>15)return "";
 const label=String(s).match(/^\s*([a-z ]+)[:.\s]/i)?.[1]?.trim().toLowerCase()||"";
 const kind=/^(m|mobile|c|cell)$/.test(label)?"mobile":/^(f|fax)$/.test(label)?"fax":/^(dd|direct dial)$/.test(label)?"direct":"business";
 return kind+":"+digits.replace(/^1(?=\d{10}$)/,"")+":"+(m[2]||"");
}
function reconcile(text,ocr){
 const out=String(text||"").split("\n").filter(x=>x.trim());
 const keys=new Set(out.map(key)), phones=new Set(out.map(phoneKey).filter(Boolean));
 for(const line of String(ocr||"").split("\n")){
  const v=line.trim(),k=key(v),p=phoneKey(v);
  if(!k||keys.has(k)||(p&&phones.has(p)))continue;
  out.push(v);keys.add(k);if(p)phones.add(p);
 }
 return out.join("\n");
}
function contactGraphic(s){
 const phone=/(?:\+?\d[\d ().-]{8,}\d)/.test(s);
 const web=/(?:www\.|[\w.+-]+@[\w.-]+\.[a-z]{2,})/i.test(s);
 const address=/\b(?:P\.?\s*O\.?\s*Box\s+\d+|[A-Z]{2}\s+\d{5}(?:-\d{4})?)\b/i.test(s);
 return (phone&&web)||(phone&&address)||(web&&address);
}
async function discover(item,html,api){
 const doc=new root.DOMParser().parseFromString(html||"","text/html"), images=[],cache=new Map();
 const nodes=[...doc.body.querySelectorAll("img")];
 for(let i=0;i<nodes.length;i++){
  const node=nodes[i],src=String(node.getAttribute("src")||"").trim();
  const w=parseInt(node.getAttribute("width")||node.style.width||"0",10),h=parseInt(node.getAttribute("height")||node.style.height||"0",10);
  if(!/^(?:cid:|data:image\/)/i.test(src)||(w&&h&&w<=24&&h<=24))continue;
  const marker="SIGIMAGE"+i+"ENDMARKER";
  images.push({id:i,src,marker,node,text:"",status:"unread"});
  node.replaceWith(doc.createTextNode("\n"+marker+"\n"));
 }
 let worker;
 try{
  if(images.length){
   worker=await (await api.loadTesseract()).createWorker("eng");
   await worker.setParameters({tessedit_pageseg_mode:"6"});
   for(const im of images){
    if(!cache.has(im.src)){
     try{
      const bytes=await imageBytes(item,im,api);
      if(!bytes)throw Error("Image unavailable");
      const data=(await worker.recognize(bytes)).data;
      cache.set(im.src,{text:String(data.text||"").trim(),confidence:data.confidence,status:"examined"});
     }catch(e){cache.set(im.src,{text:"",status:"unread"});}
    }
    Object.assign(im,cache.get(im.src));
    im.contactGraphic=contactGraphic(im.text);
   }
  }
 }catch(e){console.warn("OCR unavailable",e)}
 finally{if(worker)try{await worker.terminate()}catch(e){}}
 return {marked:api.visibleSignatureTextFromNode(doc.body),images};
}
root.SignatureImages={discover,reconcile,contactGraphic,phoneKey,attachmentForCid};
})(window);
