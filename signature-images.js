/* OCR discovery and selected-signature reconciliation. No remote image fetch. */
(function(root){
"use strict";
const same=(a,b)=>String(a||"").trim().toLowerCase()===String(b||"").trim().toLowerCase();
function attachmentForCid(item,src){
 if(!/^cid:/i.test(src))return null;
 let cid=String(src).replace(/^cid:/i,"").replace(/^<|>$/g,"").toLowerCase();try{cid=decodeURIComponent(cid)}catch(_){}
 const local=cid.split("@")[0];
 const inline=Array.from(item?.attachments||[]).filter(a=>a.isInline!==false);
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
 if(/^data:image\//i.test(image.src))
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
async function preprocess(bytes){
 return new Promise(resolve=>{
  const im=new root.Image();
  im.onerror=()=>resolve(bytes);
  im.onload=()=>{
   try{
    const w=im.naturalWidth,h=im.naturalHeight;
    const scale=Math.min(4,Math.max(1,1200/w),2400/Math.max(w,h));
    const canvas=root.document.createElement("canvas");
    canvas.width=Math.max(1,Math.round(w*scale));canvas.height=Math.max(1,Math.round(h*scale));
    const ctx=canvas.getContext("2d");ctx.fillStyle="#fff";ctx.fillRect(0,0,canvas.width,canvas.height);
    ctx.imageSmoothingQuality="high";ctx.drawImage(im,0,0,canvas.width,canvas.height);
    const pixels=ctx.getImageData(0,0,canvas.width,canvas.height);
    for(let i=0;i<pixels.data.length;i+=4){const g=Math.round(.299*pixels.data[i]+.587*pixels.data[i+1]+.114*pixels.data[i+2]);const v=Math.max(0,Math.min(255,(g-128)*1.35+128));pixels.data[i]=pixels.data[i+1]=pixels.data[i+2]=v;}
    ctx.putImageData(pixels,0,0);resolve(canvas.toDataURL("image/png"));
   }catch(_){resolve(bytes)}
  };im.src=bytes;
 });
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
 const skipped=[];let engineError="";
 for(let i=0;i<nodes.length;i++){
  const node=nodes[i],src=String(node.getAttribute("src")||"").trim();
  const w=parseInt(node.getAttribute("width")||node.style.width||"0",10),h=parseInt(node.getAttribute("height")||node.style.height||"0",10);
  if(!/^(?:cid:|data:image\/)/i.test(src)||(w&&h&&w<=24&&h<=24)){skipped.push({id:i,source:src.split(":")[0],width:w,height:h,reason:w&&h&&w<=24&&h<=24?"tiny image":"unsupported source"});continue;}
  const marker="SIGIMAGE"+i+"ENDMARKER";
  images.push({id:i,src,marker,node,text:"",status:"unread",width:w,height:h});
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
      if(!bytes)throw Error(/^cid:/i.test(im.src)&&!attachmentForCid(item,im.src)?"No matching inline attachment":"Attachment content unavailable");
      let data=(await worker.recognize(await preprocess(bytes))).data;
      if(!contactGraphic(data.text||"")||data.confidence<75){
       await worker.setParameters({tessedit_pageseg_mode:"11"});
       try{const alt=(await worker.recognize(bytes)).data;if((contactGraphic(alt.text||"")&&!contactGraphic(data.text||""))||(contactGraphic(alt.text||"")===contactGraphic(data.text||"")&&alt.confidence>data.confidence))data=alt;}
       finally{await worker.setParameters({tessedit_pageseg_mode:"6"});}
      }
      cache.set(im.src,{text:String(data.text||"").trim(),confidence:data.confidence,status:"examined",retrieved:true});
     }catch(e){cache.set(im.src,{text:"",status:"unread",error:String(e?.message||e)});}
    }
    Object.assign(im,cache.get(im.src));
    im.contactGraphic=contactGraphic(im.text);
   }
  }
 }catch(e){engineError=String(e?.message||e);console.warn("OCR unavailable",e)}
 finally{if(worker)try{await worker.terminate()}catch(e){}}
 return {marked:api.visibleSignatureTextFromNode(doc.body),images,skipped,engineError,nodeCount:nodes.length};
}
function conflicts(text){
 const groups=new Map();
 for(const line of String(text||"").split("\n")){
  const p=phoneKey(line);if(!p)continue;
  const kind=p.split(":")[0];if(!groups.has(kind))groups.set(kind,new Map());groups.get(kind).set(p,line);
 }
 const warnings=[];
 for(const [kind,values] of groups)if(values.size>1)warnings.push("Multiple "+kind+" phone values: "+[...values.values()].join(" / "));
 const emails=[...new Set((String(text||"").match(/[\w.+-]+@[\w.-]+\.[a-z]{2,}/gi)||[]).map(x=>x.toLowerCase()))];
 if(emails.length>1)warnings.push("Multiple email addresses: "+emails.join(" / "));
 return warnings;
}
root.SignatureImages={discover,reconcile,contactGraphic,phoneKey,attachmentForCid,conflicts};
})(window);
