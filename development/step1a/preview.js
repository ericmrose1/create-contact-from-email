/* Accepted Step 1A Outlook discovery. UI is provided by app.js. */
(function(root){
'use strict';
const $=id=>document.getElementById(id);
const timeout=(promise,ms,message)=>new Promise((resolve,reject)=>{const timer=setTimeout(()=>reject(new Error(message)),ms);Promise.resolve(promise).then(v=>{clearTimeout(timer);resolve(v)},e=>{clearTimeout(timer);reject(e)})});
function officeCall(invoke,ms=20000){return timeout(new Promise((resolve,reject)=>{try{invoke(r=>r.status===Office.AsyncResultStatus.Succeeded?resolve(r.value):reject(new Error(r.error?.message||'Outlook did not return the requested content.')))}catch(e){reject(e)}}),ms,'Outlook did not return content in time.');}
async function getBody(item,type){return String(await officeCall(cb=>item.body.getAsync(type,cb))||'');}
let library;
function loadOCR(){
 if(root.Tesseract)return Promise.resolve(root.Tesseract);
 if(!library)library=timeout(new Promise((resolve,reject)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';s.onload=()=>root.Tesseract?resolve(root.Tesseract):reject(new Error('OCR library unavailable'));s.onerror=()=>reject(new Error('OCR library could not load'));document.head.append(s)}),25000,'OCR library load timed out').catch(e=>{library=null;throw e});
 return library;
}
async function imageData(item,att,im){
 if(!att)return im.src;
 if(typeof item.getAttachmentContentAsync!=='function')throw new Error('Inline attachment retrieval is unavailable in this Outlook client.');
 const value=await officeCall(cb=>item.getAttachmentContentAsync(att.id,cb));
 const raw=String(value?.content||'').replace(/\s+/g,'');
 if(/^data:image\/(?:png|jpe?g|gif|bmp|webp);base64,/i.test(raw))return raw;
 if(!raw||!(/base64/i.test(String(value?.format||''))||/^[A-Za-z0-9+/=]+$/.test(raw)))throw new Error('Image attachment did not return base64 content.');
 const ext=String(att.name||im.src).match(/\.(png|jpe?g|gif|bmp|webp)(?:@|$)/i)?.[1]?.toLowerCase();
 const mime=ext==='jpg'||ext==='jpeg'?'jpeg':ext||'png';return 'data:image/'+mime+';base64,'+raw;
}
async function enlarge(data){
 return timeout(new Promise(resolve=>{const img=new Image();img.onerror=()=>resolve(data);img.onload=()=>{try{const w=img.naturalWidth,h=img.naturalHeight,scale=Math.min(3,Math.max(1,1000/w),2000/Math.max(w,h));if(!w||!h||scale<=1.05){resolve(data);return;}const c=document.createElement('canvas');c.width=Math.round(w*scale);c.height=Math.round(h*scale);const ctx=c.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,c.width,c.height);ctx.imageSmoothingQuality='high';ctx.drawImage(img,0,0,c.width,c.height);resolve(c.toDataURL('image/png'));}catch(_){resolve(data)}};img.src=data}),12000,'Image decoding timed out').catch(()=>data);
}
function contextAt(rows,position,initial){
 let label=String(initial||'');
 for(let i=0;i<=position;i++){const m=String(rows[i]||'').trim().match(/^From:\s*(.+)$/i);if(m)label=m[1];}
 return label;
}
async function discoverItem(item,own,onProgress){
 const A=root.Step1AImageInventory,D=root.Step1ADiscovery;
 if(!A||!D)throw new Error('Discovery components did not load.');
 const [html,plain]=await Promise.all([getBody(item,Office.CoercionType.Html).catch(()=>''),getBody(item,Office.CoercionType.Text).catch(()=>'')]);
 if(!html.trim()&&!plain.trim())throw new Error('Outlook did not return the email body.');
 let usedHtml=!!html.trim();
 let inv=usedHtml?A.inventory(html):A.plainInventory(plain);
 if(!inv.body.trim()&&!inv.images.length&&plain.trim()){inv=A.plainInventory(plain);usedHtml=false;}
 let worker=null,workerPromise=null,attempted=0,workerFailed=false;
 const attachments=Array.from(item.attachments||[]);
 inv=A.addUnplacedInline(inv,attachments);
 const recognizer=async(att,im)=>{
  onProgress('Examining embedded image '+(++attempted)+' of '+inv.images.length+'…');
  const bytes=await imageData(item,att,im);
  if(workerFailed)throw new Error('OCR engine unavailable');
  if(!workerPromise)workerPromise=loadOCR().then(T=>timeout(T.createWorker('eng'),45000,'OCR initialization timed out')).then(async w=>{worker=w;await timeout(w.setParameters({tessedit_pageseg_mode:'6'}),10000,'OCR setup timed out');return w}).catch(e=>{workerFailed=true;throw e});
  const w=await workerPromise;
  const scaled=await enlarge(bytes);let result;
  try{result=await timeout(w.recognize(scaled),35000,'OCR timed out');}catch(e){workerFailed=true;throw e;}
  const data=result?.data||{};let text=String(data.text||'');
  if(!D.evidence(text).phone&&!D.evidence(text).email||Number(data.confidence)<65){
   try{await timeout(w.setParameters({tessedit_pageseg_mode:'11'}),10000,'OCR setup timed out');const second=(await timeout(w.recognize(bytes),35000,'OCR timed out'))?.data||{};const score=v=>Object.values(D.evidence(v.text||'')).filter(Boolean).length; if(score(second)>score(data)||score(second)===score(data)&&Number(second.confidence)>Number(data.confidence))text=String(second.text||'');}
   catch(_){/* retain the successful first transcription */}
   finally{try{await timeout(w.setParameters({tessedit_pageseg_mode:'6'}),10000,'OCR setup timed out')}catch(_){workerFailed=true;}}
  }
  let imageFingerprint='';
  try{
   if(root.crypto?.subtle&&typeof root.atob==='function'){
    const encoded=bytes.slice(bytes.indexOf(',')+1).replace(/\s+/g,'');
    const raw=root.atob(encoded),data=Uint8Array.from(raw,ch=>ch.charCodeAt(0));
    const digest=await root.crypto.subtle.digest('SHA-256',data);
    imageFingerprint=Array.from(new Uint8Array(digest),x=>x.toString(16).padStart(2,'0')).join('');
   }
  }catch(_){/* retain conservative same-attachment comparison */}
  return {text,imageFingerprint};
 };
 let observations=[];try{observations=await A.observe(inv,attachments,recognizer);}finally{if(worker)try{await timeout(worker.terminate(),10000,'OCR shutdown timed out')}catch(_){};}
 const htmlOrPlainChoices=A.combine(inv,observations,D,own);
 const occurrences=(usedHtml&&plain.trim()?A.reconcileRepresentations(inv,htmlOrPlainChoices,plain,D,own):htmlOrPlainChoices).map(c=>({...c,context:c.alignmentUncertain?'':c.kind==='image'||c.kind==='possible-image'?contextAt(c.sourceRows||inv.rows,c.start,item.from?.displayName||''):''}));
 const choices=A.distinctChoices(inv,occurrences,observations,attachments);
 return {choices,occurrences,images:observations,rows:inv.rows,bodySource:usedHtml?(plain.trim()?'HTML and text':'HTML'):'plain text'};
}

// Step 1B: process only the images of the selected physical occurrence.
// Detailed capture is independent of the Step 1A inventory and reconciliation.
async function detailImage(data){
 return timeout(new Promise(resolve=>{const img=new Image();img.onerror=()=>resolve(data);img.onload=()=>{try{
  const w=img.naturalWidth,h=img.naturalHeight;
  if(!w||!h){resolve(data);return;}
  const scale=Math.max(1,Math.min(4,2400/Math.max(w,h)));
  const c=document.createElement('canvas');c.width=Math.round(w*scale);c.height=Math.round(h*scale);
  const ctx=c.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,c.width,c.height);ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality='high';ctx.drawImage(img,0,0,c.width,c.height);
  resolve(c.toDataURL('image/png'));
 }catch(_){resolve(data)}};img.src=data}),12000,'Image decoding timed out').catch(()=>data);
}
function chooseDetail(reads,preliminary=''){
 const D=root.Step1ADiscovery;
 const clean=t=>String(t||'').replace(/\r\n?/g,'\n').trim();
 const key=t=>clean(t).replace(/\s+/g,' ').toLowerCase();
 const evidence=t=>D.evidence(t);
 const emailSet=t=>new Set((t.match(/[\w.+-]+@[\w.-]+\.[a-z]{2,}/gi)||[]).map(x=>x.toLowerCase()));
 const contactScore=t=>{const e=evidence(t);return (e.email?100:0)+(e.phone?60:0)+(e.web?18:0)+(e.postal?12:0)};
 const lines=t=>clean(t).split('\n').map(x=>x.trim()).filter(x=>/[\p{L}\p{N}]/u.test(x));
 const candidates=reads.filter(x=>clean(x.text)).map(x=>({...x,text:clean(x.text)}));
 if(!candidates.length)return {text:clean(preliminary),status:'fallback',issues:['Detailed OCR did not return readable text; preliminary transcription retained.']};
 // Prefer a complete full-frame transcription; do not splice conflicting
 // alternatives into the signature or silently discard contact evidence.
 const baseline=clean(preliminary);
 const score=x=>contactScore(x.text)+Math.min(lines(x.text).length,18)*2+Math.min(100,Number(x.confidence)||0)*0.35+(x.mode===6?4:0);
 candidates.sort((a,b)=>score(b)-score(a));
 const best=candidates[0],issues=[];
 const prior=evidence(baseline),now=evidence(best.text);
 if((prior.email&&!now.email)||(prior.phone&&!now.phone)){
  return {text:baseline,status:'fallback',issues:['Detailed OCR lost contact information present in the preliminary transcription; review the original image.']};
 }
 const a=emailSet(best.text);
 for(const other of [...candidates.slice(1),{text:baseline}]){
  const b=emailSet(other.text);
  if(a.size&&b.size&&[...a].some(x=>!b.has(x))&&[...b].some(x=>!a.has(x))){
   issues.push('OCR readings disagree on the email address; verify it against the image.');break;
  }
 }
 const digits=t=>(t.match(/(?:\+?\d[\d(). -]{7,}\d)/g)||[]).map(x=>x.replace(/\D/g,'')).filter(x=>x.length>=10&&x.length<=15);
 const phones=digits(best.text);
 for(const other of [...candidates.slice(1),{text:baseline}]){
  const p=digits(other.text);
  if(p.length&&phones.length&&p.some(x=>!phones.includes(x))&&phones.some(x=>!p.includes(x))){
   issues.push('OCR readings disagree on a phone number; verify it against the image.');break;
  }
 }
 if(Number(best.confidence)<80)issues.push('Some characters may be uncertain; review the original image.');
 const fullLines=new Set(lines(best.text).map(key));
 const alternatives=[...new Set(candidates.flatMap(x=>lines(x.text)).filter(t=>!fullLines.has(key(t))))];
 if(alternatives.length)issues.push('Alternate OCR reading(s) differ from the selected transcription; review the original image.');
 return {text:best.text,status:'detailed',issues,alternatives,confidence:Number(best.confidence)||0};
}
async function captureSelected(item,images,onProgress=()=>{}){
 if(!images.length)return [];
 const A=root.Step1AImageInventory;
 const attachments=Array.from(item.attachments||[]);
 let worker=null,unusable=false;
 const results=[];
 try{
  for(let i=0;i<images.length;i++){
   const im=images[i];let data='';
   onProgress('Reading selected signature image '+(i+1)+' of '+images.length+'…');
   try{
    const att=A.matchAttachment(im,attachments);
    if(!att&&!/^data:image\/(?:png|jpe?g|gif|webp|bmp);base64,/i.test(im.src||''))throw new Error('Original inline image unavailable.');
    data=await imageData(item,att,im);
    if(unusable)throw new Error('OCR engine unavailable.');
    if(!worker){const T=await loadOCR();worker=await timeout(T.createWorker('eng'),45000,'Detailed OCR initialization timed out.');}
    const scaled=await detailImage(data),reads=[];
    for(const mode of [6,11]){
     try{
      await timeout(worker.setParameters({tessedit_pageseg_mode:String(mode)}),10000,'OCR setup timed out.');
      const res=await timeout(worker.recognize(scaled),35000,'Detailed OCR timed out.');
      reads.push({mode,text:res?.data?.text||'',confidence:res?.data?.confidence});
     }catch(_){unusable=true;break;}
    }
    results.push({...im,...chooseDetail(reads,im.discoveryText),originalData:data});
   }catch(_){
    results.push({...im,text:String(im.discoveryText||''),status:'fallback',issues:['Original image could not be processed in detail; preliminary transcription retained.'],originalData:data});
   }
  }
 }finally{if(worker)try{await timeout(worker.terminate(),10000,'OCR shutdown timed out.')}catch(_){}}
 return results;
}

root.Step1AOutlook={discoverItem,captureSelected};
})(window);
