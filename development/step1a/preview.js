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
 let inv=html.trim()?A.inventory(html):{body:plain,rows:plain.replace(/\r\n?/g,'\n').split('\n'),images:[]};
 if(!inv.body.trim()&&!inv.images.length&&plain.trim())inv={body:plain,rows:plain.replace(/\r\n?/g,'\n').split('\n'),images:[]};
 let worker=null,workerPromise=null,attempted=0,workerFailed=false;
 const attachments=Array.from(item.attachments||[]);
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
  return text;
 };
 let observations=[];try{observations=await A.observe(inv,attachments,recognizer);}finally{if(worker)try{await timeout(worker.terminate(),10000,'OCR shutdown timed out')}catch(_){};}
 const choices=A.combine(inv,observations,D,own).map(c=>({...c,context:c.kind==='image'||c.kind==='possible-image'?contextAt(inv.rows,c.start,item.from?.displayName||''):''}));
 return {choices,images:observations,rows:inv.rows,bodySource:html.trim()?'HTML':'plain text'};
}
root.Step1AOutlook={discoverItem};
})(window);
