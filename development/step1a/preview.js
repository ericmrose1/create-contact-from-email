/* Read-only Step 1A preview. The v4.0.6 contact workflow is not called here. */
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
 return {choices,images:observations,bodySource:html.trim()?'HTML':'plain text'};
}
function mount(){
 if($('step1a-launch')||!$('status'))return;
 const style=document.createElement('style');style.textContent='body[data-step1a-preview="on"] #candidateSection,body[data-step1a-preview="on"] #reviewSection,body[data-step1a-preview="on"] #authSetup,body[data-step1a-preview="on"] #status,body[data-step1a-preview="on"] #step1a-launch{display:none!important}.step1a-label{font-weight:600}.step1a-preview pre{white-space:pre-wrap;overflow-wrap:anywhere;max-height:130px;overflow:auto;font:inherit;font-size:11px;margin:6px 0}.step1a-preview .candidate{margin:8px 0}';document.head.append(style);
 const launch=document.createElement('button');launch.id='step1a-launch';launch.className='btn';launch.type='button';launch.textContent='Test Step 1A — discovery only';$('status').insertAdjacentElement('afterend',launch);
 const panel=document.createElement('section');panel.id='step1a-preview';panel.className='step1a-preview';panel.hidden=true;
 panel.innerHTML='<h2>Step 1A — signature discovery test</h2><div class="muted">Read-only preview. Select one signature to test the list. No contact fields will be parsed, and nothing will be saved to Outlook.</div><div class="toolbar"><button type="button" class="btn" id="step1a-return">Return to v4.0.6</button><button type="button" class="btn" id="step1a-rescan">Scan again</button></div><div id="step1a-status" class="status" role="status"></div><div id="step1a-choices"></div><div id="step1a-selected" class="muted"></div>';
 launch.insertAdjacentElement('afterend',panel);let active=false,generation=0,busy=false;
 async function scan(){
  if(busy)return;busy=true;const mine=++generation;const item=Office.context.mailbox.item;const status=$('step1a-status');const host=$('step1a-choices');host.replaceChildren();$('step1a-selected').textContent='';$('step1a-rescan').disabled=true;launch.disabled=true;
  const update=v=>{if(active&&mine===generation)status.textContent=v;};update('Reading the full email chain…');
  try{
   if(!item||!item.body)throw new Error('Open an email message first.');
   const profile=Office.context.mailbox.userProfile||{};const own={ownEmail:profile.emailAddress||'',ownName:profile.displayName||''};
   const result=await discoverItem(item,own,update);
   if(!active||mine!==generation)return;
   const current=Office.context.mailbox.item;if(item.itemId&&current?.itemId&&item.itemId!==current.itemId){update('The open email changed. Scan again.');return;}
   const unread=result.images.filter(x=>x.status==='unavailable'||x.status==='unread').length;
   update('Found '+result.choices.length+' possible signature occurrence(s). '+result.images.length+' inline image(s) examined or inventoried.'+(unread?' '+unread+' image(s) could not be read; some signatures may be missing.':'')+(result.bodySource==='plain text'?' Outlook supplied only plain text; image positions are unavailable.':''));
   root.Step1ADiscovery.renderChoices(document,host,result.choices,c=>{$('step1a-selected').textContent=c?'Selected: '+c.label+' — Step 1A test only.':'';});
   Array.from(host.children).forEach((card,i)=>{const c=result.choices[i];card.className='candidate';const note=document.createElement('div');note.className='muted';note.textContent=({'text':'Text','image':'Image only','hybrid':'Text + image','possible-image':'Possible image — unreadable'})[c.kind]||c.kind;if(c.context)note.textContent+=' | Message context: '+c.context;card.insertBefore(note,card.querySelector('pre'));});
  }catch(e){update('Discovery test could not finish: '+(e.message||String(e)));}
  finally{busy=false;$('step1a-rescan').disabled=false;launch.disabled=false;}
 }
 launch.onclick=()=>{if(busy)return;active=true;panel.hidden=false;document.body.dataset.step1aPreview='on';scan();};
 $('step1a-return').onclick=()=>{active=false;generation++;panel.hidden=true;delete document.body.dataset.step1aPreview;};
 $('step1a-rescan').onclick=scan;
}
root.Step1APreview={discoverItem,mount};
if(root.Office)Office.onReady(info=>{if(info.host===Office.HostType.Outlook)mount()});
})(window);
