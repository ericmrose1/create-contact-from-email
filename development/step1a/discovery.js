/* Step 1A development experiment: discover choices, never assign Outlook fields. */
(function(root){
  'use strict';
  const clean = value => String(value || '').replace(/[\u00ad\u200b-\u200d\ufeff]/g,'').replace(/\u00a0/g,' ').trim();
  const visible = value => clean(value).replace(/^\[Application\b[^\]]*description automatically generated[^\]]*\]\s*/i,'').replace(/<\s*(?:https?:\/\/|mailto:|tel:)[^>]*>/gi,'').trim();
  const emailRx = /[\w.!#$%&'*+/=?^`{|}~-]+@[\w-]+(?:\.[\w-]+)+/i;
  function evidence(value){
    const t=visible(value), withoutEmail=t.replace(new RegExp(emailRx.source,'gi'),' ');
    const web=/(?:https?:\/\/|www\.)\S+|\b[\w-]+(?:\.[\w-]+)*\.[a-z]{2,}(?:\/\S*)?(?=\s|$|[|,;)])/i.test(withoutEmail);
    const withoutWeb=withoutEmail.replace(/https?:\/\/\S+/gi,' ');
    const phone=(withoutWeb.match(/(?:\+?\d[\d().\s-]{7,}\d)/g)||[]).some(x=>{const n=x.replace(/\D/g,'').length;return n>=10&&n<=15});
    const postal=/\b(?:[A-Z]{2}\s+\d{5}(?:-\d{4})?|[A-Z]\d[A-Z]\s*\d[A-Z]\d|[A-Z]{1,2}\d[A-Z\d]?\s+\d[A-Z]{2})\b/i.test(t);
    return {email:emailRx.test(t),web,phone,postal};
  }
  const count = e=>Object.values(e).filter(Boolean).length;
  const header = s=>/^(?:(?:From|Sent|To|Cc|Bcc|Subject|Date):\s|On .{1,200}wrote:)/i.test(s);
  const boundary = s=>header(s)||/^(?:CONFIDENTIALITY NOTICE|DISCLAIMER|CAUTION:|EXTERNAL\b|[-_]{5,}|Please consider the environment)/i.test(s);
  const closing = s=>/^[?•*\s]*(?:thanks|thank you|kind regards|best regards|regards|sincerely|best)[!,.\s]*$/i.test(s);
  const decoration = s=>!s||/^[?\s_=*\-•|]+$/.test(s)||/^\[cid:[^\]]+\]$/i.test(s)||/^<[^<>]+\.(?:png|jpe?g|gif|pdf)>$/i.test(s)||/^\[Application\b.*description automatically generated.*\]/i.test(s);
  function prose(s){
    if(boundary(s)||closing(s))return true;
    const t=s.replace(/https?:\/\/\S+/gi,'');
    const words=t.trim().split(/\s+/).length;
    const e=evidence(s);
    if(/^(?:hi|hello|dear|good morning|good afternoon)\b/i.test(t))return true;
    if(e.postal&&!/\b(?:I|we|you|he|she|they)\b/i.test(t)&&words<=30)return false;
    return t.length>155||words>16||(!count(e)&&words>3&&/[!?]$/.test(t))||(!count(e)&&words>5&&/\.$/.test(t));
  }
  function textChoices(body,{ownEmail='',ownName=''}={}){
    const rows=String(body||'').replace(/\r\n?/g,'\n').split('\n'), out=[];
    let run=[];
    const flush=()=>{
      if(!run.length)return;
      const first=run.findIndex(r=>count(evidence(r.text))>0);
      if(first>=0&&run.length>1){
        const block=run.slice();
        const text=block.map(x=>x.text).join('\n');
        const own=ownEmail&&text.toLowerCase().includes(ownEmail.toLowerCase())||ownName&&block.some(x=>x.text.toLowerCase()===ownName.toLowerCase());
        const hasLabel=block.some(x=>!count(evidence(x.text))&&/\p{L}/u.test(x.text));
        if(!own&&hasLabel)out.push({id:'text:'+block[0].i,kind:'text',start:block[0].i,end:block.at(-1).i,preview:text,label:block[0].text,review:true});
      }
      run=[];
    };
    rows.forEach((raw,i)=>{
      const t=visible(raw);if(decoration(t))return;
      if(prose(t)){flush();return;}
      run.push({text:t,i});
    });flush();return out;
  }
  function imageChoice(image,{ownEmail='',ownName=''}={}){
    const text=String(image.discoveryText||'').trim(), cues=evidence(text);
    const own=ownEmail&&text.toLowerCase().includes(ownEmail.toLowerCase())||ownName&&text.split(/\r?\n/).some(x=>clean(x).toLowerCase()===ownName.toLowerCase());
    if(own)return null;
    // Require independent contact evidence; no sender-name or company vocabulary.
    if(count(cues)<2&&!((cues.phone||cues.email)&&text.split(/\r?\n/).filter(x=>clean(x)).length>=2))return null;
    return {id:'image:'+image.id,kind:'image',start:image.position,end:image.position,imageIds:[image.id],preview:text,label:clean(text.split(/\r?\n/).find(x=>clean(x))||'Image signature'),review:true};
  }
  function discover({body='',images=[],ownEmail='',ownName=''}={}){
    // Initial experiment: no automatic merge of uncertain text/image associations.
    // Each physical image occurrence has a unique ID, even if its bytes repeat.
    const own={ownEmail,ownName};
    const choices=textChoices(body,own).concat(images.map(im=>imageChoice(im,own)).filter(Boolean));
    return choices.sort((a,b)=>a.start-b.start||a.id.localeCompare(b.id));
  }
  function renderChoices(doc,host,choices,onSelected){
    host.replaceChildren();
    for(const candidate of choices){
      const card=doc.createElement('div'), label=doc.createElement('label'), cb=doc.createElement('input'), preview=doc.createElement('pre');
      cb.type='checkbox';cb.dataset.candidate=candidate.id;
      cb.addEventListener('change',()=>{if(cb.checked)for(const other of host.querySelectorAll('input[type=checkbox]'))if(other!==cb)other.checked=false;onSelected(cb.checked?candidate:null)});
      label.append(cb,doc.createTextNode(' '+candidate.label));preview.textContent=candidate.preview;card.append(label,preview);host.append(card);
    }
  }
  const api={evidence,textChoices,imageChoice,discover,renderChoices};
  if(typeof module==='object'&&module.exports)module.exports=api;else root.Step1ADiscovery=api;
})(typeof window!=='undefined'?window:globalThis);
