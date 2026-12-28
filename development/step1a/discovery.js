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
  const boundary = s=>header(s)||/^(?:CONFIDENTIALITY NOTICE|DISCLAIMER|CAUTION:|\[?EXTERNAL\b|[-_]{5,}|Please consider the environment|If you are not the intended recipient\b|This (?:email|e-mail|message) (?:and its attachments )?(?:is|may be) confidential\b)/i.test(s);
  const closing = s=>/^[?•*\s]*(?:thanks|thank you|kind regards|best regards|regards|sincerely|respectfully|cheers|best)[!,.\s]*$/i.test(s.replace(/\s+/g,' '));
  const decoration = s=>!s||/^[?\s_=*\-•|]+$/.test(s)||/^\[cid:[^\]]+\]$/i.test(s)||/^<[^<>]+\.(?:png|jpe?g|gif|pdf)>$/i.test(s)||/^\[Application\b.*description automatically generated.*\]/i.test(s);
  // Layout clues are not a dictionary of possible names, companies or titles.
  const lineKey=s=>visible(s).replace(/\s+/g,' ').toLowerCase();
  const labelText=s=>/\p{L}/u.test(s)&&!/^\s*(?:\d+\s*[:.)]?\s*|[=*_\-•|]+\s*[\p{L}]?\s*[=*_\-•|]+)$/u.test(s);
  function compactCaption(s){
    const words=s.match(/\p{L}[\p{L}'’\-]*/gu)||[];
    return words.length>=2&&words.length<=10&&words.filter(w=>/^\p{Lu}/u.test(w)).length>=Math.ceil(words.length*0.75)&&!/[\d@]/.test(s);
  }
  function prose(s){
    if(boundary(s)||closing(s))return true;
    // A short conversational thank-you ending in punctuation is still
    // correspondence, even if it has too few words for the prose heuristic.
    if(/^(?:thanks|thank you)\s+(?:for|again|so much|very much)\b.*[.!?]$/i.test(s)&&!count(evidence(s)))return true;
    const t=s.replace(/https?:\/\/\S+/gi,'');
    const words=t.trim().split(/\s+/).length;
    const e=evidence(s), contact=e.email||e.phone||e.web;
    if(/^(?:hi|hello|dear|good morning|good afternoon)\b/i.test(t))return true;
    if(!contact&&(/(?:[$€£]\s*\d|\b\d{1,2}:\d{2}\s*(?:am|pm)\b|\b\d{1,2}\/\d{1,2}\s+(?:at|and|between)\b)/i.test(t)||(/:\s*$/.test(t)&&words>=2)))return true;
    if(e.postal&&!/\b(?:I|we|you|he|she|they)\b/i.test(t)&&words<=30)return false;
    // Short formatted captions can be part of a signature; punctuation alone
    // is not sufficient to sever the preceding text from its contact details.
    if(!contact&&compactCaption(t))return false;
    return t.length>155||words>16||(!count(e)&&words>3&&/[!?]$/.test(t))||(!count(e)&&words>5&&/[.…]$/.test(t));
  }
  // Three-line contact cards are identified by their layout and explicit
  // phone/email, not by a dictionary of occupations, companies or names.
  function referralSpans(rows){
    const spans=[];
    const shortLabel=s=>s.length<=90&&labelText(s)&&!count(evidence(s))&&!prose(s);
    const compact=rows.map((raw,i)=>({text:visible(raw),i})).filter(x=>!decoration(x.text));
    for(let j=0;j+2<compact.length;j++){
      const [a,b,c]=compact.slice(j,j+3), e=evidence(b.text);
      if(!shortLabel(a.text)||!e.phone||e.email||!/^.{1,70}:\s*\+?\(?\d/.test(b.text)||!/^\S+@\S+\.[a-z]{2,}$/i.test(c.text)||b.i-a.i>4||c.i-b.i>4)continue;
      const caption=b.text.slice(0,b.text.indexOf(':')).trim();
      if(!caption||!labelText(caption)||/^(?:phone|telephone|tel|office|mobile|fax|direct|cell|p|m|t|o|f|d|c)$/i.test(caption))continue;
      spans.push({id:'referral:'+a.i,kind:'text',start:a.i,end:c.i,label:caption,preview:[a.text,b.text,c.text].join('\n'),review:true});j+=2;
    }return spans;
  }
  const addressHeading=s=>/^(?:(?:business|office|shop|mailing|postal|shipping|physical|billing|registered|street)\s+)?address\s*:\s*$/i.test(s);
  const socialHeading=s=>/^(?:follow\s+us(?:\s+on)?|connect\s+with\s+us(?:\s+on)?|social\s+media)\s*:\s*$/i.test(s);
  const socialList=s=>/(?:instagram|linkedin|facebook|vimeo|youtube|twitter|pinterest)/i.test(s)&&s.split(/\s*[|•·]\s*/).length>1;
  function textChoices(body,{ownEmail='',ownName=''}={}){
    const rows=String(body||'').replace(/\r\n?/g,'\n').split('\n'), out=[];
    let run=[];
    const referrals=referralSpans(rows);
    const ownBlock=text=>ownEmail&&text.toLowerCase().includes(ownEmail.toLowerCase())||ownName&&text.split('\n').some(x=>lineKey(x)===lineKey(ownName));
    const referralRows=new Set(referrals.flatMap(c=>Array.from({length:c.end-c.start+1},(_,i)=>c.start+i)));
    out.push(...referrals.filter(c=>!ownBlock(c.preview)));
    const emit=block=>{
      if(!block.length)return;
      const first=block.findIndex(r=>count(evidence(r.text))>0);
      if(first<0)return;
      // Conversational prose at the opening of a run may be short and
      // unpunctuated. A blank separation plus personal-pronoun prose before
      // an independently contact-bearing block is boundary evidence.
      while(block.length>=3&&block[1].i-block[0].i>1){
        const v=block[0].text;
        if(count(evidence(v))||compactCaption(v)||v.split(/\s+/).length<5||
           !/\b(?:I|we|you|me|us|my|our|your|they|them)\b/i.test(v))break;
        block=block.slice(1);
      }
      // A separated one-word valediction followed by a full printed name
      // is correspondence, not the first line of the contact card.
      // Keep wrapped given/surname rows and unrelated text intact.
      if(block.length>=3&&/^\p{L}[\p{L}'’\-]*$/u.test(block[0].text)&&
        block[1].i-block[0].i>1){
        const first=lineKey(block[0].text);
        const next=lineKey(block[1].text);
        const previous=rows.slice(0,block[0].i).map(visible).filter(x=>!decoration(x)).at(-1)||'';
        const fullName=/^\p{L}[\p{L}'’.\-]*(?:\s+\p{L}[\p{L}'’.\-]*){1,4}$/u.test(block[1].text);
        if(next.startsWith(first+' ')||(closing(previous)&&fullName))block=block.slice(1);
      }
      const text=block.map(x=>x.text).join('\n');
      const own=ownBlock(text);
      const all=evidence(text);
      const preceding=rows.slice(Math.max(0,block[0].i-6),block[0].i).join(' ');
      // An explicitly introduced payment destination or web-form field is not a signature.
      if(!all.phone&&!all.email&&all.postal&&/\b(?:check|cheque|payment|deposit)\b.{0,150}\b(?:address|mailed|mail|overnight)\b/i.test(preceding))return;
      if(!all.phone&&!all.email&&block.some(x=>/^page\s+url$/i.test(x.text)))return;
      // An address supplied as a labeled body paragraph is not necessarily
      // a signature. Exclude standalone address-only responses under an
      // address heading; explicit signature containers are handled separately.
      const prior=rows.slice(0,block[0].i).map(visible).filter(x=>!decoration(x)).at(-1)||'';
      if(!all.phone&&!all.email&&!all.web&&all.postal&&addressHeading(prior))return;
      const hasLabel=block.some(x=>!count(evidence(x.text))&&labelText(x.text));
      const oneLine=block.length===1&&evidence(text).email&&evidence(text).phone&&/\p{L}/u.test(text);
      if(own||(!oneLine&&(block.length<2||!hasLabel)))return;
      const labelAt=block.findIndex(x=>!count(evidence(x.text))&&labelText(x.text));
      let label=block[labelAt<0?0:labelAt].text;
      // Outlook text can wrap the two words of a name onto separate rows.
      // This is a display label only; preserve every source row in preview.
      if(labelAt>=0&&/^\p{Lu}[\p{L}'’\-]+$/u.test(label)&&/^\p{Lu}[\p{L}'’\-]+$/u.test(block[labelAt+1]?.text||''))label+=' '+block[labelAt+1].text;
      out.push({id:'text:'+block[0].i,kind:'text',start:block[0].i,end:block.at(-1).i,preview:text,label,review:true});
    };
    const flush=()=>{
      if(!run.length)return;
      // Repeated, complete, visually identical signatures remain distinct even
      // without a mail header between them. Require a repeated opening line
      // and independent contact evidence on both sides; no name comparison.
      let start=0;
      for(let j=1;j<run.length;j++){
        if(lineKey(run[j].text)!==lineKey(run[start].text)||count(evidence(run[j].text)))continue;
        if(run.slice(start,j).some(x=>{const e=evidence(x.text);return e.phone||e.email})&&run.slice(j+1).some(x=>{const e=evidence(x.text);return e.phone||e.email})){
          emit(run.slice(start,j));start=j;
        }
      }
      emit(run.slice(start));run=[];
    };
    rows.forEach((raw,i)=>{
      if(referralRows.has(i)){flush();return;}
      const t=visible(raw);if(decoration(t))return;
      if(addressHeading(t)){
        // Keep a labeled address within an already identified contact block
        // if the next meaningful row supplies a postal location.
        const before=run.some(r=>{const e=evidence(r.text);return e.email||e.phone;});
        const after=rows.slice(i+1,i+7).map(visible).find(x=>!decoration(x));
        if(before&&after&&evidence(after).postal){run.push({text:t,i});return;}
      }
      if(socialHeading(t)){
        const before=run.some(r=>{const e=evidence(r.text);return e.email||e.phone||e.web;});
        const after=rows.slice(i+1,i+7).map(visible).find(x=>!decoration(x));
        if(before&&after&&(socialList(after)||evidence(after).web)){run.push({text:t,i});return;}
      }
      if(prose(t)){flush();return;}
      run.push({text:t,i});
    });flush();return out.sort((a,b)=>a.start-b.start);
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
