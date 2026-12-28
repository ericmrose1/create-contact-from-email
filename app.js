import { createNestablePublicClientApplication, InteractionRequiredAuthError } from "https://cdn.jsdelivr.net/npm/@azure/msal-browser@5.1.0/+esm";

const GRAPH_SCOPES=["Contacts.ReadWrite"];
const TITLE_WORDS=["sales representative ii","sales representative","sales rep","admin","administrator","project executive","senior project manager","project manager","assistant project manager","project engineer","project coordinator","construction manager","assistant general manager","general manager","superintendent","estimator","vice president","president","principal","partner","associate","director","manager","architect","engineer","designer","consultant","owner","coordinator"];
const COMPANY_WORDS=[" llc"," l.l.c"," inc"," corp"," company"," co."," construction"," builders"," building"," architecture"," architects"," engineering"," engineers"," associates"," group"," studio"," mechanical"," electric"," electrical"," plumbing"," design"," contractors"," contractor"," concrete"," masonry"," garage"," workshop"," services"," solutions"," systems"," enterprises"," partners"];
const CREDENTIALS=new Set(["AIA","PE","P.E.","RA","R.A.","LEED","PMP","NCARB","FAIA","SE","S.E."]);
const FIELD_META={
  givenName:"First name",middleName:"Middle name",surname:"Last name",companyName:"Company",jobTitle:"Job title",email:"Email",
  businessPhone:"Business / Office",mobilePhone:"Mobile",businessFax:"Fax",businessHomePage:"Website",street:"Street",city:"City",state:"State",postalCode:"ZIP",countryOrRegion:"Country",personalNotes:"Notes"
};
let candidates=[]; let graphContacts=[]; let msalInstance=null;

function $(id){return document.getElementById(id)}
function status(msg,kind=""){const e=$("status");e.textContent=msg;e.className="status"+(kind?" "+kind:"")}
function norm(s){return (s||"").replace(/\r\n/g,"\n").replace(/\r/g,"\n").replace(/\u00a0/g," ")}
function cleanEmail(s){const m=(s||"").match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);return m?m[0].toLowerCase():""}
function cleanName(s){return (s||"").replace(/<[^>]+>/g,"").replace(/\([^)]*\)/g,"").replace(/[“”"]/g,"").replace(/[‘’]/g,"'").trim().replace(/^'|'$/g,"").replace(/\s+/g," ")}
function nameParts(display){let n=cleanName(display);if(n.includes(",")){const a=n.split(",",2).map(x=>x.trim());n=(a[1]+" "+a[0]).trim()}const t=n.split(/\s+/).filter(Boolean).filter(x=>!CREDENTIALS.has(x.toUpperCase()));if(!t.length)return{givenName:"",middleName:"",surname:""};if(t.length===1)return{givenName:t[0],middleName:"",surname:""};if(t.length===2)return{givenName:t[0],middleName:"",surname:t[1]};return{givenName:t[0],middleName:t.slice(1,-1).join(" "),surname:t[t.length-1]}}
function structuredResolvedName(senderName,signatureText){
  const sender=cleanName(senderName||"");
  const inferred=cleanName(inferPersonName(signatureText)||"");
  if(!inferred)return looksLikePersonName(sender)?sender:"";
  if(!looksLikePersonName(sender))return inferred;
  const tokens=v=>cleanName(v).toLowerCase().match(/[a-z0-9]+/g)||[];
  const a=tokens(sender),b=tokens(inferred);
  // The visible signature is authoritative for name order when it contains
  // the same name tokens as Outlook's sender metadata (which is often
  // stored/displayed as Last First).
  if(a.length>=2&&a.length===b.length&&[...a].sort().join("|")===[...b].sort().join("|"))return inferred;
  return sender;
}
function phoneForOutlook(value,country=""){
  const raw=String(value||"").trim();if(!raw)return"";
  const extMatch=raw.match(/(?:^|\s)(?:x|ext\.?|extension)\s*[:.\-]?\s*(\d+)\s*$/i);
  const ext=extMatch?extMatch[1]:"";
  const original=(extMatch?raw.slice(0,extMatch.index):raw).trim();
  const main=original.replace(/\D/g,"");
  if(/^\+44/.test(original)){const national=main.slice(2).replace(/^0/,"");return "+44"+national+(ext?"x"+ext:"");}
  if(country==="United Kingdom"&&/^0\d{10}$/.test(main))return "+44"+main.slice(1)+(ext?"x"+ext:"");
  let d=main;if(d.length===11&&d.startsWith("1"))d=d.slice(1);
  return ext?`${d}x${ext}`:d;
}
function phoneTokens(sig){
  const re=/(?:\+?1[\s.\-]?)?(?:\(?\d{3}\)?[\s.\-]?)\d{3}[\s.\-]\d{4}(?:\s*(?:x|ext\.?|extension)\s*[:.\-]?\s*\d+)?/gi,c=[];
  for(const line of norm(sig).split("\n")){
    const ms=[...line.matchAll(re)];
    for(let i=0;i<ms.length;i++){
      const m=ms[i];
      const prev=i===0?0:ms[i-1].index+ms[i-1][0].length;
      const next=i+1<ms.length?ms[i+1].index:line.length;
      c.push({
        before:line.slice(prev,m.index).trim(),
        after:line.slice(m.index+m[0].length,next).trim(),
        value:m[0].trim()
      });
    }
  }
  return c
}
function phones(sig){
  const lines=norm(sig).replace(/©/g,"O").replace(/®/g,"O").split("\n").map(x=>x.trim()).filter(Boolean);
  const out={businessPhone:"",mobilePhone:"",businessFax:""};
  function fmt(num,ext){return phoneForOutlook(num+(ext?` x${ext}`:""));}
  function assign(label,num,ext){
    const lab=String(label||"").toLowerCase().replace(/[^a-z]/g,"");
    const val=fmt(num,ext); if(!val)return;
    if(["office","business","phone","tel","telephone","o"].includes(lab)){
      if(!out.businessPhone)out.businessPhone=val;
    }else if(["directtext","textdirect"].includes(lab)){
      if(!out.mobilePhone)out.mobilePhone=val;
    }else if(["direct","d"].includes(lab)){
      if(ext)out.businessPhone=val;
      else if(!out.mobilePhone)out.mobilePhone=val;
    }else if(["mobile","cell","cellular","m","c"].includes(lab)){
      if(!out.mobilePhone)out.mobilePhone=val;
    }else if(["fax","f"].includes(lab)){
      if(!out.businessFax)out.businessFax=val;
    }
  }

  for(const line of lines){
    // Direct/Text before number.
    for(const m of line.matchAll(/(?:^|[|•;])\s*(?:\(\s*)?(direct\s*[/&+\-]\s*text|direct\s+text|text\s*[/&+\-]\s*direct)(?:\s*\))?\s*[:.\-]?\s*((?:\+?1[ .-]?)?(?:\(?\d{3}\)?[ .-]*)\d{3}[ .-]*\d{4})(?:[ \t]*(?:x|ext\.?|extension)[ \t]*[:.\-]?[ \t]*(\d+))?/gim))
      assign("directtext",m[2],m[3]);

    // Label before phone, e.g. Office 203... or (O) 307...
    for(const m of line.matchAll(/(?:^|[|•;])\s*(?:\(\s*)?(office|business|phone|tel|telephone|direct|mobile|cell|cellular|fax|O|D|M|C|F)(?:\s*\))?\s*[:.\-]?\s*((?:\+?1[ .-]?)?(?:\(?\d{3}\)?[ .-]*)\d{3}[ .-]*\d{4})(?:[ \t]*(?:x|ext\.?|extension)[ \t]*[:.\-]?[ \t]*(\d+))?/gim))
      assign(m[1],m[2],m[3]);

    // Phone followed by short label, e.g. 307.200.2210 (O)
    for(const m of line.matchAll(/((?:\+?1[ .-]?)?(?:\(?\d{3}\)?[ .-]*)\d{3}[ .-]*\d{4})(?:[ \t]*(?:x|ext\.?|extension)[ \t]*[:.\-]?[ \t]*(\d+))?[ \t]*\(\s*(O|D|M|C|F)\s*\)/gim))
      assign(m[3],m[1],m[2]);

    // Phone followed by word label.
    for(const m of line.matchAll(/((?:\+?1[ .-]?)?(?:\(?\d{3}\)?[ .-]*)\d{3}[ .-]*\d{4})(?:[ \t]*(?:x|ext\.?|extension)[ \t]*[:.\-]?[ \t]*(\d+))?[ \t]+(Office|Business|Direct\/Text|Direct|Mobile|Cell|Fax)\b/gim))
      assign(m[3].replace(/\//g,""),m[1],m[2]);
  }

  if(!out.businessPhone&&!out.mobilePhone){
    const vals=phoneTokens(lines.join("\n")).map(x=>phoneForOutlook(x.value)).filter(Boolean);
    const unique=[...new Set(vals)];
    if(unique.length===1)out.businessPhone=unique[0];
  }
  if(out.businessPhone===out.mobilePhone)out.mobilePhone="";
  if(out.businessPhone===out.businessFax)out.businessFax="";
  return out;
}
function decodeProofpointUrl(v){
  const raw=String(v||"").trim();
  if(!/urldefense\.proofpoint\.com\/v2\/url/i.test(raw))return raw;
  try{
    const u=new URL(raw);
    let enc=u.searchParams.get("u")||"";
    if(!enc)return raw;
    // Proofpoint v2 encodes punctuation as -HH and slashes as underscores.
    enc=enc.replace(/-([0-9A-Fa-f]{2})/g,(_,h)=>String.fromCharCode(parseInt(h,16))).replace(/_/g,"/");
    return decodeURIComponent(enc);
  }catch(_){return raw}
}
function normalizeWebsiteUrl(v){
  let raw=decodeProofpointUrl(v).trim().replace(/[),.;]+$/g,"");
  if(!raw)return"";
  if(!/^https?:\/\//i.test(raw))raw="https://"+raw;
  try{
    const u=new URL(raw);
    if(/^www\./i.test(u.hostname)||u.hostname.split(".").length>=2){
      const host=u.hostname.toLowerCase();
      return "https://"+host.replace(/^www\./,"");
    }
  }catch(_){ }
  return raw;
}
function isJunkResourceUrl(v){return /(?:\.(?:png|jpe?g|gif|svg|webp|bmp|ico)(?:[?#]|$)|^cid:|^data:|\/image\/|\/images\/|\/logo[s]?\/|safelinks\.protection\.outlook\.com|google\.[^/]+\/maps|maps\.google\.|maps\.apple\.|bing\.com\/maps|goo\.gl\/maps)/i.test(v||"")}
function website(sig,senderEmail){
  const proof=/https?:\/\/urldefense\.proofpoint\.com\/v2\/url\?[^\s|]+/i;
  const normal=/\b(?:https?:\/\/)?(?:www\.)?[a-z0-9][a-z0-9.-]+\.[a-z]{2,}(?:\/[^\s|]*)?/i;
  for(const line of norm(sig).split("\n")){
    if(line.includes("@")&&!proof.test(line))continue;
    let m=line.match(proof)||line.match(normal);if(!m)continue;
    let v=m[0];
    if(isJunkResourceUrl(v)&&!/urldefense\.proofpoint\.com/i.test(v))continue;
    v=normalizeWebsiteUrl(v);
    if(v&&!/urldefense\.proofpoint\.com/i.test(v))return v;
  }
  const email=cleanEmail(senderEmail);const domain=email.split("@")[1]||"";
  const personal=/^(gmail|outlook|hotmail|live|icloud|me|aol|yahoo|protonmail|msn)\./i;
  if(domain&&!personal.test(domain))return "https://"+domain.toLowerCase();
  return "";
}

function isClosingPhrase(line){
  const v=String(line||"").toLowerCase()
    .replace(/[.,!;:]+$/g,"")
    .replace(/\s+/g," ")
    .trim();
  if(!v)return false;
  return new Set([
    "thank you","thanks","many thanks","thank you very much","thank you again",
    "best","best regards","kind regards","warm regards","regards",
    "sincerely","respectfully","cheers","all the best","with appreciation"
  ]).has(v);
}


function signatureNameFromLine(line){
  const raw=String(line||"").replace(/\s+/g," ").trim();
  if(!raw||isClosingPhrase(raw))return "";
  if(/\d|@|https?:|www\.|\b(?:street|st\.?|road|rd\.?|ave\.?|avenue|blvd\.?|boulevard|suite|ste\.?|drive|dr\.?|lane|ln\.?|loop|way|court|ct\.?|place|pl\.?)\b/i.test(raw))return "";
  if(/^(?:wire transfer|payment options?|please\b|good (?:morning|afternoon|evening)\b|see attached\b|attached\b|invoice\b|message\b|hello\b|hi\b)/i.test(raw))return "";
  if(/[!?]$/.test(raw))return "";
  const split=splitNameTitleLine(raw);
  if(split&&split.name)return split.name;
  return looksLikePersonName(raw)?raw:"";
}
// Use the existing role vocabulary only to prevent a recognized complete
// role from being split into a fictitious person's name.
// Executive initialisms are job roles, not credentials.
function executiveRole(line){
  return /^(?:CEO|CFO|COO|CTO|CIO|CMO|CHRO|CISO|EVP|SVP|VP)$/i.test(String(line||"").trim());
}
function standaloneRole(line){
  const v=String(line||"").trim().toLowerCase().replace(/\s+/g," ");
  return executiveRole(v)||TITLE_WORDS.some(t=>t===v);
}
function splitNameTitleLine(line){
  const raw=String(line||"").replace(/\s+/g," ").trim();
  if(!raw || isClosingPhrase(raw)||standaloneRole(raw))return null;

  // Delimited name/title: "Linda Shin | Associate"
  const pieces=raw.split(/\s*(?:\||•|·|—|–)\s*/).map(x=>x.trim()).filter(Boolean);
  if(pieces.length>1 && looksLikePersonName(pieces[0])){
    const rest=pieces.slice(1).join(" | ").trim();
    if(rest && TITLE_WORDS.some(t=>rest.toLowerCase().includes(t))){
      return {name:pieces[0],title:rest};
    }
  }

  // Undelimited name/title: "Alex Athanasopoulos   Admin & Project Support Coordinator"
  const words=raw.split(/\s+/).filter(Boolean);
  for(let n=2;n<=Math.min(4,words.length-1);n++){
    const possibleName=words.slice(0,n).join(" ");
    const possibleTitle=words.slice(n).join(" ");
    if(looksLikePersonName(possibleName) &&
       TITLE_WORDS.some(t=>possibleTitle.toLowerCase().includes(t))){
      return {name:possibleName,title:possibleTitle};
    }
  }
  return null;
}


function title(sig,authoritativeName=""){
  const lines=norm(sig).split("\n").map(x=>x.trim()).filter(Boolean);
  const auth=nameParts(authoritativeName||"");
  const authSurname=String(auth.surname||"").toLowerCase();

  const cleanPart=v=>String(v||"")
    .replace(/^[-|•·—–\s]+|[-|•·—–\s]+$/g,"")
    .replace(/\s+/g," ")
    .trim();

  const hasTitleWord=v=>TITLE_WORDS.some(t=>String(v||"").toLowerCase().includes(t));

  function stripAuthoritativeOnly(v){
    const original=String(v||"").trim();
    let plain=cleanPart(original);
    if(!plain)return "";
    const authName=cleanName(authoritativeName||"");
    if(authName){
      const low=plain.toLowerCase(),alow=authName.toLowerCase();
      if(low.startsWith(alow+" "))return cleanPart(plain.slice(authName.length));
    }
    if(authSurname){
      const low=plain.toLowerCase();
      if(low===authSurname)return "";
      if(low.startsWith(authSurname+" ")){
        const rem=cleanPart(plain.slice(auth.surname.length));
        if(hasTitleWord(rem)||rem.endsWith("&"))return rem;
      }
    }
    return original;
  }

  function stripKnownNamePrefix(v){
    let raw=cleanPart(v);
    if(!raw)return "";

    const split=splitNameTitleLine(raw);
    if(split&&split.title)return cleanPart(split.title);

    const authName=cleanName(authoritativeName||"");
    if(authName){
      const low=raw.toLowerCase(),alow=authName.toLowerCase();
      if(low.startsWith(alow+" ")){
        const rem=cleanPart(raw.slice(authName.length));
        if(hasTitleWord(rem))return rem;
      }
    }

    // Outlook sometimes wraps first and last name separately. If the title line begins
    // with the authoritative surname, remove that surname before evaluating the title.
    if(authSurname){
      const low=raw.toLowerCase();
      if(low===authSurname)return "";
      if(low.startsWith(authSurname+" ")){
        const rem=cleanPart(raw.slice(auth.surname.length));
        if(hasTitleWord(rem)||rem.endsWith("&"))return rem;
      }
    }

    // A complete recognized role has no personal-name prefix.
    if(standaloneRole(raw))return raw;
    // Last-resort same-line nickname/full-name split.
    const words=raw.split(/\s+/).filter(Boolean);
    for(let n=2;n<=Math.min(4,words.length-1);n++){
      const possibleName=words.slice(0,n).join(" ");
      const rem=words.slice(n).join(" ");
      if(looksLikePersonName(possibleName)&&hasTitleWord(rem))return cleanPart(rem);
    }
    return raw;
  }

  const joinParts=parts=>{
    let out="";
    for(const raw of parts){
      const rawText=String(raw||"").trim();
      const part=cleanPart(raw);if(!part)continue;
      if(!out){out=part;continue}
      if(/^\|/.test(rawText)){out=out+" | "+part;continue}
      if(out.endsWith("&"))out=out.replace(/\s*&\s*$/,"")+" & "+part.replace(/^&\s*/,"");
      else if(part.startsWith("&"))out=out+" & "+part.replace(/^&\s*/,"");
      else out=out+" "+part;
    }
    return out.replace(/\s+/g," ").trim();
  };

  const canContinue=(current,next)=>{
    const c=String(current||"").trim(),n=String(next||"").trim(),nl=n.toLowerCase();
    if(!n)return false;
    if(c.endsWith("&")||n.startsWith("&"))return true;
    if(/^\s*[|•·—–]/.test(n)&&hasTitleWord(nl))return true;
    // A short first title fragment can wrap before another recognizable title phrase.
    if(c.split(/\s+/).length<=3&&hasTitleWord(c)&&hasTitleWord(nl))return true;
    return false;
  };

  for(let i=0;i<lines.length;i++){
    const line=lines[i];
    if(isClosingPhrase(line)||line.length>160||structuredLegalCompanyEvidence(line)||decoratedPrintedIdentity(line))continue;
    if(executiveRole(line))return line;

    const stripped=stripKnownNamePrefix(line);
    if(stripped!==cleanPart(line) && (hasTitleWord(stripped)||stripped.endsWith("&"))){
      const parts=[stripped];
      if(i+1<lines.length&&canContinue(parts[0],lines[i+1]))parts.push(stripAuthoritativeOnly(lines[i+1]));
      return joinParts(parts);
    }

    const split=splitNameTitleLine(line);
    if(split&&split.title){
      const parts=[split.title];
      if(i+1<lines.length&&canContinue(parts[0],lines[i+1]))parts.push(stripAuthoritativeOnly(lines[i+1]));
      return joinParts(parts);
    }

    const low=line.toLowerCase();
    if(hasTitleWord(low)&&!COMPANY_WORDS.some(w=>(" "+low).includes(w))){
      const first=stripKnownNamePrefix(line);
      if(!first||!hasTitleWord(first))continue;
      const parts=[first];
      if(i+1<lines.length&&canContinue(parts[0],lines[i+1]))parts.push(stripAuthoritativeOnly(lines[i+1]));
      return joinParts(parts);
    }
  }
  return "";
}
function looksLikePersonName(line){
  const v=(line||"").trim();
  if(!v||v.length<4||v.length>70||isClosingPhrase(v))return false;
  if(cleanEmail(v)||/\d|https?:|www\.|@|\b(?:street|st\.?|road|rd\.?|ave\.?|avenue|blvd\.?|boulevard|suite|ste\.?|drive|dr\.?|lane|ln\.?|city|inc\.?|llc|corp\.?|company|garage|workshop)\b/i.test(v))return false;
  const low=v.toLowerCase();
  if(TITLE_WORDS.some(t=>low.includes(t))||COMPANY_WORDS.some(w=>(" "+low).includes(w)))return false;
  const words=v.replace(/[,]/g," ").split(/\s+/).filter(Boolean);
  if(words.length<2||words.length>5)return false;
  return words.every(w=>/^[A-Za-z][A-Za-z'’.-]*$/.test(w));
}
function personNameFromLine(line){
  const decorated=decoratedPrintedIdentity(line);
  if(decorated)return decorated.name;
  const raw=(line||"").trim();
  if(isClosingPhrase(raw))return "";
  if(looksLikePersonName(raw))return raw;
  const split=splitNameTitleLine(raw);
  return split?split.name:"";
}
// Initials followed by a quoted preferred given name and a printed surname
// are one identity, not a job title. Preserve the source line in Notes.
function decoratedPrintedIdentity(line){
  const raw=v4DisplayText(String(line||"")).trim();
  const m=raw.match(/^(?:[A-Z]\.?){1,4}\s+["“]([\p{L}][\p{L}'’.-]*)["”]\s+([\p{L}][\p{L}'’.-]*)(?:\s*,?\s+(.+))?$/u);
  if(!m)return null;
  const credentials=m[3]?v4CredentialList(m[3]):[];
  if(m[3]&&!credentials.length)return null;
  return {name:cleanName(m[1]+" "+m[2]),credentials};
}
function credentialIdentity(line){
  const decorated=decoratedPrintedIdentity(line);
  if(decorated)return decorated.name;
  const raw=String(line||"").trim();
  const comma=raw.indexOf(",");
  if(comma<1)return "";
  const first=raw.slice(0,comma).trim(),tail=raw.slice(comma+1).trim();
  return looksLikePersonName(first)&&!standaloneRole(first)&&v4CredentialList(tail).length?first:"";
}
function inferPersonName(sig){
  const lines=norm(sig).split("\n").map(x=>x.trim()).filter(Boolean);
  for(let i=0;i<Math.min(lines.length,12);i++){
    if(isClosingPhrase(lines[i])||standaloneRole(lines[i]))continue;
    const credentialName=credentialIdentity(lines[i]);if(credentialName)return credentialName;
    const split=splitNameTitleLine(lines[i]);
    if(split&&split.name)return split.name;
    const found=personNameFromLine(lines[i]);
    if(found){
      const next=(lines[i+1]||"").toLowerCase();
      if(!next||TITLE_WORDS.some(t=>next.includes(t))||COMPANY_WORDS.some(w=>(" "+next).includes(w))||lines[i].includes("|")||lines[i].includes("•"))return found;
    }
  }
  return "";
}
function companyFromDomain(senderEmail,site){
  let domain=cleanEmail(senderEmail).split("@")[1]||"";
  if(!domain&&site){try{domain=new URL(/^https?:\/\//i.test(site)?site:"https://"+site).hostname}catch(_){domain=""}}
  domain=domain.toLowerCase().replace(/^www\./,"");
  if(!domain||/^(gmail|outlook|hotmail|live|icloud|me|aol|yahoo|protonmail|msn)\./i.test(domain))return"";
  let stem=domain.split(".")[0].replace(/[-_]+/g," ").trim();
  if(!stem)return"";
  if(!/\s/.test(stem)){
    const suffixes=["construction","concrete","electric","electrical","engineering","architects","architecture","design","builders","building","mechanical","plumbing","contractors","contractor","services","solutions","systems","garage","workshop"];
    for(const s of suffixes){
      if(stem.toLowerCase().endsWith(s) && stem.length>s.length+1){
        stem=stem.slice(0,-s.length)+" "+stem.slice(-s.length);
        break;
      }
    }
  }
  return stem.split(/\s+/).map(w=>/^\d+$/.test(w)?w:(w.charAt(0).toUpperCase()+w.slice(1))).join(" ");
}
function company(sig,name,senderEmail,site){
  const lines=norm(sig).split("\n").map(x=>x.trim()).filter(Boolean),lowName=(name||"").toLowerCase();
  const noise=/\b(?:payment|invoice|billing|remitted|remit|check|cheque|wire transfer|credit card|echeck|customer id|pay online|please see attached|please reach|thank you)\b/i;
  const addressLike=/\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|loop|suite|ste\.?|bldg|building)\b/i;

  for(const line of lines){
    const low=" "+line.toLowerCase();
    if(line.length<=2||line.length>=90||noise.test(line))continue;
    if(addressLike.test(line)&&/\d/.test(line))continue;
    if(COMPANY_WORDS.some(w=>low.includes(w))){
      if(/\b(?:at|to)\s+\d{1,6}\b/i.test(line))continue;
      return line;
    }
  }

  const domainCompany=companyFromDomain(senderEmail,site);
  if(domainCompany)return domainCompany;

  for(const line of lines.slice(0,10)){
    const low=line.toLowerCase();
    if(noise.test(line)||low===lowName||isClosingPhrase(line)||looksLikePersonName(line)||low.includes("@")||/\d{3}[\s.\-]\d{3}/.test(line)||/^https?:|^www\./i.test(line))continue;
    if(TITLE_WORDS.some(t=>low.includes(t)))continue;
    if(/^from:|^sent:|^to:|^cc:|^subject:/i.test(line))continue;
    if(addressLike.test(line)||/\b[A-Z]{2}\s+\d{5}(?:-\d{4})?\b/.test(line))continue;
    if(/\d/.test(line)||/[.!?]\s*$/.test(line)||line.split(/\s+/).length>7)continue;
    if(line.length>=3&&line.length<=60)return line;
  }
  return "";
}
const US_STATES=new Set(["AL","AK","AZ","AR","CA","CO","CT","DE","FL","GA","HI","ID","IL","IN","IA","KS","KY","LA","ME","MD","MA","MI","MN","MS","MO","MT","NE","NV","NH","NJ","NM","NY","NC","ND","OH","OK","OR","PA","RI","SC","SD","TN","TX","UT","VT","VA","WA","WV","WI","WY","DC"]);
function address(sig){
  const raw=norm(sig).replace(/[\u200B-\u200D\uFEFF]/g,"");
  const lines=raw.split("\n").map(x=>x.replace(/\s+/g," ").trim()).filter(Boolean);
  const streetWord=/\b(street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|highway|hwy\.?|parkway|pkwy\.?|place|pl\.?|trail|trl\.?|circle|cir\.?|square|sq\.?|loop|terrace|ter\.?|suite|ste\.?|floor|fl\.?|bldg|building|p\.?o\.?\s*box)\b/i;
  const cityStateZip=/([A-Za-z][A-Za-z .'-]{1,60}?),?\s+([A-Z]{2})\s+(\d{5}(?:-\d{4})?)/g;

  // Strong combined pattern for signatures flattened into one line, e.g.
  // "2657 Aero Loop Sheridan, WY 82801". This avoids treating the street as part of the city.
  const flatAll=raw.replace(/[\n•|]+/g," ").replace(/\s+/g," ").trim();
  const combined=flatAll.match(/(\d{1,6}\s+[A-Za-z0-9 .,'#&\/-]+?\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|highway|hwy\.?|parkway|pkwy\.?|place|pl\.?|trail|trl\.?|circle|cir\.?|square|sq\.?|loop|terrace|ter\.?)(?:\s+(?:suite|ste\.?|bldg|building|floor|fl\.?)\s*[A-Za-z0-9-]+)?)\s+([A-Za-z][A-Za-z .'-]{1,50}?),?\s+([A-Z]{2})\s+(\d{5}(?:-\d{4})?)/i);
  if(combined && US_STATES.has(combined[3].toUpperCase())){
    return {street:combined[1].trim(),city:combined[2].trim(),state:combined[3].toUpperCase(),postalCode:combined[4],countryOrRegion:"United States"};
  }

  // First, find a city/state/ZIP anywhere in the signature. Outlook HTML often collapses
  // what visually appear to be separate address lines into one line of text.
  let location=null;
  for(const line of lines){
    cityStateZip.lastIndex=0;
    let m;
    while((m=cityStateZip.exec(line))){
      if(US_STATES.has(m[2].toUpperCase())){
        location={line,city:m[1].trim().replace(/^[,;|•\s]+|[,;|•\s]+$/g,""),state:m[2].toUpperCase(),postalCode:m[3],index:m.index};
        break;
      }
    }
    if(location)break;
  }

  // If line-by-line matching failed, search the complete signature with separators normalized.
  if(!location){
    const flat=raw.replace(/[•|]/g," \n ").replace(/\s+/g," ").trim();
    cityStateZip.lastIndex=0;
    let m;
    while((m=cityStateZip.exec(flat))){
      if(US_STATES.has(m[2].toUpperCase())){
        location={line:flat,city:m[1].trim().replace(/^[,;|•\s]+|[,;|•\s]+$/g,""),state:m[2].toUpperCase(),postalCode:m[3],index:m.index,flat:true};
        break;
      }
    }
  }

  if(!location){
    // Very loose fallback: find a US state+ZIP anywhere, then derive city and street independently.
    const flat=raw.replace(/[\n•|]+/g," ").replace(/\s+/g," ").trim();
    const sz=[...flat.matchAll(/\b([A-Z]{2})\s+(\d{5}(?:-\d{4})?)\b/g)].find(m=>US_STATES.has(m[1]));
    if(sz){
      const state=sz[1],postalCode=sz[2],before=flat.slice(0,sz.index).replace(/[,;\s]+$/g,"");
      const streetMatch=before.match(/(\d{1,6}\s+[A-Za-z0-9 .,'#&\/-]+?\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|highway|hwy\.?|parkway|pkwy\.?|place|pl\.?|trail|trl\.?|circle|cir\.?|square|sq\.?|loop|terrace|ter\.?)(?:\s+(?:suite|ste\.?|bldg|building|floor|fl\.?)\s*[A-Za-z0-9-]+)?)/ig);
      let street="",city="";
      if(streetMatch&&streetMatch.length){street=streetMatch[streetMatch.length-1].trim();const pos=before.toLowerCase().lastIndexOf(street.toLowerCase());city=before.slice(pos+street.length).replace(/^[,;\s]+|[,;\s]+$/g,"").trim();}
      if(!city){const cm=before.match(/([A-Za-z][A-Za-z .'-]{1,40})$/);if(cm)city=cm[1].trim();}
      return{street,city,state,postalCode,countryOrRegion:"United States"};
    }
    return{street:"",city:"",state:"",postalCode:"",countryOrRegion:""};
  }

  let street="";
  const locLineIndex=lines.findIndex(l=>l===location.line);

  // Same-line street, e.g. "2657 Aero Loop Sheridan, WY 82801".
  if(!location.flat && location.index>0){
    const before=location.line.slice(0,location.index).replace(/[•|,;\s]+$/g,"").trim();
    if(/\d/.test(before)&&streetWord.test(before))street=before;
  }

  // Normal multi-line signature: walk backward from city/state/ZIP for the street line(s).
  if(!street && locLineIndex>=0){
    const picked=[];
    for(let j=locLineIndex-1;j>=Math.max(0,locLineIndex-4);j--){
      const prev=lines[j];
      if(/^from:|^sent:|^to:|^cc:|^bcc:|^subject:/i.test(prev))break;
      const addressLike=(/^\d{1,6}\s+/.test(prev)||/p\.?o\.?\s*box/i.test(prev))&&(streetWord.test(prev)||/\d/.test(prev));
      if(addressLike)picked.unshift(prev);
      else if(picked.length)break;
    }
    street=picked.join("\n");
  }

  // Last-resort extraction from flattened HTML text immediately before the city/state/ZIP.
  if(!street){
    const flat=raw.replace(/[\n•|]+/g," ").replace(/\s+/g," ").trim();
    const locRx=new RegExp(location.city.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+",?\\s+"+location.state+"\\s+"+location.postalCode.replace("-","\\-"),"i");
    const lm=flat.match(locRx);
    if(lm){
      const prefix=flat.slice(0,lm.index).slice(-180);
      const sm=prefix.match(/(\d{1,6}\s+[A-Za-z0-9 .,'#&\/-]+?\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|highway|hwy\.?|parkway|pkwy\.?|place|pl\.?|trail|trl\.?|circle|cir\.?|square|sq\.?|loop|terrace|ter\.?)\b(?:\s+(?:suite|ste\.?|bldg|building|floor|fl\.?)\s*[A-Za-z0-9-]+)?)[,;\s]*$/i);
      if(sm)street=sm[1].trim();
    }
  }

  return{street,city:location.city,state:location.state,postalCode:location.postalCode,countryOrRegion:"United States"};
}


const US_STATE_NAMES={
  alabama:"AL",alaska:"AK",arizona:"AZ",arkansas:"AR",california:"CA",colorado:"CO",connecticut:"CT",delaware:"DE",florida:"FL",georgia:"GA",hawaii:"HI",idaho:"ID",illinois:"IL",indiana:"IN",iowa:"IA",kansas:"KS",kentucky:"KY",louisiana:"LA",maine:"ME",maryland:"MD",massachusetts:"MA",michigan:"MI",minnesota:"MN",mississippi:"MS",missouri:"MO",montana:"MT",nebraska:"NE",nevada:"NV","new hampshire":"NH","new jersey":"NJ","new mexico":"NM","new york":"NY","north carolina":"NC","north dakota":"ND",ohio:"OH",oklahoma:"OK",oregon:"OR",pennsylvania:"PA","rhode island":"RI","south carolina":"SC","south dakota":"SD",tennessee:"TN",texas:"TX",utah:"UT",vermont:"VT",virginia:"VA",washington:"WA","west virginia":"WV",wisconsin:"WI",wyoming:"WY","district of columbia":"DC"
};

function structuredStateAbbrev(v){
  const raw=String(v||"").trim();
  if(!raw)return"";
  const up=raw.toUpperCase();
  if(US_STATES.has(up))return up;
  return US_STATE_NAMES[raw.toLowerCase()]||"";
}

function structuredPhoneObservations(sig,country=""){
  const observations=[];
  const re=/(?<!\d)(?:\+44\s*(?:\(0\)\s*|0\s*)?|0)(?:\d[\s().-]*){8,10}\d(?:\s*(?:x|ext\.?|extension)\s*[:.\-]?\s*\d+)?(?!\d)|(?:\+?1[\s.\-]?)?(?:\(?\d{3}\)?[\s.\-]*)\d{3}[\s.\-]*\d{4}(?:\s*(?:x|ext\.?|extension)\s*[:.\-]?\s*\d+)?/gi;

  const tokenLabel=token=>{
    const t=String(token||"").toLowerCase().replace(/[().]/g,"").replace(/\s+/g," ").trim();
    if(/^(?:direct\s*[/&+\-]\s*text|direct text|text\s*[/&+\-]\s*direct)$/.test(t))return"directtext";
    if(/^(?:fax|f)$/.test(t))return"fax";
    if(/^(?:mobile|cell|cellular|m|c)$/.test(t))return"mobile";
    if(/^(?:office|business|work|main|telephone|phone|tel|p|o|b|w)$/.test(t))return"business";
    if(/^(?:direct|d|dd|ddi)$/.test(t))return"direct";
    return"";
  };

  const prefixLabel=segment=>{
    const s=String(segment||"");
    const m=s.match(/(?:^|[|•;,]\s*|\s+)(direct\s*[/&+\-]\s*text|direct text|text\s*[/&+\-]\s*direct|office|business|work|main|telephone|phone|tel|mobile|cell|cellular|fax|direct|ddi|dd|[PBOMCFDW])\s*[:.\-]?\s*$/i);
    return m?tokenLabel(m[1]):"";
  };

  const suffixLabel=segment=>{
    const s=String(segment||"");
    let m=s.match(/^\s*(?:[|•;,]\s*)?\(\s*(direct\s*[/&+\-]\s*text|direct text|office|business|work|main|telephone|phone|tel|mobile|cell|cellular|fax|direct|ddi|dd|[BOMCFDW])\s*\)/i);
    if(m)return tokenLabel(m[1]);
    // A bare word after one number is often the prefix for the NEXT number
    // ("Mobile 970... Office 720...").  Treat a word as a suffix only when
    // a visible separator binds it to the preceding number ("954... | Mobile").
    m=s.match(/^\s*[|•;,]\s*(direct\s*[/&+\-]\s*text|direct text|office|business|work|main|telephone|phone|tel|mobile|cell|cellular|fax|direct|[BOMCFDW])\b(?!\s*:)/i);
    return m?tokenLabel(m[1]):"";
  };

  for(const rawLine of norm(sig).split("\n")){
    const line=String(rawLine||"").replace(/\u00a0/g," ").trim();
    if(!line)continue;
    const matches=[...line.matchAll(re)];
    for(let k=0;k<matches.length;k++){
      const m=matches[k];
      const value=phoneForOutlook(m[0],country); if(!value)continue;
      const start=m.index||0,end=start+m[0].length;
      const prevEnd=k?((matches[k-1].index||0)+matches[k-1][0].length):0;
      const nextStart=k+1<matches.length?(matches[k+1].index||line.length):line.length;
      const before=line.slice(prevEnd,start);
      const after=line.slice(end,nextStart);

      // A parenthesized/word suffix belongs to the number just before it.
      // Otherwise use the nearest prefix in the local segment. This prevents
      // the "M:" before a second number from labeling the first number.
      const label=suffixLabel(after)||prefixLabel(before)||(k===matches.length-1&&/^\s*fax\.?\s*$/i.test(after)?"fax":"");
      observations.push({value,label,hasExtension:/x\d+$/i.test(value),line});
    }
  }

  const rank={fax:7,business:6,mobile:6,directtext:6,direct:5,"":1};
  const by=new Map();
  for(const o of observations){
    const prev=by.get(o.value);
    if(!prev||rank[o.label]>rank[prev.label])by.set(o.value,o);
  }
  return [...by.values()];
}
function structuredPhones(sig,country=""){
  const obs=structuredPhoneObservations(sig,country);
  const out={businessPhone:"",mobilePhone:"",businessFax:""};
  const take=(kind,o)=>{if(o&&!out[kind])out[kind]=o.value};
  const fax=obs.filter(o=>o.label==="fax");
  const bus=obs.filter(o=>o.label==="business");
  const mob=obs.filter(o=>o.label==="mobile");
  const directText=obs.filter(o=>o.label==="directtext");
  const direct=obs.filter(o=>o.label==="direct");
  const unlabeled=obs.filter(o=>!o.label);
  take("businessFax",fax[0]);
  take("businessPhone",bus[0]);
  take("mobilePhone",mob[0]||directText[0]);

  // Direct with an extension is a company/direct-dial number, so Business.
  for(const o of direct.filter(x=>x.hasExtension))take("businessPhone",o);

  // Assign one unlabeled number as Business before interpreting a bare Direct.
  // This makes an unlabeled main number + Direct number map Business + Mobile.
  for(const o of unlabeled)take("businessPhone",o);

  for(const o of direct.filter(x=>!x.hasExtension)){
    // Use Direct Dial as Mobile only when no explicitly identified Mobile exists.
    if(!out.mobilePhone)take("mobilePhone",o);
    else if(!out.businessPhone)take("businessPhone",o);
  }

  // If only an explicit mobile existed, a remaining unlabeled number is Business.
  if(!out.businessPhone){for(const o of unlabeled)take("businessPhone",o)}

  // Explicit/relational observations are authoritative. Never let the legacy
  // parser reclassify a number that already carried an Office/Business,
  // Mobile/Cell, or Fax label. Use legacy parsing only when no structured
  // phone observation was possible at all.
  if(!obs.length){
    const legacy=phones(sig);
    out.businessPhone=legacy.businessPhone||"";
    out.mobilePhone=legacy.mobilePhone||"";
    out.businessFax=legacy.businessFax||"";
  }
  if(out.businessPhone===out.mobilePhone)out.mobilePhone="";
  if(out.businessPhone===out.businessFax)out.businessFax="";
  return out;
}

function structuredAddress(sig){
  // Royal Mail postcode syntax; never invent an American state for a UK address.
  const ukLines=norm(sig).split("\n").map(x=>String(x||"").replace(/\u00a0/g," ").trim()).filter(Boolean);
  const ukPost=/(?:\bGIR\s?0AA\b|\b[A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2}\b)/i;
  for(let i=0;i<ukLines.length;i++){
    const hit=ukLines[i].match(ukPost);if(!hit)continue;
    const postalCode=hit[0].toUpperCase().replace(/\s+/g,"").replace(/(.{3})$/, " $1");
    const before=ukLines[i].slice(0,hit.index).replace(/[?,;\s]+$/g,"");
    const components=before.split(",").map(x=>x.replace(/^[?\s]+/g,"").trim()).filter(Boolean);
    let city=components.length?components[components.length-1]:"";
    let street=components.length>=2?components[components.length-2]:"";
    if(!city&&i>0){city=ukLines[i-1].trim();if(i>1)street=ukLines[i-2].trim();}
    else if(!street&&i>0)street=ukLines[i-1].trim();
    if(city&&/^(?:united kingdom|uk|england|scotland|wales|northern ireland)$/i.test(city))city="";
    if(street&&/[@<>]|https?:|^www\./i.test(street))street="";
    return {street,city,state:"",postalCode,countryOrRegion:"United Kingdom"};
  }
  // A common Outlook line wrap places "Street, City," immediately before
  // a separate "ST 12345" line. Keep the street rather than dropping it.
  for(let i=1;i<ukLines.length;i++){
    const stateZip=ukLines[i].match(/^([A-Z]{2})\s*,?\s*(\d{5}(?:-\d{4})?)$/);
    if(!stateZip||!structuredStateAbbrev(stateZip[1]))continue;
    const preceding=ukLines[i-1].replace(/[,\s]+$/g,"");
    const parts=preceding.split(",").map(x=>x.trim()).filter(Boolean);
    if(parts.length<2)continue;
    const street=parts.slice(0,-1).join(", ");
    const city=parts[parts.length-1];
    if(!street||!city||!(/\d/.test(street)||/\b(?:street|road|rd|avenue|ave|drive|plaza|place|lane|boulevard)\b/i.test(street)))continue;
    return {street,city,state:stateZip[1],postalCode:stateZip[2],countryOrRegion:"United States"};
  }
  const legacy=address(sig);
  if(legacy.street&&legacy.city&&legacy.state&&legacy.postalCode)return legacy;
  const lines=norm(sig).split("\n").map(x=>String(x||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim()).filter(Boolean);
  const stateNames=Object.keys(US_STATE_NAMES).sort((a,b)=>b.length-a.length).map(x=>x.replace(/ /g,"\\s+")).join("|");
  const locRx=new RegExp("([A-Za-z][A-Za-z .'-]{1,60}?),?\\s+("+stateNames+"|[A-Z]{2})\\s*,?\\s*(\\d{5}(?:-\\d{4})?)","i");
  const streetLike=/\b(?:p\.?o\.?\s*box|street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|highway|hwy\.?|parkway|pkwy\.?|place|pl\.?|trail|trl\.?|circle|cir\.?|square|sq\.?|loop|terrace|ter\.?|broadway|suite|ste\.?)\b/i;
  for(let i=0;i<lines.length;i++){
    const line=lines[i]; const m=line.match(locRx); if(!m)continue;
    const state=structuredStateAbbrev(m[2]); if(!state)continue;
    let city=m[1].trim().replace(/^[,;|•\s]+|[,;|•\s]+$/g,"");
    let street="";
    const prefix=line.slice(0,m.index).replace(/[,;|•\s]+$/g,"").trim();
    if(prefix&&(/\d/.test(prefix)||streetLike.test(prefix)))street=prefix;
    if(!street&&i>0){
      const prev=lines[i-1];
      if((/\d/.test(prev)||streetLike.test(prev))&&!cleanEmail(prev)&&!/^https?:|^www\./i.test(prev))street=prev;
    }
    // A one-line pipe address may have several street/address pieces before city.
    if(street&&line.includes("|")&&m.index>0)street=prefix;
    return {street,city,state,postalCode:m[3],countryOrRegion:"United States"};
  }
  return legacy;
}

function structuredLegalCompanyEvidence(line){
  const v=String(line||"").trim(); if(!v)return false;
  // Legal/entity designators at the end of a line are definitive company
  // evidence. Covers common U.S. and international forms.
  return /(?:^|[,\s])(?:llc|l\.l\.c\.?|inc\.?|incorporated|corp\.?|corporation|pllc|lp|llp|ltd\.?|limited|plc|gmbh|ag|s\.?a\.?|sarl|s\.?a\.?r\.?l\.?|sas|b\.?v\.?|n\.?v\.?|pty\.?\s+ltd\.?|co\.?|p\.?c\.?)\s*\.?$/i.test(v);
}

function structuredCompanyStrength(line,senderEmail,site){
  if(structuredLegalCompanyEvidence(line))return 3;
  if(structuredCompanyMatchesDomain(line,senderEmail,site))return 2;
  if(structuredCompanyEvidence(line))return 1;
  return 0;
}

function structuredCompanyEvidence(line){
  const v=String(line||"").trim(); if(!v)return false;

  if(structuredLegalCompanyEvidence(v))return true;
  // Whole-word company evidence only. Avoid job-title collisions:
  // Designer != Design; Engineer != Engineers; Architect != Architects.
  if(/\b(?:llc|l\.l\.c\.?|inc\.?|corp\.?|corporation|pllc|lp|llp|ltd\.?|company|construction|builders|building|architecture|architects|engineering|engineers|associates|group|studio|mechanical|electric|electrical|plumbing|design|contractors|concrete|masonry|garage|workshop|services|solutions|systems|enterprises|partners)\b/i.test(v))return true;
  if(/(?:^|\s)co\.(?:\s|$)/i.test(v))return true;
  if(v.length<=70&&/[A-Z]/.test(v)&&v===v.toUpperCase()&&v.split(/\s+/).length>=2&&!/\d{3}/.test(v)&&!TITLE_WORDS.some(t=>v.toLowerCase().includes(t)))return true;
  return false;
}

function structuredDomainKey(senderEmail,site){
  let domain=cleanEmail(senderEmail).split("@")[1]||"";
  if(!domain&&site){
    try{domain=new URL(/^https?:\/\//i.test(site)?site:"https://"+site).hostname}catch(_){domain=""}
  }
  domain=String(domain||"").toLowerCase().replace(/^www\./,"").split(".")[0];
  return domain.replace(/[^a-z0-9]/g,"");
}

function structuredCompanyLineKey(line){
  return String(line||"")
    .toLowerCase()
    .replace(/\b(?:llc|l\.l\.c\.?|inc\.?|corp\.?|corporation|pllc|lp|llp|ltd\.?|company|co\.?|p\.?c\.?)\b/g," ")
    .replace(/[^a-z0-9]/g,"");
}

function structuredCompanyMatchesDomain(line,senderEmail,site){
  const a=structuredCompanyLineKey(line);
  const b=structuredDomainKey(senderEmail,site);
  if(!a||!b||a.length<3||b.length<3)return false;
  if(a===b)return true;
  // Allow a modest legal/branding suffix difference, but not generic title substrings.
  return a.length>=6&&b.length>=6&&(a.startsWith(b)||b.startsWith(a));
}

function structuredWebsiteLike(line){
  const v=String(line||"").trim();
  return /^(?:https?:\/\/|www\.)/i.test(v)||
    /\b[a-z0-9][a-z0-9-]*(?:\.[a-z0-9-]+)*\.(?:com|net|org|co|us|io|biz|info)\b/i.test(v);
}


function structuredLocationOnlyLine(line){
  const v=String(line||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim();
  if(!v||/\d/.test(v))return false;
  const parts=v.split(/\s*(?:\||•|·)\s*/).map(x=>x.trim()).filter(Boolean);
  if(!parts.length)return false;
  return parts.every(p=>{
    const m=p.match(/^([A-Za-z][A-Za-z .'-]{1,60}),\s*([A-Za-z][A-Za-z .]{1,30})$/);
    return !!(m&&structuredStateAbbrev(m[2]));
  });
}
function structuredDelimitedParts(line){
  return String(line||"").split(/\s*(?:\||•|·|—|–)\s*/).map(x=>x.trim()).filter(Boolean);
}

function structuredPlausibleTitleText(v){
  const x=String(v||"").trim();
  if(!x||x.length>90||isClosingPhrase(x)||cleanEmail(x)||structuredWebsiteLike(x)||/^@[\w.]+$/.test(x))return false;
  if(structuredPhoneObservations(x).length||structuredLocationOnlyLine(x))return false;
  if(/\d{5}(?:-\d{4})?/.test(x))return false;
  if(/\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|broadway|suite|ste\.?|p\.?o\.?\s*box)\b/i.test(x)&&/\d/.test(x))return false;
  if(/[.!?]$/.test(x)&&x.split(/\s+/).length>7)return false;
  return true;
}



const V4_CREDENTIAL_EXCLUSIONS=new Set([
  "LLC","L.L.C.","INC","INC.","CORP","CORP.","PLLC","LP","LLP","LTD","LTD.","CO","CO.","PC","P.C","P.C."
]);

function v4DisplayText(value){
  return String(value||"")
    .replace(/\u0091/g,"‘").replace(/\u0092/g,"’")
    .replace(/\u0093/g,"“").replace(/\u0094/g,"”")
    .replace(/\u0095/g,"•").replace(/\u0096/g,"–")
    .replace(/\u0097/g,"—").replace(/\u0085/g,"…");
}
// Notes are plain text. Keep the full immutable signature for discovery,
// parsing and preview, but remove layout-only empty lines in the Notes copy.
// Every nonblank line remains in its original order with its text intact.
function compactSignatureNotes(signatureText){
  return norm(signatureText||"").split("\n")
    .map(line=>String(line).replace(/[\u00ad\u200b-\u200d\ufeff]/g,"").trim())
    .filter(Boolean)
    .join("\n");
}
function v4VisibleSignatureBlock(signatureText){
  return v4DisplayText(signatureDiscoveryText(norm(signatureText||"")))
    .split("\n")
    .map(x=>String(x||"").replace(/\u00a0/g," ").replace(/[ \t]+$/g,""))
    .join("\n")
    .replace(/^\s*\n+|\n+\s*$/g,"");
}

function v4LooksCredentialPart(value){
  const raw=String(value||"").trim().replace(/^[|•·—–,\s]+|[|•·—–,\s]+$/g,"");
  if(!raw||raw.length>32)return false;
  const up=raw.toUpperCase();
  if(V4_CREDENTIAL_EXCLUSIONS.has(up)||executiveRole(raw))return false;
  if(/^(?:AIA|FAIA|RA|R\.A\.|PE|P\.E\.|SE|S\.E\.|NCARB|PMP|CPA|CCM|DBIA|CSI|CDT|RCDD|CEM|CPHC|CPHT|JD|J\.D\.|MBA|M\.ARCH\.?|B\.ARCH\.?|PHD|PH\.D\.|ESQ\.?|LEED(?:\s+(?:AP(?:\s+(?:BD\+C|ID\+C|O\+M|ND|HOMES))?|GA))?|WELL\s+AP)$/i.test(raw))
    return true;
  if(structuredCompanyEvidence(raw))return false;
  if(/^(?:[A-Z]\.?){2,7}$/.test(raw) && !V4_CREDENTIAL_EXCLUSIONS.has(up))return true;
  // Mixed-case initialisms and joined credential abbreviations, e.g.
  // abbreviated qualification tokens with a lower-case specialization.
  if(/^[A-Za-z]{2,10}(?:\+[A-Za-z]{1,8})?$/.test(raw)&&/[A-Z]/.test(raw)&&
     (raw.match(/[A-Z]/g)||[]).length>=3&&(raw.match(/[a-z]/g)||[]).length<=2&&
     (/[a-z]/.test(raw)||raw.includes("+")))return true;
  return false;
}

function v4CredentialList(value){
  const raw=String(value||"").trim().replace(/^[,;|\s]+|[,;|\s]+$/g,"");
  if(!raw)return[];
  const parts=raw.split(/\s*,\s*/).map(x=>x.trim()).filter(Boolean);
  if(parts.length&&parts.every(v4LooksCredentialPart))return parts;
  if(v4LooksCredentialPart(raw))return[raw];
  return[];
}

function v4FindCredentials(lines,resolvedName){
  const found=[];
  const add=x=>{for(const c of v4CredentialList(x))if(!found.some(y=>y.toLowerCase()===c.toLowerCase()))found.push(c)};
  const rn=cleanName(resolvedName||"");
  const np=nameParts(rn);
  const surname=np.surname||"";
  const nameRx=rn?new RegExp("^\\s*"+rn.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","i"):null;
  const surnameRx=surname?new RegExp("\\b"+surname.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","i"):null;

  const senderComma=String(resolvedName||"").indexOf(",");
  if(senderComma>0)add(String(resolvedName).slice(senderComma+1));

  for(let i=0;i<lines.length;i++){
    const line=String(lines[i]||"").trim();
    if(!line)continue;
    const decorated=decoratedPrintedIdentity(line);
    if(decorated&&cleanName(decorated.name).toLowerCase()===rn.toLowerCase()){
      decorated.credentials.forEach(add);continue;
    }
    const parts=structuredDelimitedParts(line);

    if(parts.length>1 && (nameRx?.test(parts[0]) || (surnameRx?.test(parts[0])&&personNameFromLine(parts[0])))){
      for(const p of parts.slice(1))add(p);
    }

    if(nameRx?.test(line)){
      const rest=line.replace(nameRx,"").replace(/^[\s,]+/,"");
      if(rest)add(rest);
    }else if(surnameRx?.test(line)&&personNameFromLine(line)){
      const comma=line.indexOf(",");
      if(comma>0)add(line.slice(comma+1));
    }

    if(v4CredentialList(line).length){
      const prev=String(lines[i-1]||"");
      if(nameRx?.test(prev)||surnameRx?.test(prev))add(line);
    }
  }
  return found;
}

function v4RecognizedNonFieldLine(line){
  const v=v4DisplayText(String(line||"")).replace(/\u00a0/g," ").replace(/\s+/g," ").trim();
  if(!v)return"blank";
  if(/^[,;:|•·\s]+$/.test(v)||/^[-_=|•·\s]+$/.test(v)||/^=+\s*[A-Z]?\s*=+$/.test(v))return"decorative";
  if(/^(?:T|P|O|M|C|D|F|E|W)\s*:$/i.test(v))return"contact label";
  if(/^\[?external\]?$/i.test(v))return"system banner";
  if(/^@[\w.]+$/.test(v)||/^(?:ig|instagram|facebook|linkedin|twitter|x|houzz|vimeo)\b/i.test(v))return"social media";
  if(/\b(?:instagram|facebook|linkedin|vimeo|houzz)\b/i.test(v)&&/[|•▪]/.test(v))return"social media";
  if(/^licensed in\b/i.test(v))return"licensure note";
  if(/^(?:apply for|click here|follow us|connect with|learn more|visit us|schedule|book now)\b/i.test(v))return"marketing/action";
  if(/\b(?:credit account|making it happen for our customers)\b/i.test(v))return"marketing/action";
  if(/^24\s*\/\s*7\s*\/\s*365$/i.test(v))return"availability/tagline";
  if(structuredLocationOnlyLine(v))return"office locations";
  const locParts=v.split(/\s*(?:\||•|▪|·)\s*/).map(x=>x.trim()).filter(Boolean);
  if(locParts.length>=2&&!/\d|@|https?:|www\./i.test(v)&&
     locParts.every(p=>/^[A-Za-z][A-Za-z .'-]{1,40}$/.test(p))&&
     (v===v.toUpperCase()||locParts.length>=3))return"office locations";
  if(/^[“"'‘].*[”"'’]?(?:\s*[-—].*)?$/.test(v)&&v.split(/\s+/).length>=6)return"quotation/tagline";
  if(v.split(/\s+/).length>=8&&/[.!?]$/.test(v)&&
     !cleanEmail(v)&&!structuredPhoneObservations(v).length&&!structuredWebsiteLike(v))return"tagline";
  return"";
}

function v4RemoveCI(haystack,needle){
  const n=String(needle||"").trim();
  if(!n)return String(haystack||"");
  return String(haystack||"").replace(new RegExp(n.replace(/[.*+?^${}()|[\]\\]/g,"\\$&"),"ig")," ");
}
function v4RemoveWordCI(haystack,needle){
  const n=String(needle||"").trim();
  if(!n)return String(haystack||"");
  return String(haystack||"").replace(new RegExp("\\b"+n.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","ig")," ");
}

function v4AuditSignature(signatureText,parsed,resolvedName,credentials){
  const original=v4VisibleSignatureBlock(signatureText);
  const lines=norm(original).split("\n").map(x=>String(x||"").trim()).filter(Boolean);
  const recognized=[];
  const unaccounted=[];
  const phoneRx=/(?:\+?1[\s.\-]?)?(?:\(?\d{3}\)?[\s.\-]*)\d{3}[\s.\-]*\d{4}(?:\s*(?:x|ext\.?|extension)\s*[:.\-]?\s*\d+)?/gi;
  const emailRx=/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;
  const urlRx=/(?:https?:\/\/|www\.)[^\s|]+|\b[a-z0-9][a-z0-9-]*(?:\.[a-z0-9-]+)*\.(?:com|net|org|co|us|io|biz|info)\b/gi;

  const addressDecision=parsed._addressDecision||null;
  const normAuditLine=v=>String(v||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim();

  for(const line of lines){
    if(addressDecision?.branchLine&&
       normAuditLine(line).toLowerCase()===normAuditLine(addressDecision.branchLine).toLowerCase()){
      recognized.push({text:line,category:"branch/address selector"});
      continue;
    }

    const alternate=addressDecision?.alternatives?.find(a=>
      normAuditLine(a.rawLine).toLowerCase()===normAuditLine(line).toLowerCase()
    );
    if(alternate){
      unaccounted.push({line,text:line});
      continue;
    }

    if(parsed._organizationHierarchy?.levels.some(v=>normAuditLine(v)===normAuditLine(line))){
      recognized.push({text:line,category:"organizational hierarchy (retained in Notes)"});
      continue;
    }

    const decorated=decoratedPrintedIdentity(line);
    if(decorated&&cleanName(decorated.name).toLowerCase()===cleanName(resolvedName).toLowerCase()){
      recognized.push({text:line,category:"printed identity and credentials (initials retained in Notes)"});continue;
    }
    const nonField=v4RecognizedNonFieldLine(line);
    if(nonField){recognized.push({text:line,category:nonField});continue}
    let residue=line;

    const selectedAddress=addressDecision?.selected;
    if(selectedAddress&&selectedAddress.label&&
       normAuditLine(selectedAddress.rawLine).toLowerCase()===normAuditLine(line).toLowerCase())
      residue=v4RemoveCI(residue,selectedAddress.label);

    // Strip machine-identifiable spans before textual fields so a company
    // name inside an email/domain is not removed first and turned into residue.
    residue=residue.replace(emailRx," ").replace(urlRx," ").replace(phoneRx," ");

    residue=v4RemoveCI(residue,resolvedName);
    const possibleName=personNameFromLine(line)||signatureNameFromLine(line);
    const auditSurname=nameParts(resolvedName||"").surname||"";
    if(possibleName && auditSurname &&
       new RegExp("\\b"+auditSurname.replace(/[.*+?^${}()|[\\]\\]/g,"\\$&")+"\\b","i").test(line))
      residue=v4RemoveCI(residue,possibleName);

    for(const field of ["jobTitle","companyName","street","city","postalCode"]){
      if(parsed[field])for(const part of String(parsed[field]).split("\n").flatMap(v=>field==="jobTitle"?structuredDelimitedParts(v):[v]))residue=v4RemoveCI(residue,part);
    }
    if(parsed.state){
      const full=Object.entries(US_STATE_NAMES).find(([,abbr])=>abbr===parsed.state)?.[0]||"";
      if(full)residue=v4RemoveWordCI(residue,full);
      residue=v4RemoveWordCI(residue,parsed.state);
    }
    if(parsed.countryOrRegion)residue=v4RemoveCI(residue,parsed.countryOrRegion);
    for(const c of credentials||[])residue=v4RemoveCI(residue,c);
    residue=residue
      .replace(/\b(?:office|business|work|main|telephone|phone|tel|direct\s*\/\s*text|direct|mobile|cell|cellular|fax|email|website|web|ext(?:ension)?|IG)\b\s*[:.\-]?/gi," ")
      .replace(/(?:^|[\s|•;,])(?:P|O|M|C|D|F|E|W)\s*:\s*/gi," ")
      .replace(/\(\s*(?:P|O|M|C|D|F|E|W|Direct|Office|Mobile|Cell|Fax)\s*\)/gi," ")
      .replace(/\bx\d+\b/gi," ");
    if(structuredPhoneObservations(line).length)
      residue=residue.replace(/\b(?:P|O|M|C|D|F)\b\s*:?\s*/gi," ");
    if(cleanEmail(line))
      residue=residue.replace(/^\s*E\s*:?\s*/i," ");
    if(structuredWebsiteLike(line))
      residue=residue.replace(/^\s*W\s*:?\s*/i," ");

    residue=residue.replace(/[|•▪·—–,:;()[\]{}<>/\\]+/g," ").replace(/[“”"'‘’]/g," ").replace(/\s+/g," ").trim();
    residue=residue.replace(/^(?:and|the|of|at|for)\b\s*/i,"").replace(/\b(?:and|the|of|at|for)$/i,"").trim();

    if(residue&&/[A-Za-z0-9]/.test(residue))unaccounted.push({line,text:residue});
  }

  const unique=[];
  for(const u of unaccounted){
    const key=u.text.toLowerCase();
    if(!unique.some(x=>x.text.toLowerCase()===key))unique.push(u);
  }
  return{recognizedNonField:recognized,unaccounted:unique,unaccountedText:unique.map(x=>x.text).join("\n")};
}


function v4CompanyFromDomain(senderEmail,site){
  let domain=cleanEmail(senderEmail).split("@")[1]||"";
  if(!domain&&site){
    try{domain=new URL(/^https?:\/\//i.test(site)?site:"https://"+site).hostname}catch(_){domain=""}
  }
  domain=String(domain||"").toLowerCase().replace(/^www\./,"");
  if(!domain||/^(?:gmail|outlook|hotmail|live|icloud|me|aol|yahoo|protonmail|msn)\./i.test(domain))return"";
  let stem=(domain.split(".")[0]||"").replace(/[-_]+/g," ").trim();
  if(!stem)return"";

  // Domains often concatenate brand + industry word. Split a broad but finite
  // set of common organization suffixes while preserving the brand stem.
  if(!/\s/.test(stem)){
    const suffixes=[
      "technologies","technology","environmental","engineering","architecture",
      "construction","contractors","contractor","concrete","electrical","electric",
      "mechanical","plumbing","planning","solutions","services","systems","rentals",
      "equipment","builders","building","design","studio","consulting","consultants",
      "management","development","developers","properties","industries","industrial",
      "workshop","garage","sealants","sealant","waterproofing"
    ].sort((a,b)=>b.length-a.length);
    for(const s of suffixes){
      if(stem.endsWith(s)&&stem.length>s.length+1){
        stem=stem.slice(0,-s.length)+" "+s;
        break;
      }
    }
  }
  return stem.split(/\s+/).filter(Boolean).map(w=>{
    if(w.length<=2)return w.toUpperCase();
    return w.charAt(0).toUpperCase()+w.slice(1);
  }).join(" ");
}

// Resolve a printed organizational hierarchy before guessing from a
// domain or ranking free-form title candidates. The structural indicators
// are grammatical organization levels, not dictionaries of names or jobs.
// Require a named person, an adjacent role, a subordinate organizational
// level and a distinct parent organization before the contact details.
function v4OrganizationalHierarchy(lines,parsed,resolvedName){
  const key=v=>String(v||"").trim().replace(/\s+/g," ").toLowerCase();
  if(!resolvedName)return null;
  const identity=key(resolvedName);
  const nameLine=lines.findIndex(v=>key(v)===identity||key(credentialIdentity(v))===identity);
  if(nameLine<0)return null;
  // An optional acronym is a label on the same organizational row.
  const heading=v=>String(v).replace(/\s+\([A-Z0-9]{2,12}\)$/,"");
  const parent=v=>/^(?:department|ministry|agency|bureau|commission|authority|university|college|institute|association|foundation|council|board|city|county|town)\s+(?:of|for)\s+\S/i.test(heading(v))||
    /\b(?:university|college|institute|association|foundation|council|authority|commission|agency|hospital|department)\s*$/i.test(heading(v))||
    structuredLegalCompanyEvidence(v);
  const unit=v=>/^(?:division|department|office|bureau|school|faculty|center|centre|laboratory|program|section|unit|branch)\s+(?:of|for)\s+\S/i.test(heading(v))||
    /\b(?:division|department|office|bureau|school|faculty|center|centre|laboratory|program|section|unit|branch|team|service|system)\s*$/i.test(heading(v));
  // A directly expanded acronym can corroborate another level of a hierarchy.
  const expanded=v=>{
    const m=String(v).match(/^(.+?)\s+\(([A-Z]{3,12})\)$/);
    if(!m)return false;
    const words=m[1].match(/[\p{L}\p{N}]+/gu)||[];
    const initial=x=>x.map(w=>w[0].toUpperCase()).join("");
    return words.length>=3&&(initial(words)===m[2]||
      initial(words.filter(w=>!/^(?:of|the|and|for|in|to|a|an)$/i.test(w)))===m[2]);
  };
  const contact=v=>cleanEmail(v)||structuredPhoneObservations(v).length||structuredWebsiteLike(v)||
    /\b\d{5}(?:-\d{4})?\b/.test(v)||(parsed.street&&key(v).includes(key(parsed.street)))||
    /^\d+\s+/.test(v)||structuredLocationOnlyLine(v);
  const header=[];
  let hasContact=false;
  for(let i=nameLine+1;i<lines.length;i++){
    const v=lines[i];
    if(contact(v)){hasContact=true;break;}
    if(v4RecognizedNonFieldLine(v)||v4CredentialList(v).length||!structuredPlausibleTitleText(v))return null;
    // This inference only concerns separate, contiguous printed rows.
    if(structuredDelimitedParts(v).length!==1)return null;
    header.push(v);
  }
  if(!hasContact||header.length<3)return null;
  const role=header[0],company=header.at(-1),levels=header.slice(1,-1);
  if(parent(role)||unit(role)||expanded(role)||structuredCompanyMatchesDomain(role,parsed.email,parsed.businessHomePage))return null;
  if(!parent(company)||!levels.every(v=>unit(v)||parent(v)||expanded(v)))return null;
  // A separate legal employer among the intermediate levels is ambiguous.
  if(levels.some(v=>structuredLegalCompanyEvidence(v)))return null;
  if(lines.slice(0,nameLine).some(v=>structuredLegalCompanyEvidence(v)||structuredCompanyMatchesDomain(v,parsed.email,parsed.businessHomePage)))return null;
  return {role,company,levels};
}

function v4ResidualTitleCompany(parsed,signatureText,resolvedName,credentials){
  const sig=v4VisibleSignatureBlock(signatureText);
  const lines=norm(sig).split("\n").map(x=>String(x||"").replace(/\s+/g," ").trim()).filter(Boolean);
  const email=parsed.email||"",site=parsed.businessHomePage||"";
  const np=nameParts(resolvedName||""),surname=np.surname||"";

  const hierarchy=v4OrganizationalHierarchy(lines,parsed,resolvedName);
  if(hierarchy){
    parsed.jobTitle=hierarchy.role;
    parsed.companyName=hierarchy.company;
    parsed._organizationHierarchy=hierarchy;
    return parsed;
  }

  if(parsed.jobTitle&&(structuredLocationOnlyLine(parsed.jobTitle)||v4RecognizedNonFieldLine(parsed.jobTitle)||
     cleanEmail(parsed.jobTitle)||structuredPhoneObservations(parsed.jobTitle).length))parsed.jobTitle="";

  if(parsed.jobTitle){
    const kept=structuredDelimitedParts(parsed.jobTitle).filter(x=>!v4CredentialList(x).length);
    parsed.jobTitle=kept.join(" | ").trim();
  }

  const atoms=[];
  lines.forEach((line,i)=>{const parts=structuredDelimitedParts(line);for(const p of(parts.length?parts:[line]))atoms.push({i,text:p,line})});

  const isIdentity=a=>{
    const t=a.text;
    if(resolvedName&&(t.toLowerCase().includes(resolvedName.toLowerCase())||decoratedPrintedIdentity(t)?.name.toLowerCase()===cleanName(resolvedName).toLowerCase()))return true;
    if(surname&&new RegExp("\\b"+surname.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","i").test(t)&&personNameFromLine(t))return true;
    return false;
  };
  const machine=a=>{
    const t=a.text;
    return cleanEmail(t)||structuredPhoneObservations(t).length||structuredWebsiteLike(t)||/\d{5}(?:-\d{4})?/.test(t)||
      (parsed.street&&t.toLowerCase().includes(parsed.street.toLowerCase()))||
      structuredLocationOnlyLine(t)||v4RecognizedNonFieldLine(t)||v4CredentialList(t).length;
  };
  const candidates=atoms.filter(a=>!isIdentity(a)&&!machine(a)&&structuredPlausibleTitleText(a.text));

  const companies=candidates.filter(a=>
    !(v4RecognizedNonFieldLine(a.line)&&!structuredCompanyMatchesDomain(a.line,email,site)&&!structuredLegalCompanyEvidence(a.text))
  ).map(a=>{
    let score=0;
    if(structuredLegalCompanyEvidence(a.text))score+=100;
    if(structuredCompanyMatchesDomain(a.text,email,site))score+=50;
    if(structuredCompanyEvidence(a.text))score+=10;
    if(a.text===a.text.toUpperCase()&&a.text.split(/\s+/).length>=2)score+=2;
    return{...a,score};
  }).filter(a=>a.score>0).sort((a,b)=>b.score-a.score||a.i-b.i);

  // Credentials, office-location footers, marketing lines and role text
  // are never company material.
  if(parsed.companyName&&v4CredentialList(parsed.companyName).length)parsed.companyName="";
  if(parsed.companyName&&v4RecognizedNonFieldLine(parsed.companyName)&&
     !structuredCompanyMatchesDomain(parsed.companyName,email,site))parsed.companyName="";
  if(parsed.companyName&&parsed.jobTitle&&
     parsed.companyName.trim().toLowerCase()===parsed.jobTitle.trim().toLowerCase())
    parsed.companyName="";

  let currentCompany=String(parsed.companyName||"");
  let currentStrength=structuredCompanyStrength(currentCompany,email,site);

  // If the current company looks like a human role and has no organization/domain
  // evidence, discard it and let the whole-block evidence choose again.
  if(currentCompany&&!currentStrength&&structuredPlausibleTitleText(currentCompany)){
    parsed.companyName="";
    currentCompany="";
    currentStrength=0;
  }

  if(companies.length){
    const best=companies[0];
    const bestStrength=structuredCompanyStrength(best.text,email,site);
    // A legal entity suffix outranks domain inference; domain agreement outranks
    // generic organization words such as "Solutions" or "Services".
    if(!currentCompany||bestStrength>currentStrength){
      parsed.companyName=best.line.includes("|")&&structuredCompanyMatchesDomain(best.line,email,site)
        ? best.line : best.text;
    }
  }

  // Some signatures use only a logo/website for the company. If no explicit
  // company survives, infer the organization from the sender/site domain.
  const inferredCompany=v4CompanyFromDomain(email,site);
  if(!parsed.companyName){
    if(inferredCompany)parsed.companyName=inferredCompany;
  }else if(inferredCompany){
    const companyKey=structuredCompanyLineKey(parsed.companyName);
    const inferredKey=structuredCompanyLineKey(inferredCompany);
    const explicitCompanyLine=lines.some(line=>{
      if(cleanEmail(line)||structuredWebsiteLike(line)||structuredPhoneObservations(line).length)return false;
      const parts=structuredDelimitedParts(line);
      return structuredCompanyLineKey(line)===companyKey ||
        parts.some(part=>structuredCompanyLineKey(part)===companyKey);
    });
    if(!explicitCompanyLine&&companyKey&&companyKey===inferredKey&&
       !/[\s|,&]/.test(parsed.companyName))
      parsed.companyName=inferredCompany;
  }

  if(parsed.jobTitle){
    const current=parsed.jobTitle.toLowerCase();
    const richer=candidates.filter(a=>{
      const low=a.text.toLowerCase();
      if(structuredCompanyEvidence(a.text)||structuredCompanyMatchesDomain(a.text,email,site))return false;
      if(v4CredentialList(a.text).length||v4RecognizedNonFieldLine(a.text))return false;
      return low!==current && low.includes(current) && a.text.length>parsed.jobTitle.length+2;
    }).sort((a,b)=>a.i-b.i);
    if(richer.length)parsed.jobTitle=richer[0].text;
  }

  if(!parsed.jobTitle){
    const companyLine=lines.findIndex(x=>parsed.companyName&&x.toLowerCase().includes(parsed.companyName.toLowerCase()));
    const titles=candidates.filter(a=>{
      if(v4RecognizedNonFieldLine(a.line))return false;
      if(parsed.companyName&&(a.text.toLowerCase()===parsed.companyName.toLowerCase()||a.line.toLowerCase()===parsed.companyName.toLowerCase()))return false;
      if(structuredCompanyEvidence(a.text)||structuredCompanyMatchesDomain(a.text,email,site))return false;
      return true;
    }).map(a=>{
      let score=1;
      if(a.i<=2)score+=2;
      if(companyLine>=0&&a.i<companyLine)score+=4;
      return{...a,score};
    }).sort((a,b)=>b.score-a.score||a.i-b.i);
    if(titles.length)parsed.jobTitle=titles[0].text;
  }
  // If the already identified first role immediately follows the name,
  // retain contiguous additional explicit role rows before a legal employer.
  // Do not consume intervening qualifications, company names or contact lines.
  const identityKey=signatureNameKey(resolvedName);
  const personIndex=lines.findIndex(v=>signatureNameKey(credentialIdentity(v)||v)===identityKey);
  const titleIndex=lines.findIndex(v=>v.toLowerCase()===String(parsed.jobTitle||"").toLowerCase());
  const employerIndex=lines.findIndex(v=>v.toLowerCase()===String(parsed.companyName||"").toLowerCase());
  if(identityKey&&personIndex>=0&&titleIndex===personIndex+1&&employerIndex>titleIndex+1&&structuredLegalCompanyEvidence(parsed.companyName)){
    const roles=[parsed.jobTitle];
    for(let i=titleIndex+1;i<employerIndex;i++){
      const v=lines[i],low=v.toLowerCase();
      const explicitRole=executiveRole(v)||TITLE_WORDS.some(t=>low===t||low.startsWith(t+" "));
      if(!explicitRole||structuredLegalCompanyEvidence(v)||machine({text:v,line:v,i})||!structuredPlausibleTitleText(v))break;
      if(!roles.some(x=>x.toLowerCase()===low))roles.push(v);
    }
    parsed.jobTitle=roles.join(" | ");
  }
  return parsed;
}


// State suggestions from the FinCEN ZIP-prefix validation table:
// https://www.fincen.gov/system/files/shared/us_state_territory_zip_codes.pdf
// Not a full address validation. Omit overlapping and military prefixes.
function stateSuggestionFromZip(zip){
  if(!/^\d{5}(?:-\d{4})?$/.test(zip))return "";
  const n=Number(zip.slice(0,3));
  if(n===39||n===63||n===201||n===340||n===755||n===967||
     n>=90&&n<=99||n>=962&&n<=966)return "";
  const ranges=[
    ["AL",350,369],["AK",995,999],["AZ",850,865],["AR",716,729],
    ["CA",900,961],["CO",800,816],["CT",60,69],["DE",197,199],
    ["DC",200,205],["FL",320,349],["GA",300,319],["GA",398,399],
    ["HI",968,968],["ID",832,838],["IL",600,629],["IN",460,479],
    ["IA",500,528],["KS",660,679],["KY",400,427],["LA",700,714],
    ["ME",40,49],["MD",206,219],["MA",10,27],["MA",55,55],
    ["MI",480,499],["MN",550,567],["MS",386,397],["MO",630,658],
    ["MT",590,599],["NE",680,693],["NV",889,898],["NH",30,38],
    ["NJ",70,89],["NM",870,884],["NY",5,5],["NY",100,149],
    ["NC",269,289],["ND",580,588],["OH",430,459],["OK",730,749],
    ["OR",970,979],["PA",150,196],["RI",28,29],["SC",290,299],
    ["SD",570,577],["TN",370,385],["TX",750,799],["TX",885,885],
    ["UT",840,847],["VT",50,59],["VA",220,246],["WA",980,994],
    ["WI",530,549],["WV",247,268],["WY",820,831]
  ];
  const matches=[...new Set(ranges.filter(([,a,b])=>n>=a&&n<=b).map(([state])=>state))];
  return matches.length===1?matches[0]:"";
}
function v4FillPartialAddress(parsed,signatureText){
  if(parsed.street&&parsed.city&&parsed.state)return parsed;
  const lines=norm(signatureText).split("\n")
    .map(x=>String(x||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim())
    .filter(Boolean);

  const isSeparator=x=>/^[,;|•·]+$/.test(String(x||"").trim())||/^[-_=]{5,}$/.test(String(x||"").trim());
  const meaningfulBefore=i=>{
    const out=[];
    for(let j=i-1;j>=0&&out.length<4;j--){
      if(!lines[j]||isSeparator(lines[j]))continue;
      out.push(lines[j]);
    }
    return out;
  };
  const meaningfulAfter=i=>{
    const out=[];
    for(let j=i+1;j<lines.length&&out.length<3;j++){
      if(!lines[j]||isSeparator(lines[j]))continue;
      out.push(lines[j]);
    }
    return out;
  };

  // Fragmented Outlook address layout:
  //   255 E. Anderson Street
  //   ,
  //   Idaho Falls
  //   ,
  //   ID 83401
  //   ,
  //   United States
  for(let i=0;i<lines.length;i++){
    const m=lines[i].match(/^([A-Za-z]{2,30})\s+(\d{5}(?:-\d{4})?)$/);
    if(!m)continue;
    const st=structuredStateAbbrev(m[1]);
    if(!st)continue;
    const prev=meaningfulBefore(i);
    const city=prev[0]||"";
    const street=prev[1]||"";
    const streetLike=/\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|place|pl\.?|loop|terrace|ter\.?|highway|hwy\.?|broadway|p\.?o\.?\s*box)\b/i;
    if(street&&city&&/\d/.test(street)&&streetLike.test(street)&&
       /^[A-Za-z][A-Za-z .'-]{1,60}$/.test(city)){
      parsed.street=parsed.street||street.trim();
      parsed.city=parsed.city||city.trim();
      parsed.state=parsed.state||st;
      parsed.postalCode=parsed.postalCode||m[2];
      const after=meaningfulAfter(i);
      if(after.some(x=>/^United States(?: of America)?$/i.test(x))||st)
        parsed.countryOrRegion=parsed.countryOrRegion||"United States";
      if(parsed.street&&parsed.city&&parsed.state)return parsed;
    }
  }

  for(const line of lines){
    if(cleanEmail(line)||structuredPhoneObservations(line).length||structuredWebsiteLike(line))continue;

    // Standard no-ZIP form: 123 Main Street, Orem, UT
    let m=line.match(/^(.+?),\s*([A-Za-z][A-Za-z .'-]{1,60}),\s*([A-Za-z]{2,30})$/);
    if(m){
      const st=structuredStateAbbrev(m[3]);
      if(st&&(/\d/.test(m[1])||/\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|place|pl\.?|loop|terrace|ter\.?|highway|hwy\.?)\b/i.test(m[1]))){
        parsed.street=parsed.street||m[1].trim();
        parsed.city=parsed.city||m[2].trim();
        parsed.state=parsed.state||st;
        parsed.countryOrRegion=parsed.countryOrRegion||"United States";
        return parsed;
      }
    }

    // Western grid-address form without a separator before city:
    // 48 N 1330 W Orem, UT
    m=line.match(/^(\d+\s+(?:N|S|E|W)\s+\d+\s+(?:N|S|E|W))\s+([A-Za-z][A-Za-z .'-]{1,60}),\s*([A-Za-z]{2,30})$/i);
    if(m){
      const st=structuredStateAbbrev(m[3]);
      if(st){
        parsed.street=parsed.street||m[1].trim();
        parsed.city=parsed.city||m[2].trim();
        parsed.state=parsed.state||st;
        parsed.countryOrRegion=parsed.countryOrRegion||"United States";
        return parsed;
      }
    }

    // Street-suffix form with city immediately following the street and only
    // the state separated by a comma.
    m=line.match(/^(.+?\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|place|pl\.?|loop|terrace|ter\.?|highway|hwy\.?))\s+([A-Za-z][A-Za-z .'-]{1,60}),\s*([A-Za-z]{2,30})$/i);
    if(m&&/\d/.test(m[1])){
      const st=structuredStateAbbrev(m[3]);
      if(st){
        parsed.street=parsed.street||m[1].trim();
        parsed.city=parsed.city||m[2].trim();
        parsed.state=parsed.state||st;
        parsed.countryOrRegion=parsed.countryOrRegion||"United States";
        return parsed;
      }
    }
  }
  // Street + city + ZIP without a state. Do not overwrite a complete
  // or conflicting address or choose among several locations.
  if(!parsed.state&&(!parsed.countryOrRegion||parsed.countryOrRegion==="United States")){
    const found=new Map();
    for(const line of lines){
      if(cleanEmail(line)||structuredWebsiteLike(line)||structuredPhoneObservations(line).length)continue;
      const m=line.match(/^(\d+[A-Za-z]?\s+.+?\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|place|pl\.?|loop|terrace|ter\.?|highway|hwy\.?|parkway|pkwy\.?|trail|trl\.?|circle|cir\.?))\s*,?\s+([A-Za-z][A-Za-z .'-]{1,60}?)\s*,?\s+(\d{5}(?:-\d{4})?)$/i);
      if(!m||structuredStateAbbrev(m[2]))continue;
      const loc={street:m[1].trim(),city:m[2].trim(),postalCode:m[3]};
      found.set([loc.street,loc.city,loc.postalCode].join("|").toLowerCase(),loc);
    }
    if(found.size===1){
      const loc=[...found.values()][0];
      const compatible=["street","city","postalCode"].every(k=>!parsed[k]||String(parsed[k]).toLowerCase()===loc[k].toLowerCase());
      if(compatible){
        Object.assign(parsed,loc);
        const usContext=lines.some(l=>/^United States(?: of America)?$/i.test(l))||
          structuredPhoneObservations(signatureText).some(p=>/^\d{10}(?:x\d+)?$/.test(p.value));
        const state=usContext?stateSuggestionFromZip(loc.postalCode):"";
        if(state){
          parsed.state=state;parsed.countryOrRegion="United States";
          parsed._inferredAddress="State "+state+" and United States suggested from ZIP "+loc.postalCode+" and US-style contact details; verify before saving.";
        }
        return parsed;
      }
    }
  }
  // A location may be complete as city + state alone. Treat each delimited
  // piece independently; a website on the same line is not address text.
  // Do not guess among multiple office locations or override a full address.
  if(!parsed.city&&!parsed.state&&(!parsed.countryOrRegion||parsed.countryOrRegion==="United States")){
    const found=new Map();
    for(const line of lines){
      for(const part of structuredDelimitedParts(line)){
        const m=part.match(/^([A-Za-z][A-Za-z .'-]{1,60}),\s*([A-Za-z][A-Za-z .]{1,30})$/);
        if(!m)continue;
        const state=structuredStateAbbrev(m[2]);
        if(!state||v4CredentialList(m[2]).length&&m[2].length>2)continue;
        found.set(m[1].toLowerCase()+"|"+state,{city:m[1].trim(),state});
      }
    }
    if(found.size===1){
      const loc=[...found.values()][0];
      parsed.city=loc.city;parsed.state=loc.state;
      parsed.countryOrRegion=parsed.countryOrRegion||"United States";
    }
  }
  return parsed;
}


function v402NormalizeOfficeKey(value){
  return String(value||"").toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
}

function v402OfficeAddressCandidates(signatureText){
  const lines=norm(v4VisibleSignatureBlock(signatureText)).split("\n")
    .map(x=>String(x||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim());

  const stateNames=Object.keys(US_STATE_NAMES)
    .sort((a,b)=>b.length-a.length)
    .map(x=>x.replace(/ /g,"\\s+"))
    .join("|");
  const commaRx=new RegExp(
    "^(.+?)\\s*,\\s*([A-Za-z][A-Za-z .'-]{1,60})\\s*,?\\s*("+stateNames+"|[A-Z]{2})\\s+(\\d{5}(?:-\\d{4})?)\\s*$",
    "i"
  );
  const suffixRx=new RegExp(
    "^(.+?\\b(?:street|st\\.?|road|rd\\.?|avenue|ave\\.?|boulevard|blvd\\.?|drive|dr\\.?|lane|ln\\.?|way|court|ct\\.?|place|pl\\.?|loop|terrace|ter\\.?|highway|hwy\\.?))\\s+([A-Za-z][A-Za-z .'-]{1,60})\\s*,\\s*("+stateNames+"|[A-Z]{2})\\s+(\\d{5}(?:-\\d{4})?)\\s*$",
    "i"
  );

  const out=[];
  for(let i=0;i<lines.length;i++){
    const line=lines[i];
    if(!line||cleanEmail(line)||structuredPhoneObservations(line).length)continue;
    const parsePart=part=>{
      let m=part.match(commaRx);
      if(!m)m=part.match(suffixRx);
      if(!m)return null;
      const state=structuredStateAbbrev(m[3]);
      if(!state)return null;
      const prefix=m[1].trim().replace(/[,\s]+$/g,"");
      const start=prefix.search(/(?:p\.?o\.?\s*box|\d)/i);
      if(start<0)return null;
      const label=prefix.slice(0,start).trim().replace(/[\s|:;,-]+$/g,"");
      const street=prefix.slice(start).trim().replace(/[,\s]+$/g,"");
      if(!street||!/\d/.test(street))return null;
      return {lineIndex:i,rawLine:line,label,street,city:m[2].trim(),state,postalCode:m[4],countryOrRegion:"United States"};
    };
    const parts=line.split(/\s*\|\s*/);
    const addresses=parts.map(parsePart);
    if(parts.length===2&&addresses.every(Boolean)){
      const [a,b]=addresses,po=x=>/^p\.?o\.?\s*box\b/i.test(x.street);
      if(po(a)!==po(b)&&a.city.toLowerCase()===b.city.toLowerCase()&&a.state===b.state&&a.postalCode===b.postalCode){
        const physical=po(a)?b:a,postal=po(a)?a:b;
        out.push({...physical,label:physical.label||postal.label,street:physical.street+"\n"+postal.street,combined:true});
      }else out.push(...addresses);
    }else{
      const single=parsePart(line);
      if(single)out.push(single);
    }
  }
  return out;
}

function v402BranchContext(signatureText,resolvedName){
  const lines=norm(v4VisibleSignatureBlock(signatureText)).split("\n")
    .map(x=>String(x||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim());

  let nameIndex=-1;
  const surname=nameParts(resolvedName||"").surname||"";
  for(let i=0;i<lines.length;i++){
    const v=lines[i];
    if(!v)continue;
    if(resolvedName&&nameMatchesIdentity(v,resolvedName)){nameIndex=i;break}
    if(surname&&new RegExp("\\b"+surname.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","i").test(v)&&personNameFromLine(v)){
      nameIndex=i;break;
    }
  }

  const start=nameIndex>=0?nameIndex+1:0;
  const end=Math.min(lines.length,start+8);
  for(let i=start;i<end;i++){
    const v=lines[i];
    if(!v)continue;
    const m=v.match(/^(.{2,50}?)\s+(?:Branch|Office|Location)$/i);
    if(m)return {line:v,name:m[1].trim(),key:v402NormalizeOfficeKey(m[1])};
  }
  return {line:"",name:"",key:""};
}

function v402SelectOfficeAddress(parsed,signatureText,resolvedName){
  const candidates=v402OfficeAddressCandidates(signatureText);
  if(candidates.length<2&&!candidates[0]?.combined)return parsed;

  const branch=v402BranchContext(signatureText,resolvedName);
  let selected=null;

  if(branch.key){
    const scored=candidates.map(c=>{
      const lk=v402NormalizeOfficeKey(c.label);
      const ck=v402NormalizeOfficeKey(c.city);
      let score=0;
      if(lk===branch.key)score=100;
      else if(lk&&lk.split(" ").includes(branch.key))score=95;
      else if(lk&&lk.includes(branch.key))score=90;
      else if(ck===branch.key)score=80;
      return {c,score};
    }).sort((a,b)=>b.score-a.score||a.c.lineIndex-b.c.lineIndex);
    if(scored[0]?.score>0)selected=scored[0].c;
  }

  if(!selected)selected=candidates.find(c=>/\bmain\b/i.test(c.label))||null;

  if(!selected&&parsed.street){
    const ps=v402NormalizeOfficeKey(parsed.street);
    selected=candidates.find(c=>v402NormalizeOfficeKey(c.street)===ps)||null;
  }

  if(!selected)selected=candidates[0];

  parsed.street=selected.street;
  parsed.city=selected.city;
  parsed.state=selected.state;
  parsed.postalCode=selected.postalCode;
  parsed.countryOrRegion=selected.countryOrRegion;
  parsed._addressDecision={
    branchLine:branch.line,branchName:branch.name,selected,
    alternatives:candidates.filter(c=>c!==selected)
  };
  return parsed;
}


function v4ContactFromSignature(senderName,senderEmail,signatureText,logoEvidence=null){
  const original=v4VisibleSignatureBlock(signatureText);
  const base=structuredContactFromSignature(senderName,senderEmail,original);
  v4FillPartialAddress(base,original);
  const resolvedName=structuredResolvedName(senderName,original);
  const credentials=v4FindCredentials(norm(original).split("\n").map(line=>logoEvidence?.lines.includes(line.trim())?"":line),resolvedName);

  v402SelectOfficeAddress(base,original,resolvedName);
  v4ResidualTitleCompany(base,original,resolvedName,credentials);

  const np=nameParts(resolvedName||[base.givenName,base.middleName,base.surname].filter(Boolean).join(" "));
  if(np.givenName)base.givenName=np.givenName;
  if(np.middleName)base.middleName=np.middleName;
  if(np.surname)base.surname=np.surname+(credentials.length?", "+credentials.join(", "):"");

  // Only replace a domain-derived placeholder, never an explicit employer.
  if(logoEvidence&&(!base.companyName||[v4CompanyFromDomain(base.email,base.businessHomePage),companyFromDomain(base.email,base.businessHomePage)].some(x=>x&&x.toLowerCase()===base.companyName.toLowerCase()))){
    const key=structuredCompanyLineKey(base.companyName);
    if(!key||!logoEvidence.visibleLines.some(line=>structuredCompanyLineKey(line)===key))base.companyName=logoEvidence.company;
  }
  base.signature=original;
  base.personalNotes=compactSignatureNotes(original);

  let audit=v4AuditSignature(original,base,resolvedName,credentials);
  if(audit.unaccounted.length&&(!base.jobTitle||!base.companyName)){
    v4ResidualTitleCompany(base,original,resolvedName,credentials);
    audit=v4AuditSignature(original,base,resolvedName,credentials);
  }

  base._audit={credentials,recognizedNonField:audit.recognizedNonField,unaccounted:audit.unaccounted,unaccountedText:audit.unaccountedText};
  base._debug={...(base._debug||{}),v4HolisticParser:true,credentials,unaccountedLines:audit.unaccounted};
  return base;
}


function structuredContactFromSignature(senderName,senderEmail,signatureText){
  const sig=cleanSignatureText(signatureText);
  const lines=norm(sig).split("\n")
    .map(x=>String(x||"").replace(/\u00a0/g," ").replace(/\s+/g," ").trim())
    .filter(Boolean);

  const resolvedName=structuredResolvedName(senderName,sig);
  const email=cleanEmail(senderEmail)||cleanEmail(sig);
  const site=website(sig,email);
  const addr=structuredAddress(sig);
  const ph=structuredPhones(sig,addr.countryOrRegion);
  const np=nameParts(resolvedName||"");

  const assigned=new Set();
  let nameLine=-1,companyLine=-1,titleLine=-1;
  let companyValue="",titleValue="";
  const socialNoise=/^(?:ig|instagram|facebook|linkedin|twitter|x)\b/i;

  // Locate the human name line, allowing authoritative full names to map
  // to nickname signatures via the surname.
  for(let i=0;i<lines.length;i++){
    const v=lines[i];
    if(resolvedName&&(v.toLowerCase().startsWith(resolvedName.toLowerCase())||decoratedPrintedIdentity(v)?.name.toLowerCase()===cleanName(resolvedName).toLowerCase())){
      nameLine=i;assigned.add(i);break;
    }
    if(np.surname){
      const rx=new RegExp("\\b"+np.surname.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+"\\b","i");
      if(rx.test(v)&&personNameFromLine(v)){nameLine=i;assigned.add(i);break}
    }
  }

  // Name-line semantics. Handle:
  //   Lana Kozlovskaya | Designer
  //   Susan Johnson | SJ Planning Solutions LLC
  //   Jason Ro | Principal | RA, AIA
  //   Tyson Cox | Sunbelt Rentals, Inc. | Outside sales manager
  if(nameLine>=0){
    const raw=lines[nameLine];
    const pieces=structuredDelimitedParts(raw);
    if(pieces.length>1){
      const rest=pieces.slice(1);
      let companyIdx=-1,best=-1;
      rest.forEach((p,i)=>{
        let score=0;
        if(structuredLegalCompanyEvidence(p))score+=100;
        if(structuredCompanyMatchesDomain(p,email,site))score+=50;
        if(structuredCompanyEvidence(p))score+=10;
        if(score>best){best=score;companyIdx=score>0?i:-1}
      });
      if(companyIdx>=0){
        companyValue=rest[companyIdx];
        const titleParts=rest.filter((_,i)=>i!==companyIdx).filter(structuredPlausibleTitleText);
        if(titleParts.length)titleValue=titleParts.join(" | ");
      }else{
        const titleParts=rest.filter(structuredPlausibleTitleText);
        if(titleParts.length)titleValue=titleParts.join(" | ");
      }
    }else{
      const split=splitNameTitleLine(raw);
      if(split&&split.title&&structuredPlausibleTitleText(split.title))titleValue=split.title;
    }
  }

  // Machine-identifiable lines and location-only office lists are assigned
  // before residual reasoning, so "New York, NY | White Plains, NY" can
  // never become a job title.
  lines.forEach((v,i)=>{
    if(i===nameLine)return;
    if(cleanEmail(v)||structuredPhoneObservations(v).length||structuredWebsiteLike(v))assigned.add(i);
    if(addr.postalCode&&v.includes(addr.postalCode))assigned.add(i);
    if(addr.street&&v.toLowerCase().includes(addr.street.toLowerCase()))assigned.add(i);
    if(socialNoise.test(v)||structuredLocationOnlyLine(v))assigned.add(i);
  });

  // Composite non-name lines. This is the important Eric Zagar case:
  //   Technical Associate | CUONO ENGINEERING, PLLC
  // but preserves brand forms such as:
  //   RO | ROCKETT DESIGN
  for(let i=0;i<lines.length;i++){
    if(i===nameLine||assigned.has(i))continue;
    const v=lines[i],parts=structuredDelimitedParts(v);
    if(parts.length<2)continue;

    const companyParts=[];
    parts.forEach((p,j)=>{
      let score=0;
      if(structuredLegalCompanyEvidence(p))score+=100;
      if(structuredCompanyMatchesDomain(p,email,site))score+=50;
      if(structuredCompanyEvidence(p))score+=10;
      if(score>0)companyParts.push({j,p,score});
    });
    companyParts.sort((a,b)=>b.score-a.score);

    if(companyParts.length){
      const cp=companyParts[0];
      const wholeMatches=structuredCompanyMatchesDomain(v,email,site);
      const otherParts=parts.filter((_,j)=>j!==cp.j);

      // A short brand prefix plus an organization fragment is one company
      // name (e.g. RO | ROCKETT DESIGN), not Title | Company.
      const shortBrand=wholeMatches&&otherParts.length&&otherParts.every(x=>x.length<=4&&!/\s/.test(x));
      if(!companyValue)companyValue=shortBrand?v:cp.p;
      if(!titleValue&&!shortBrand){
        const tp=otherParts.filter(structuredPlausibleTitleText);
        if(tp.length)titleValue=tp.join(" | ");
      }
      companyLine=i;assigned.add(i);
    }
  }

  // Legacy title recognition is accepted only if it is not a location or
  // company line. This helps same-line name/title cases such as Alex/E1.
  if(!titleValue){
    const legacyTitle=title(sig,resolvedName)||"";
    if(legacyTitle&&structuredPlausibleTitleText(legacyTitle)&&
       !structuredLocationOnlyLine(legacyTitle)&&
       !structuredCompanyEvidence(legacyTitle)&&
       !structuredCompanyMatchesDomain(legacyTitle,email,site)){
      titleValue=legacyTitle;
    }
  }

  // Company pass: exact domain agreement first, then organization evidence.
  if(!companyValue){
    const cc=[];
    for(let i=0;i<lines.length;i++){
      if(i===nameLine||assigned.has(i)||i===titleLine)continue;
      const v=lines[i];
      if(!v||isClosingPhrase(v)||cleanEmail(v)||structuredPhoneObservations(v).length||
         structuredWebsiteLike(v)||socialNoise.test(v)||structuredLocationOnlyLine(v))continue;
      if(/\d{5}(?:-\d{4})?/.test(v)||/\b(?:street|st\.?|road|rd\.?|avenue|ave\.?|boulevard|blvd\.?|drive|dr\.?|lane|ln\.?|way|court|ct\.?|broadway|suite|ste\.?|p\.?o\.?\s*box)\b/i.test(v))continue;
      let score=0;
      if(structuredLegalCompanyEvidence(v))score+=100;
      if(structuredCompanyMatchesDomain(v,email,site))score+=50;
      if(structuredCompanyEvidence(v))score+=10;
      if(v===v.toUpperCase()&&v.split(/\s+/).length>=2)score+=2;
      if(nameLine>=0&&i>nameLine&&i<=nameLine+3)score+=1;
      if(score>0)cc.push({i,v,score});
    }
    cc.sort((a,b)=>b.score-a.score||a.i-b.i);
    if(cc.length){
      companyValue=cc[0].v;companyLine=cc[0].i;assigned.add(companyLine);
    }
  }

  // Mark exact standalone title/company lines as assigned.
  if(titleValue){
    for(let i=0;i<lines.length;i++){
      if(i===nameLine)continue;
      if(lines[i].toLowerCase()===titleValue.toLowerCase()){
        titleLine=i;assigned.add(i);break;
      }
    }
  }
  if(companyValue&&companyLine<0){
    for(let i=0;i<lines.length;i++){
      if(i===nameLine)continue;
      if(lines[i].toLowerCase()===companyValue.toLowerCase()){
        companyLine=i;assigned.add(i);break;
      }
    }
  }

  // SECOND PASS: inspect every unexplained line for a missing title.
  // Unassigned text is evidence, not something to silently discard.
  if(!titleValue){
    const tc=[];
    for(let i=0;i<lines.length;i++){
      if(assigned.has(i)||i===companyLine||i===nameLine)continue;
      const v=lines[i];
      if(!structuredPlausibleTitleText(v))continue;
      if(structuredCompanyMatchesDomain(v,email,site)||structuredCompanyEvidence(v))continue;
      let score=1;
      if(nameLine>=0&&i>nameLine)score+=2;
      if(companyLine>=0&&i<companyLine)score+=4;
      if(i<=2)score+=1;
      tc.push({i,v,score});
    }
    tc.sort((a,b)=>b.score-a.score||a.i-b.i);
    if(tc.length){
      titleValue=tc[0].v;titleLine=tc[0].i;assigned.add(titleLine);
    }
  }

  // THIRD PASS: inspect remaining unexplained text for company identity.
  if(!companyValue){
    const cc=[];
    for(let i=0;i<lines.length;i++){
      if(assigned.has(i)||i===nameLine||i===titleLine)continue;
      const v=lines[i];
      if(!structuredPlausibleTitleText(v))continue;
      let score=0;
      if(structuredLegalCompanyEvidence(v))score+=100;
      if(structuredCompanyMatchesDomain(v,email,site))score+=50;
      if(structuredCompanyEvidence(v))score+=10;
      if(titleLine>=0&&i>titleLine&&i<=titleLine+2)score+=2;
      if(nameLine>=0&&i>nameLine&&i<=nameLine+3)score+=1;
      if(score>0)cc.push({i,v,score});
    }
    cc.sort((a,b)=>b.score-a.score||a.i-b.i);
    if(cc.length){
      companyValue=cc[0].v;companyLine=cc[0].i;assigned.add(companyLine);
    }
  }

  companyValue=companyValue||companyFromDomain(email,site)||"";

  const result=Object.assign({},nameParts(resolvedName),{
    companyName:companyValue,
    jobTitle:String(titleValue||"").replace(/^[-|•·—–\s]+|[-|•·—–\s]+$/g,"").trim(),
    email
  },ph,{businessHomePage:site},addr,{signature:sig,personalNotes:sig});

  result._debug={
    structuredParser:true,
    unassignedLines:lines.filter((_,i)=>!assigned.has(i))
  };
  return result;
}

function sameEmail(a,b){return cleanEmail(a)&&cleanEmail(a)===cleanEmail(b)}
function cleanSignatureText(sig){
  const cleanLine=line=>{
    let v=String(line||"").replace(/[\u00ad\u200b-\u200d\ufeff]/g,"").trim();
    if(!v)return "";
    if(/^(?:https?:\/\/)?[^\s]+\.(?:png|jpe?g|gif|svg|webp|bmp|ico)(?:[?#].*)?$/i.test(v))return "";
    if(/^cid:|^data:image/i.test(v))return "";
    v=v.replace(/<https?:\/\/[^>]*(?:urldefense\.proofpoint\.com|safelinks\.protection\.outlook\.com)[^>]*>/ig," ");
    v=v.replace(/https?:\/\/[^\s]*(?:urldefense\.proofpoint\.com|safelinks\.protection\.outlook\.com)[^\s]*/ig," ");
    v=v.replace(/<mailto:[^>]+>/ig," ");
    v=v.replace(/\s+/g," ").trim();
    if(/(?:google\.[^/]+\/maps|maps\.google\.|maps\.apple\.|bing\.com\/maps|goo\.gl\/maps)/i.test(v)&&!cleanEmail(v))return "";
    return v;
  };
  let lines=norm(sig).split("\n").map(cleanLine).filter(Boolean);
  while(lines.length&&isClosingPhrase(lines[0]))lines.shift();
  return lines.join("\n");
}

// -----------------------------------------------------------------------------
// Stage 1: immutable signature capture
// -----------------------------------------------------------------------------
// A captured block is the source of truth for both Notes and all downstream
// parsing.  Field detection is deliberately forbidden from changing the block.

// Find signature owners from the visible block, not just the From header.
// Some Outlook plain-text bodies split a visually single-line name across
// separated first/last-name lines. Evidence from title/company/email is required.

function nameMatchesIdentity(line,identityName){
  const raw=cleanName(signatureNameFromLine(line)||personNameFromLine(line)||"");
  const wanted=cleanName(identityName||"");
  if(!raw||!wanted)return false;
  const tokens=v=>String(v||"").toLowerCase().match(/[a-z0-9]+/g)||[];
  const a=tokens(raw),b=tokens(wanted);
  if(a.join(" ")===b.join(" "))return true;

  // Outlook/Exchange frequently exposes directory names as "Last First".
  // Name order is therefore not authoritative metadata.  Match the same visible
  // name tokens regardless of order, while tolerating a middle initial on one side.
  const significant=x=>x.filter(t=>t.length>1);
  const as=significant(a),bs=significant(b);
  const aset=new Set(as),bset=new Set(bs);
  if(as.length>=2&&bs.length>=2&&as.every(t=>bset.has(t))&&bs.every(t=>aset.has(t)))return true;
  if(as.length>=2&&bs.length>=2&&(as.every(t=>bset.has(t))||bs.every(t=>aset.has(t))))return true;
  return false;
}

function referralLineText(v){
  return String(v||"")
    .replace(/[\u00ad\u200b-\u200d\ufeff]/g,"")
    .replace(/\u00a0/g," ")
    .replace(/\s+/g," ")
    .trim();
}

function referralEmailLine(line){
  const raw=referralLineText(line);
  const email=cleanEmail(raw);
  if(!email)return "";
  const residue=raw.replace(new RegExp(email.replace(/[.*+?^${}()|[\]\\]/g,"\\$&"),"i"),"")
    .replace(/^(?:e|email)\s*[:\-]?\s*/i,"")
    .replace(/[<>\s]/g,"");
  return residue?"":email;
}

function referralPersonPhoneLine(line){
  const raw=referralLineText(line);
  // Conservative form: "First Last: phone".  At least two name tokens.
  const m=raw.match(/^([A-Z][A-Za-z'’.\-]+(?:\s+(?:[A-Z]\.?|[A-Z][A-Za-z'’.\-]+)){1,4})\s*:\s*(.+)$/);
  if(!m)return null;

  const name=cleanName(m[1]);
  const phone=phoneForOutlook(m[2]);
  const digitsOnly=phone.replace(/\D/g,"");
  if(!looksLikePersonName(name)||digitsOnly.length<10||digitsOnly.length>15)return null;
  return {name,phone};
}

function plausibleReferralCompanyLine(line){
  const raw=referralLineText(line);
  if(!raw||raw.length<2||raw.length>80)return false;
  if(cleanEmail(raw)||/^https?:|^www\./i.test(raw)||/\d{3}[\s().\-]\d{3}/.test(raw))return false;
  if(/^\s*(?:from|sent|to|cc|bcc|subject)\s*:/i.test(raw))return false;
  if(isClosingPhrase(raw))return false;
  if(/[!?]$/.test(raw))return false;
  if(raw.split(/\s+/).length>8)return false;
  if(/^(?:hi|hello|dear|thanks?|thank you|regards?|best|references?|please|attached|updated|talk|worked|yes|no)\b/i.test(raw))return false;
  return /[A-Za-z]/.test(raw);
}

function nextReferralNonblank(lines,start,maxLook=4){
  for(let i=start;i<Math.min(lines.length,start+maxLook);i++){
    if(referralLineText(lines[i]))return i;
  }
  return -1;
}

function referredContactCandidates(body,myEmail){
  const lines=norm(body).split("\n");
  const out=[];

  for(let i=0;i<lines.length;i++){
    const company=referralLineText(lines[i]);
    if(!plausibleReferralCompanyLine(company))continue;

    const personIdx=nextReferralNonblank(lines,i+1,4);
    if(personIdx<0)continue;
    const pp=referralPersonPhoneLine(lines[personIdx]);
    if(!pp)continue;

    const emailIdx=nextReferralNonblank(lines,personIdx+1,4);
    if(emailIdx<0)continue;
    const email=referralEmailLine(lines[emailIdx]);
    if(!email||sameEmail(email,myEmail))continue;

    // Keep this deliberately narrow: the three logical lines are the complete
    // referred-contact block. Do not infer title, address, or homepage.
    const block=[company,referralLineText(lines[personIdx]),referralLineText(lines[emailIdx])].join("\n");
    const np=nameParts(pp.name);
    const parsed={
      givenName:np.givenName,
      middleName:np.middleName,
      surname:np.surname,
      companyName:company,
      jobTitle:"",
      email,
      businessPhone:pp.phone,
      mobilePhone:"",
      businessFax:"",
      businessHomePage:"",
      street:"",
      city:"",
      state:"",
      postalCode:"",
      countryOrRegion:"",
      signature:block,
      personalNotes:block,
      _debug:{source:"Contact information found in message",referralContact:true}
    };

    out.push({
      score:100,
      name:pp.name,
      email,
      text:block,
      parsed,
      candidateType:"referral",
      physicalOccurrence:true,
      occurrenceKey:`referral:${i}:${personIdx}:${emailIdx}`,
      globalStart:i,
      globalEnd:emailIdx
    });
  }

  return out;
}

function candidateOccurrenceLabels(items){
  const totals=new Map();for(const c of items){const k=cleanEmail(c.email)||String(c.name||"").toLowerCase();totals.set(k,(totals.get(k)||0)+1)}
  const seen=new Map();return items.map(c=>{const k=cleanEmail(c.email)||String(c.name||"").toLowerCase();const n=(seen.get(k)||0)+1;seen.set(k,n);return{n,total:totals.get(k)||1}});
}

function renderCandidates(){
  const box=$("candidates");box.innerHTML="";const labels=candidateOccurrenceLabels(candidates);
  candidates.forEach((c,i)=>{
    const lab=labels[i];
    const occ=c.candidateType==="referral"
      ? `<div class="muted">Contact information found in message</div>`
      : (lab.total>1?`<div class="muted">Signature occurrence ${lab.n} of ${lab.total}</div>`:`<div class="muted">Signature occurrence</div>`);
    const el=document.createElement("div");el.className="candidate";
    el.innerHTML=`<div class="candidate-head"><input type="checkbox" data-candidate="${i}"><div><div class="candidate-name">${html(c.name||"Unknown sender")}</div><div class="muted">${html(c.email||"No email found")}</div>${occ}${c.discovery?.alignmentUncertain?`<div class="muted">Position could not be confirmed across email representations — verify this occurrence.</div>`:""}${c.discoveryKind==="image"?`<div class="muted">Image signature — preliminary OCR</div>`:c.discoveryKind==="hybrid"?`<div class="muted">Text and image — preliminary OCR</div>`:c.discoveryKind==="possible-image"?`<div class="muted">Possible image signature — unreadable</div>`:""}</div></div><div class="preview">${html(c.text||"No contact block confidently found")}</div>`;
    const cb=el.querySelector('input[data-candidate]');cb.addEventListener("change",()=>{if(!cb.checked)return;document.querySelectorAll('input[data-candidate]').forEach(x=>{if(x!==cb)x.checked=false})});box.appendChild(el)
  });
  $("candidateSection").hidden=false
}
function html(s){return String(s||"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;","'":"&#39;"}[c]))}

function diagnosticRows(parsed){
  const vals=[
    ["Company",parsed.companyName],["Job title",parsed.jobTitle],["Business / Office",parsed.businessPhone],["Mobile",parsed.mobilePhone],["Fax",parsed.businessFax],
    ["Street",parsed.street],["City",parsed.city],["State",parsed.state],["ZIP",parsed.postalCode],["Country inferred",parsed.countryOrRegion]
  ];
  return vals.map(([l,v])=>`<div class="diag-row"><b>${html(l)}</b><span>${html(v||"(not detected)")}</span></div>`).join("");
}
function diagnosticPanel(parsed){
  const d=parsed._debug||{};
  return `<details class="diagnostic"><summary>Show diagnostic</summary><div class="diag-source">Source used: ${html(d.source||"email signature")}</div>${diagnosticRows(parsed)}<div class="diag-block"><b>Signature text used for Notes</b><pre>${html(parsed.signature||"(none)")}</pre></div>${d.htmlSignature&&d.textSignature&&d.htmlSignature!==d.textSignature?`<div class="diag-block"><b>HTML signature candidate</b><pre>${html(d.htmlSignature)}</pre><b>Plain-text signature candidate</b><pre>${html(d.textSignature)}</pre></div>`:""}</details>`;
}






function signatureDiscoveryText(body){
  return norm(body).split("\n").map(line=>{
    let v=String(line||"");
    v=v.replace(/\s*<\s*(?:https?:\/\/|mailto:|tel:)[^>\r\n]*>\s*/gi," ");
    v=v.replace(/\[([^\]]+)\]\((?:https?:\/\/|mailto:|tel:)[^)]+\)/gi,"$1");
    v=v.replace(/\s*\(\s*(?:https?:\/\/|mailto:|tel:)[^)\r\n]*\)\s*/gi," ");
    return v.replace(/[ \t]+$/g,"");
  }).join("\n");
}

// Normal workflow uses the accepted Step 1A occurrence list. Do not parse
// fields until a single signature has been selected.
let step1aScanBusy=false,step1aCompareBusy=false;
function step1aCandidates(result,item,own){
  return result.choices.map(choice=>{
    const text=String(choice.preview||"");
    const duplicateIds=new Set(choice.duplicateOccurrenceIds||[]);
    const duplicateSources=(result.occurrences||[]).filter(o=>o.id!==choice.id&&duplicateIds.has(o.id)).map(o=>({discovery:o,sourceRows:o.sourceRows||result.rows||[]}));
    return {
      name:choice.label||"Unidentified signature",email:cleanEmail(text),text,
      candidateType:choice.id.startsWith("referral:")?"referral":"signature",
      discoveryKind:choice.kind,occurrenceKey:choice.id,physicalOccurrence:true,
      discovery:choice,duplicateSources,sourceRows:choice.sourceRows||result.rows||[],sourceImages:result.images.filter(im=>(choice.imageIds||[]).includes(im.id)),
      sourceItemId:item.itemId||"",sourceSender:{name:item.from?.displayName||"",email:item.from?.emailAddress||""},ownEmail:own.ownEmail||""
    };
  });
}
// Assemble the selected occurrence using its detailed OCR results when available.
function step1aSelectedText(c){
  if(c.discoveryKind==="possible-image")throw new Error("The original signature image could not be read. Scan again or use a readable original email before creating this contact.");
  const visible=String(c.text||"");
  if(c.discoveryKind==="image"){
    const selected=c.sourceImages.map(im=>im.text??im.discoveryText??"").filter(t=>String(t).trim());
    return selected.length?selected.join("\n"):visible;
  }
  if(c.discoveryKind!=="hybrid")return visible;
  // Merge only the associated graphics. Place new OCR lines near their row
  // positions where the visible lines can be mapped unambiguously.
  const lines=visible.split("\n"),key=v=>String(v||"").replace(/\u00a0/g," ").trim().replace(/\s+/g," ").toLowerCase();
  const seen=new Set(lines.map(key).filter(Boolean));
  const slots=new Map();
  const positions=[];let cursor=c.discovery.start;
  for(const line of lines){
    let found=-1;
    for(let p=cursor;p<=c.discovery.end;p++){
      if(key(c.sourceRows[p])===key(line)){found=p;cursor=p+1;break;}
    }
    positions.push(found);
  }
  for(const im of c.sourceImages){
    const ix=positions.findIndex(p=>p>=im.position);
    const slot=ix<0?lines.length:ix;
    if(!slots.has(slot))slots.set(slot,[]);
    for(const line of String(im.text??im.discoveryText??"").split(/\r?\n/)){
      const k=key(line);if(!k||seen.has(k))continue;seen.add(k);slots.get(slot).push(line.trim());
    }
  }
  const out=[];for(let i=0;i<=lines.length;i++){out.push(...(slots.get(i)||[]));if(i<lines.length)out.push(lines[i]);}
  return out.join("\n");
}
// The printed name is authoritative. A different sender first name is
// corroborated by the nearby valediction, surname and explicit business domain.
// Resolve the sender of this physical message, not the sender of the outer
// email. A new quoted header without an address clears the preceding source.
function signatureMessageSender(rows,start,current){
  if(!Number.isInteger(start)||start<0)return {sender:current||{},segmentStart:0};
  let sender=current||{},segmentStart=0;
  for(let i=0;i<Math.min(start,rows.length);i++){
    const line=String(rows[i]||"").trim().replace(/^>\s*/,"");
    const from=line.match(/^From:\s*(.*)$/i);
    const quote=/^On .{1,500}wrote:\s*$/i.test(line);
    if(from||quote){
      let value=from?from[1]:line;
      // Some Outlook representations wrap From, display name and address.
      if(from&&!cleanEmail(value)){
        for(let j=i+1;j<Math.min(start,i+5);j++){
          const next=String(rows[j]||"").trim();
          if(!next)continue;
          if(/^(?:From|Sent|Date|To|Cc|Bcc|Subject):/i.test(next))break;
          if(!value||cleanEmail(next)){value+=" "+next;if(cleanEmail(value))break;}
          else break;
        }
      }
      const email=cleanEmail(value);
      const name=from?value.split("<")[0].replace(email,"").trim():"";
      sender={name,email};segmentStart=i+1;
    }else if(/^[-_ ]{3,}(?:original|forwarded) message/i.test(line)){
      sender={};segmentStart=i+1;
    }else if(/^(?:Sent|Date):\s/i.test(line)&&segmentStart===0){
      sender={};segmentStart=i+1;
    }
  }
  return {sender,segmentStart};
}
function signatureNameKey(v){
  return cleanName(v||"").normalize("NFKD").replace(/\p{M}/gu,"").toLowerCase().replace(/[^a-z0-9]/g,"");
}
function senderLocalMatchesName(visibleIdentity,sender){
  const email=cleanEmail(sender?.email),np=nameParts(visibleIdentity||""),sp=nameParts(sender?.name||"");
  const key=signatureNameKey,first=key(np.givenName),last=key(np.surname),middle=key(np.middleName);
  if(!email||!first||!last)return false;
  const local=key(email.split("@")[0].split("+")[0]);
  if(!local)return false;
  const sf=key(sp.givenName),sl=key(sp.surname);
  const sameDisplay=(sf===first&&sl===last)||key(sender?.name)===key(visibleIdentity);
  const initials=String(np.middleName||"").split(/\s+/).map(w=>key(w)[0]||"").join("");
  const strong=new Set([first+last,first[0]+last,last+first,last+first[0],first+middle+last,first+initials+last,first[0]+initials+last]);
  // Partial matches on just one component need corroboration by the display
  // name. A shared domain or a coincidental first initial is insufficient.
  if(sameDisplay&&(local===first||local===last||local===first+last[0]||local===last[0]+first||strong.has(local)))return true;
  if(!strong.has(local))return false;
  // A different named person in the From field outweighs a similar mailbox
  // identifier. A blank or mailbox-only display name can use strong evidence.
  // A shortened or informal given name may differ from the printed one.
  // Permit this only with the same surname, a shared three-letter given-name
  // prefix and an independently strong mailbox-name pattern.
  const compatibleGiven=sf.length>=3&&first.length>=3&&sf.slice(0,3)===first.slice(0,3);
  if(sf&&sl&&looksLikePersonName(cleanName(sender?.name||""))&&!sameDisplay&&!(sl===last&&compatibleGiven))return false;
  return true;
}
function selectedSenderEmail(c,visibleIdentity,sourceBlock){
  if(!visibleIdentity)return "";
  const matches=new Set(),key=signatureNameKey;
  const sources=[{discovery:c.discovery,sourceRows:c.sourceRows},...(c.duplicateSources||[])];
  for(const source of sources){
    if(source.discovery?.alignmentUncertain||source.discovery?.representation==="inline image — position unknown")continue;
    const rows=source.sourceRows||[],start=source.discovery?.start;
    const {sender,segmentStart}=signatureMessageSender(rows,start,c.sourceSender);
    const email=cleanEmail(sender?.email);
    if(!email)continue;
    if(senderLocalMatchesName(visibleIdentity,sender)){matches.add(email);continue;}
    // Preserve the independently corroborated sign-off/alias case. Do not
    // use a sign-off to attribute an image referral to the message sender.
    if(c.discoveryKind==="image"||c.discoveryKind==="hybrid")continue;
    const a=nameParts(visibleIdentity),b=nameParts(sender?.name||"");
    if(!a.surname||!b.surname||key(a.surname)!==key(b.surname)||!a.givenName||!b.givenName||!Number.isInteger(start)||start<=segmentStart)continue;
    const prior=rows.slice(segmentStart,start).map(x=>String(x||"").trim()).filter(Boolean).slice(-4);
    if(key(prior.at(-1))!==key(b.givenName)||!prior.slice(0,-1).some(x=>/^(?:thanks|thank you|regards|kind regards|best regards|best|sincerely|cheers)[!,. ]*$/i.test(x)))continue;
    const host=website(sourceBlock,"").match(/^https?:\/\/(?:www\.)?([^/:?#]+)/i)?.[1]?.toLowerCase()||"";
    if(host&&host===email.split("@")[1])matches.add(email);
  }
  // Exact duplicate signatures can occur under different senders. Never
  // choose between two different equally corroborated email addresses.
  return matches.size===1?[...matches][0]:"";
}
// A selected hybrid logo may corroborate an organization name by exact
// domain initials. Do not interpret these graphic-only words as credentials.
function selectedLogoEvidence(c,email){
  if(c.discoveryKind!=="hybrid"||!email)return null;
  const domain=email.split("@")[1]||"";
  const stem=domain.split(".")[0].split("-")[0].toLowerCase();
  if(!/^[a-z]{3,6}$/.test(stem)||/^(?:gmail|outlook|hotmail|icloud|yahoo|aol|protonmail|live)$/.test(stem))return null;
  const visibleLines=String(c.text||"").split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  const found=[];
  for(const im of c.sourceImages||[]){
    const lines=String(im.text||"").split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
    const words=lines.join(" ").split(/\s+/);
    if(im.status!=="detailed"||words.length<3||words.length>6||!words.every(w=>/^[A-Za-z]{2,30}$/.test(w)))continue;
    if(words.map(w=>w[0].toLowerCase()).join("")!==stem)continue;
    const company=words.map(w=>w===w.toUpperCase()?w[0]+w.slice(1).toLowerCase():w).join(" ");
    found.push({company,visibleLines,lines:lines.filter(line=>!visibleLines.includes(line))});
  }
  return found.length===1?found[0]:null;
}
function step1aPrepareSelected(c){
  const sourceBlock=step1aSelectedText(c);
  if(!sourceBlock.trim())throw new Error("No readable signature text is available for this occurrence.");
  const isImage=c.discoveryKind==="image"||c.discoveryKind==="hybrid";
  if(c.candidateType==="referral"&&!isImage){
    const refs=referredContactCandidates(sourceBlock,c.ownEmail);
    if(refs.length===1){const match=refs[0];return {...c,name:match.name,email:match.email,text:sourceBlock,parsed:{...match.parsed,signature:sourceBlock,personalNotes:compactSignatureNotes(sourceBlock)}};}
  }
  const selectedLines=sourceBlock.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
  // Credential-bearing visible identity outranks the preliminary label.
  // Do not interpret a title by itself as a person's name.
  const credentialName=selectedLines.map(credentialIdentity).find(Boolean)||"";
  const candidateName=standaloneRole(c.name)? "":personNameFromLine(c.name||"");
  // A preliminary label may have been derived from an inferior OCR pass.
  // Use the selected transcription as the identity source for image-only
  // signatures; never import the email sender's identity.
  const imageName=c.discoveryKind==="image"
    ? (inferPersonName(sourceBlock)||personNameFromLine(selectedLines[0]||""))
    : "";
  const visibleIdentity=credentialName||(c.discoveryKind==="image"?imageName:candidateName||inferPersonName(sourceBlock))||"";
  let email=cleanEmail(sourceBlock);
  // Use the selected occurrence’s message sender only after visible name
  // identification, and only if the signature contains no printed email.
  let emailFromSender=false;
  if(!email&&(!isImage||(c.sourceImages||[]).length>0&&c.sourceImages.every(im=>im.status==="detailed"))){email=selectedSenderEmail(c,visibleIdentity,sourceBlock);emailFromSender=!!email;}
  const parsed=v4ContactFromSignature(visibleIdentity,email,sourceBlock,selectedLogoEvidence(c,email));
  if(emailFromSender)parsed._emailSource="Email supplied from the matching From address of this message in the chain, not printed in the signature; verify before saving.";
  parsed.signature=sourceBlock;parsed.personalNotes=compactSignatureNotes(sourceBlock);
  parsed._debug={...(parsed._debug||{}),source:isImage?"Selected occurrence; Step 1B OCR":"Selected Step 1A text occurrence"};
  if(isImage){
    const images=c.sourceImages||[];
    parsed._preliminaryOcr=!images.length||images.some(im=>im.status!=="detailed");
    parsed._selectedOcr=true;
    parsed._ocrIssues=[...new Set(images.flatMap(im=>im.issues||[]))];
    if(!visibleIdentity){
      parsed.givenName="";parsed.middleName="";parsed.surname="";
      parsed._ocrIssues.push("Name could not be confidently identified from the selected signature; verify it manually.");
    }
  }
  return {...c,name:visibleIdentity||c.name,email:parsed.email||email,text:sourceBlock,parsed};
}
async function scan(){
  if(step1aScanBusy||step1aCompareBusy)return;
  step1aScanBusy=true;
  try{
    status("Reading the current email chain…");
    $("reviewSection").hidden=true;$("candidateSection").hidden=true;
    $("compareSelected").disabled=true;candidates=[];window.__reviewItems=[];
    const item=Office.context.mailbox.item;
    if(!item||item.itemType!==Office.MailboxEnums.ItemType.Message)throw new Error("Open or select an email message first.");
    const profile=Office.context.mailbox.userProfile||{};
    const own={ownEmail:profile.emailAddress||"",ownName:profile.displayName||""};
    if(!window.Step1AOutlook?.discoverItem)throw new Error("Signature discovery did not load. Reopen the add-in.");
    const result=await window.Step1AOutlook.discoverItem(item,own,msg=>status(msg));
    const current=Office.context.mailbox.item;
    if(item.itemId&&current?.itemId&&item.itemId!==current.itemId)throw new Error("The open email changed. Scan again.");
    candidates=step1aCandidates(result,item,own);
    renderCandidates();
    const unread=result.images.filter(im=>im.status==="unread"||im.status==="unavailable").length;
    const warning=unread?" "+unread+" embedded image(s) could not be read; some signatures may be missing.":"";
    const plain=result.bodySource==="plain text"?" Outlook returned only plain text. Image positions may be incomplete.":"";
    const excluded=Math.max(0,(result.occurrences?.length??candidates.length)-candidates.length);
    const dedup=excluded?" ("+excluded+" identical duplicate"+(excluded===1?"":"s")+" excluded)":"";
    status("Found "+candidates.length+" distinct contact choice"+(candidates.length===1?"":"s")+dedup+". Select one to process."+warning+plain+(result.images.some(im=>im.unplaced)?" Some inline images could not be located within the message.":""),candidates.length?"ok":"error");
  }catch(e){status(e.message||String(e),"error");$("candidateSection").hidden=false;renderCandidates();}
  finally{step1aScanBusy=false;$("compareSelected").disabled=!candidates.length;}
}
const APP_CLIENT_ID="aaaad2a2-1ca4-4d45-8b8d-21c56f2c4137";
function clientId(){return APP_CLIENT_ID}
function showAuthSetup(){$("authSetup").hidden=true;$("clientId").value=APP_CLIENT_ID}
async function initMsal(){const id=clientId();if(!id)throw new Error("Microsoft Contacts access is not configured yet. Enter the Application (client) ID first.");if(!msalInstance){msalInstance=await createNestablePublicClientApplication({auth:{clientId:id,authority:"https://login.microsoftonline.com/common"},cache:{cacheLocation:"localStorage"}})}return msalInstance}
async function accessToken(){const pca=await initMsal();const request={scopes:GRAPH_SCOPES,loginHint:Office.context.mailbox.userProfile.emailAddress};try{return (await pca.acquireTokenSilent(request)).accessToken}catch(err){if(err instanceof InteractionRequiredAuthError || /interaction|consent|login/i.test(String(err?.errorCode||err?.message||err))){return (await pca.acquireTokenPopup(request)).accessToken}throw err}}
async function graph(path,opts={}){const token=await accessToken();const r=await fetch("https://graph.microsoft.com/v1.0"+path,{...opts,headers:{Authorization:`Bearer ${token}`,"Content-Type":"application/json",...(opts.headers||{})}});if(!r.ok){const t=await r.text();throw new Error(`Microsoft Contacts error ${r.status}: ${t.slice(0,350)}`)}if(r.status===204)return null;return r.json()}
async function loadContacts(){let url="/me/contacts?$top=250&$select=id,displayName,givenName,middleName,surname,companyName,jobTitle,emailAddresses,businessPhones,mobilePhone,businessHomePage,businessAddress,homeAddress,otherAddress,personalNotes";const all=[];while(url){const data=await graph(url.replace("https://graph.microsoft.com/v1.0",""));all.push(...(data.value||[]));url=data["@odata.nextLink"]||""}return all}
function n(s){return String(s||"").trim().toLowerCase().replace(/[^a-z0-9]+/g," ").trim()}
function digits(s){return String(s||"").replace(/\D/g,"").slice(-10)}
function addressHasData(a){return !!(a&&(a.street||a.city||a.state||a.postalCode||a.countryOrRegion))}
function preferredExistingAddress(c){
  if(addressHasData(c.businessAddress))return {a:c.businessAddress,type:"Business"};
  if(addressHasData(c.homeAddress))return {a:c.homeAddress,type:"Home"};
  if(addressHasData(c.otherAddress))return {a:c.otherAddress,type:"Other"};
  return {a:{},type:""};
}
function existingFlat(c){const pref=preferredExistingAddress(c),a=pref.a||{};return{givenName:c.givenName||"",middleName:c.middleName||"",surname:c.surname||"",companyName:c.companyName||"",jobTitle:c.jobTitle||"",email:(c.emailAddresses?.[0]?.address)||"",businessPhone:(c.businessPhones?.[0])||"",mobilePhone:c.mobilePhone||"",businessFax:"",businessHomePage:c.businessHomePage||"",street:a.street||"",city:a.city||"",state:a.state||"",postalCode:a.postalCode||"",countryOrRegion:a.countryOrRegion||"",personalNotes:c.personalNotes||"",_addressType:pref.type,_allBusinessPhones:(c.businessPhones||[]).join(" | ")}}
function matchContact(p){const email=n(p.email);if(email){const m=graphContacts.find(c=>(c.emailAddresses||[]).some(e=>n(e.address)===email));if(m)return{contact:m,confidence:"Exact email"}}
  const full=n([p.givenName,p.middleName,p.surname].filter(Boolean).join(" "));const companyN=n(p.companyName);const ph=[digits(p.businessPhone),digits(p.mobilePhone)].filter(Boolean);
  const candidates2=graphContacts.filter(c=>{const f=n([c.givenName,c.middleName,c.surname].filter(Boolean).join(" "));if(!full||f!==full)return false;const cf=n(c.companyName);if(companyN&&cf&&companyN===cf)return true;const cp=[...(c.businessPhones||[]),c.mobilePhone||""].map(digits).filter(Boolean);return ph.some(x=>cp.includes(x))});
  return candidates2.length===1?{contact:candidates2[0],confidence:"Name + company/phone"}:null}
function fieldDiffs(parsed,existing){const out=[];for(const [key,label] of Object.entries(FIELD_META)){const nv=(parsed[key]||"").trim(),ov=(existing[key]||"").trim();if(!nv)continue;if(n(nv)===n(ov))continue;out.push({key,label,old:ov,new:nv,defaultChecked:!ov})}return out}
function graphPayload(p,keys=null,existing=null){const use=k=>!keys||keys.has(k);const o={};if(use("givenName"))o.givenName=p.givenName||"";if(use("middleName"))o.middleName=p.middleName||"";if(use("surname"))o.surname=p.surname||"";if(use("companyName"))o.companyName=p.companyName||"";if(use("jobTitle"))o.jobTitle=p.jobTitle||"";if(use("email")&&p.email)o.emailAddresses=[{address:p.email,name:[p.givenName,p.surname].filter(Boolean).join(" ")||p.email}];if(use("businessPhone")&&p.businessPhone)o.businessPhones=[phoneForOutlook(p.businessPhone)];if(use("mobilePhone")&&p.mobilePhone)o.mobilePhone=phoneForOutlook(p.mobilePhone);if(use("businessHomePage")&&p.businessHomePage)o.businessHomePage=p.businessHomePage;if(use("personalNotes"))o.personalNotes=p.personalNotes||"";
  const addrNames=["street","city","state","postalCode","countryOrRegion"];
  const addressKeys=addrNames.filter(use);
  if(addressKeys.length){const base=existing||{};o.businessAddress={};for(const k of addrNames)o.businessAddress[k]=(use(k)&&p[k])?p[k]:(base[k]||"");}
  return o}
function editableFields(p,idx,existing=null){
  return `<div class="grid">${Object.entries(FIELD_META).map(([k,l])=>{
    const initial=(p[k]||"");
    if(k==="personalNotes")return `<div class="field full notes-field"><div class="notes-label-row"><label>${html(l)} <span class="muted">— editable before saving</span></label><div class="notes-actions"><button type="button" class="mini-btn" data-notes-action="clear" data-index="${idx}">Clear Notes</button><button type="button" class="mini-btn" data-notes-action="restore" data-index="${idx}">Restore Signature</button></div></div><textarea data-review="${idx}" data-field="${k}" spellcheck="true" aria-label="Editable Notes">${html(initial)}</textarea><div class="muted notes-help">Delete, shorten, or rewrite this text. Outlook will receive exactly what remains in this box.</div></div>`;
    return `<div class="field ${["email","street"].includes(k)?"full":""}"><label>${html(l)}</label><input data-review="${idx}" data-field="${k}" value="${html(initial)}"></div>`
  }).join("")}</div>`
}
function unaccountedSignaturePanel(p){
  const value=String(p?._audit?.unaccountedText||"").trim();
  const shown=value||"None";
  const cls=value?"unaccounted has-content":"unaccounted clear";
  return `<div class="${cls}"><div class="unaccounted-title">Unaccounted signature information</div><textarea readonly aria-label="Unaccounted signature information">${html(shown)}</textarea><div class="muted">${value?"This text was not confidently assigned to an Outlook field. Review the editable fields below and place it manually if appropriate. It is not saved automatically.":"Every meaningful part of the signature was either assigned to an Outlook field or recognized as intentional non-field signature material."}</div></div>`;
}

function renderReviews(items){
  const box=$("reviews");box.innerHTML="";
  items.forEach((it,idx)=>{
    const p=it.parsed,m=it.match,existing=m?existingFlat(m.contact):null,diffs=existing?fieldDiffs(p,existing):[];
    const el=document.createElement("div");el.className="review";el.dataset.reviewCard=idx;
    const badge=m?`<span class="badge existing">Existing contact — ${html(m.confidence)}</span>`:`<span class="badge">New contact</span>`;

    let actionArea="";
    if(m && diffs.length){
      actionArea=`<div class="diffs"><b>Choose fields to update</b>${diffs.map(d=>`<label class="diff"><input type="checkbox" data-diff="${idx}" data-key="${d.key}" ${d.defaultChecked?"checked":""}><span>${html(d.label)}</span><span class="vals"><span class="old">Existing: ${html(d.old||"(blank)")}</span><br><span class="new">From email: ${html(d.new)}</span></span></label>`).join("")}</div><div class="toolbar"><button class="btn primary" data-action="update" data-index="${idx}">Update Existing Contact</button><button class="btn" data-action="skip" data-index="${idx}">Skip</button></div>`;
    }else if(m){
      actionArea=`<div class="toolbar"><span class="muted">No different nonblank fields were found to update.</span><button class="btn" data-action="skip" data-index="${idx}">Done</button></div>`;
    }else{
      actionArea=`<div class="toolbar"><button class="btn primary" data-action="create" data-index="${idx}">Create Contact</button><button class="btn" data-action="skip" data-index="${idx}">Skip</button></div>`;
    }

    el.innerHTML=`${badge}<div class="candidate-name" style="margin-top:6px">${html([p.givenName,p.middleName,p.surname].filter(Boolean).join(" ")||it.name)}</div><div class="muted">${html(p.email||it.email||"")}</div><div class="signature-sticky"><div class="sig-title">Original signature block from email — compacted in Notes</div><pre>${html(p.signature||"No signature block confidently found")}</pre></div>${p._selectedOcr?`<div class="unaccounted ${p._ocrIssues?.length||p._preliminaryOcr?"has-content":""}"><b>${p._preliminaryOcr?"Preliminary OCR retained — verify the original image.":"Selected signature OCR — verify the original image."}</b>${(p._ocrIssues||[]).map(v=>`<div class="muted">${html(v)}</div>`).join("")}${(it.sourceImages||[]).filter(im=>/^data:image\/(?:png|jpe?g|gif|bmp|webp);base64,[A-Za-z0-9+/=]+$/i.test(im.originalData||"")).map(im=>`<img alt="Original selected signature graphic" src="${html(im.originalData)}" style="max-width:100%;height:auto;display:block;margin:6px 0">`).join("")}</div>`:""}${[p._emailSource,p._inferredAddress].filter(Boolean).map(v=>`<div class="muted">${html(v)}</div>`).join("")}${unaccountedSignaturePanel(p)}${diagnosticPanel(p)}${editableFields(p,idx,null)}${actionArea}`;
    box.appendChild(el);
  });
  $("reviewSection").hidden=false;
  box.querySelectorAll("button[data-action]").forEach(b=>b.addEventListener("click",handleAction));
  box.querySelectorAll("button[data-notes-action]").forEach(b=>b.addEventListener("click",e=>{
    const idx=Number(e.currentTarget.dataset.index);
    const ta=document.querySelector(`textarea[data-review="${idx}"][data-field="personalNotes"]`);
    if(!ta)return;
    if(e.currentTarget.dataset.notesAction==="clear")ta.value="";
    else ta.value=compactSignatureNotes(window.__reviewItems[idx]?.parsed?.signature||"");
    ta.focus();
  }));
}
function currentParsed(idx){const d={};document.querySelectorAll(`[data-review="${idx}"][data-field]`).forEach(i=>d[i.dataset.field]=i.value.trim());d.businessPhone=phoneForOutlook(d.businessPhone);d.mobilePhone=phoneForOutlook(d.mobilePhone);d.businessFax=phoneForOutlook(d.businessFax);return d}
function finishCard(idx,label){const c=document.querySelector(`[data-review-card="${idx}"]`);c.classList.add("done");c.querySelectorAll("button").forEach(b=>b.disabled=true);const span=document.createElement("span");span.className="badge done";span.textContent=label;c.prepend(span)}
async function handleAction(ev){const action=ev.currentTarget.dataset.action,idx=Number(ev.currentTarget.dataset.index),item=window.__reviewItems[idx];if(action==="skip"){finishCard(idx,"Skipped");return}try{ev.currentTarget.disabled=true;status(action==="create"?"Creating Outlook contact…":"Updating Outlook contact…");const p=currentParsed(idx);if(action==="create"){await graph("/me/contacts",{method:"POST",body:JSON.stringify(graphPayload(p))});finishCard(idx,"Created");status("Contact created in Outlook Contacts.","ok")}else{const selected=new Set([...document.querySelectorAll(`input[data-diff="${idx}"]:checked`)].map(x=>x.dataset.key));if(!selected.size)throw new Error("Check at least one field to update.");await graph(`/me/contacts/${encodeURIComponent(item.match.contact.id)}`,{method:"PATCH",body:JSON.stringify(graphPayload(p,selected,existingFlat(item.match.contact)))});finishCard(idx,"Updated");status("Existing Outlook contact updated.","ok")}}catch(e){ev.currentTarget.disabled=false;status(e.message||String(e),"error")}}
async function compareSelected(){
  if(step1aCompareBusy||step1aScanBusy)return;
  step1aCompareBusy=true;$("compareSelected").disabled=true;
  try{
    const selected=[...document.querySelectorAll("input[data-candidate]:checked")].map(x=>candidates[Number(x.dataset.candidate)]);
    if(selected.length!==1||!selected[0])throw new Error("Select exactly one signature block to process.");
    const chosen=selected[0],current=Office.context.mailbox.item;
    if(chosen.sourceItemId&&current?.itemId&&chosen.sourceItemId!==current.itemId)throw new Error("The open email changed. Scan again.");
    if(!clientId()){showAuthSetup();throw new Error("Complete the one-time Microsoft Contacts setup first.")}
    $("reviewSection").hidden=true;window.__reviewItems=[];
    let selectedOccurrence=chosen;
    if(["image","hybrid"].includes(chosen.discoveryKind)){
      if(!window.Step1AOutlook?.captureSelected)throw new Error("Selected signature OCR did not load. Reopen the add-in.");
      const images=await window.Step1AOutlook.captureSelected(current,chosen.sourceImages,msg=>status(msg));
      const now=Office.context.mailbox.item;
      if(chosen.sourceItemId&&now?.itemId&&chosen.sourceItemId!==now.itemId)throw new Error("The open email changed. Scan again.");
      selectedOccurrence={...chosen,sourceImages:images};
    }
    const prepared=step1aPrepareSelected(selectedOccurrence);
    status("Signing in to Microsoft and checking Outlook Contacts…");
    graphContacts=await loadContacts();
    const latest=Office.context.mailbox.item;
    if(chosen.sourceItemId&&latest?.itemId&&chosen.sourceItemId!==latest.itemId)throw new Error("The open email changed. Scan again.");
    const items=[{...prepared,match:matchContact(prepared.parsed)}];
    window.__reviewItems=items;renderReviews(items);
    status("Compared the selected signature with "+graphContacts.length+" Outlook contact"+(graphContacts.length===1?"":"s")+".","ok");
  }catch(e){status(e.message||String(e),"error")}
  finally{step1aCompareBusy=false;$("compareSelected").disabled=!candidates.length;}
}
Office.onReady(async info=>{if(info.host!==Office.HostType.Outlook){status("This page must be opened from the Outlook add-in.","error");return}showAuthSetup();$("saveClientId").addEventListener("click",()=>showAuthSetup());$("selectAll").addEventListener("click",()=>document.querySelectorAll("input[data-candidate]").forEach(x=>x.checked=false));$("scanAgain").addEventListener("click",scan);$("compareSelected").addEventListener("click",compareSelected);await scan()});



