// Integration tests against the exact application source. No live Outlook or Graph calls.
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const app=fs.readFileSync(path.resolve(__dirname,'../../app.js'),'utf8');
const preview=fs.readFileSync(path.resolve(__dirname,'preview.js'),'utf8');
const index=fs.readFileSync(path.resolve(__dirname,'../../index.html'),'utf8');
const tests=[];
const check=(name,cond)=>{assert.ok(cond,name);tests.push(name);};
async function run(){
 const nodes={};
 function node(id){
  const n={id,hidden:false,disabled:false,textContent:'',className:'',dataset:{},children:[],events:{},checked:false};
  let markup='';Object.defineProperty(n,'innerHTML',{get(){return markup;},set(v){markup=v;n.children=[];const m=v.match(/data-candidate="(\d+)"/);if(m){n.cb=node('checkbox');n.cb.dataset.candidate=m[1];}}});
  n.appendChild=x=>n.children.push(x);n.querySelector=()=>n.cb||null;n.querySelectorAll=()=>[];
  n.addEventListener=(event,fn)=>{n.events[event]=fn;};return n;
 }
 const get=id=>nodes[id]||(nodes[id]=node(id));
 const allBoxes=()=>get('candidates').children.map(n=>n.cb).filter(Boolean);
 const document={getElementById:get,createElement:tag=>node(tag),querySelectorAll:s=>s==='input[data-candidate]:checked'?allBoxes().filter(x=>x.checked):s==='input[data-candidate]'?allBoxes():[]};
 const item={itemId:'fixture',itemType:'message',from:{displayName:'Sender Person',emailAddress:'sender@example.test'}};
 const Office={onReady(){},MailboxEnums:{ItemType:{Message:'message'}},context:{mailbox:{item,userProfile:{displayName:'Owner Person',emailAddress:'owner@example.test'}}}};
 const first='Referred Person\nOther Organization\nMobile: 212-555-0100\nreferral@example.test';
 const second='Sender Person\nExample Corporation\n212-555-0101';
 const choices=[{id:'image:one',kind:'image',label:'Referred Person',start:0,end:0,preview:first,imageIds:['one']},{id:'text:2',kind:'text',label:'Sender Person',start:2,end:4,preview:second,imageIds:[]}];
 let discoveryCalls=0,contactReads=0,detailCalls=0;
 const window={Step1AOutlook:{async discoverItem(received,own,progress){assert.equal(received,item);assert.equal(own.ownEmail,'owner@example.test');discoveryCalls++;progress('Scanning');return {choices,occurrences:[...choices,{...choices[1],id:'text:duplicate'}],images:[{id:'one',position:0,discoveryText:first,status:'examined'}],rows:['','','Sender Person','Example Corporation','212-555-0101'],bodySource:'HTML'};},async captureSelected(received,images){assert.equal(received,item);assert.equal(images.length,1);assert.equal(images[0].id,'one');detailCalls++;return images.map(im=>({...im,text:im.discoveryText,status:'detailed',issues:[]}));}}};
 const src=app.replace(/^import[^\n]+\n/,'');
 const f=new Function('window','Office','document','testContactRead',src+'\nloadContacts=async()=>{testContactRead();return []}; graph=async()=>{throw Error("Unexpected Graph write")}; return {scan,compareSelected,step1aCandidates,step1aPrepareSelected,getCandidates:()=>candidates};');
 const api=f(window,Office,document,()=>contactReads++);
 await api.scan();
 check('Normal scan invokes Step 1A exactly once',discoveryCalls===1);
 check('No contact reads or field parsing during discovery',contactReads===0&&detailCalls===0&&api.getCandidates().every(c=>!c.parsed));
 check('Both occurrences displayed in normal list',allBoxes().length===2&&get('candidateSection').hidden===false);
 check('Final duplicate exclusion count appears in scan status',get('status').textContent.includes('1 identical duplicate excluded'));
 check('Preview image text is visible',get('candidates').children[0].innerHTML.includes('Referred Person'));
 allBoxes()[0].checked=true;allBoxes()[0].events.change();
 allBoxes()[1].checked=true;allBoxes()[1].events.change();
 check('Only one checkbox can remain selected',!allBoxes()[0].checked&&allBoxes()[1].checked);
 await api.compareSelected();
 check('Text selection reaches normal review and uses verified sender email',contactReads===1&&detailCalls===0&&window.__reviewItems?.length===1&&window.__reviewItems[0].parsed.email==='sender@example.test'&&get('reviewSection').hidden===false);
 allBoxes()[0].checked=true;allBoxes()[0].events.change();
 await api.compareSelected();
 check('Image selection reaches same review without inheriting sender identity',contactReads===2&&detailCalls===1&&window.__reviewItems[0].parsed.email==='referral@example.test'&&window.__reviewItems[0].parsed.givenName==='Referred'&&window.__reviewItems[0].parsed.surname==='Person');
 check('Image review retains selected OCR Notes and review notice',window.__reviewItems[0].parsed.signature===first&&get('reviews').children[0].innerHTML.includes('Selected signature OCR — verify'));
 Office.context.mailbox.item={...item,itemId:'different'};
 await api.compareSelected();
 check('Changed message prevents stale signature processing',contactReads===2&&get('status').textContent.includes('open email changed'));
 const exported={};new Function('window',preview)(exported);
 check('Discovery module does not mount preview UI',typeof exported.Step1AOutlook?.discoverItem==='function'&&!preview.includes('step1a-launch')&&!preview.includes('Office.onReady'));
 check('Pane version is cache-busted',index.includes('Application v4.1.3')&&index.includes('app.js?v=413-20261228'));
 check('No separate test button or normal contact-write implementation change in this harness',!index.includes('Test Step 1A')&&!preview.includes('Test Step 1A'));
 return tests;
}
module.exports=run;
if(require.main===module)run().then(results=>{for(const name of results)console.log("PASS "+name)}).catch(error=>{console.error(error);process.exitCode=1;});
