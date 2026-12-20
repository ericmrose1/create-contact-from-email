// Selected capture tests, using synthetic signatures and mocked host/OCR.
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const app=fs.readFileSync(path.resolve(__dirname,'../../app.js'),'utf8');
const adapter=fs.readFileSync(path.resolve(__dirname,'preview.js'),'utf8');
const core=require('./discovery.js'),inventory=require('./image-inventory.js');
async function run(){
 const checks=[];const check=(name,condition)=>{assert.ok(condition,name);checks.push(name)};
 const text='Example Person, CxA+BE, CCP, BECxP, CEM\nSenior Project Manager\nMobile: 212.555.0100 | eperson@example.test\nAlbany, New York | example.test\nExample Corporation';
 const input={name:'Senior Project Manager',text:'Senior Project Manager',discoveryKind:'image',candidateType:'signature',sourceImages:[{text,status:'detailed',issues:[]}],sourceSender:{name:'Sender Person',email:'sender@example.test'}};
 const api=new Function('window','Office','document',app.replace(/^import[^\n]+\n/,'')+'\nreturn {step1aPrepareSelected,step1aSelectedText,inferPersonName};')({}, {onReady(){}},{});
 const p=api.step1aPrepareSelected(input).parsed;
 check('Credential-bearing personal name preserved',p.givenName==='Example'&&p.surname==='Person, CxA+BE, CCP, BECxP, CEM');
 check('Standalone title not divided into name',p.jobTitle==='Senior Project Manager'&&!api.inferPersonName('Senior Project Manager\n212-555-0100'));
 check('City/state fragment next to URL and US inference',p.city==='Albany'&&p.state==='NY'&&p.countryOrRegion==='United States'&&!p.street&&!p.postalCode);
 check('Selected image email and mobile are not inherited from sender',p.email==='eperson@example.test'&&p.mobilePhone==='2125550100');
 check('Selected OCR text remains the editable Notes source',p.personalNotes===text&&!p._preliminaryOcr);
 const noName='Senior Project Manager\nMobile: 212-555-0100\nperson@example.test';
 const uncertain=api.step1aPrepareSelected({...input,sourceImages:[{text:noName,status:'detailed',issues:[]}]}).parsed;
 check('Unknown name remains blank',!uncertain.givenName&&!uncertain.surname&&uncertain._ocrIssues.length>0);
 const multi=api.step1aPrepareSelected({...input,sourceImages:[{text:text.replace('Albany, New York | example.test','Albany, NY | New York, NY'),status:'detailed'}]}).parsed;
 check('Multiple office locations not guessed',!multi.city&&!multi.state);
 const hybrid={discoveryKind:'hybrid',text:'Example Person\nExample Corporation\n212-555-0100',sourceRows:['Example Person','Example Corporation','212-555-0100'],discovery:{start:0,end:2},sourceImages:[{position:1,text:'Example Corporation\nexample.test'}]};
 check('Hybrid retains visible text and unique associated image text',api.step1aSelectedText(hybrid)==='Example Person\nexample.test\nExample Corporation\n212-555-0100');
 const calls=[],modes=[];let terminate=0,mode=0;
 const item={attachments:[{id:'chosen',name:'one.png',contentId:'one.png@id',isInline:true},{id:'other',name:'two.png',contentId:'two.png@id',isInline:true}],getAttachmentContentAsync(id,cb){calls.push(id);cb({status:'ok',value:{content:'YWJj',format:'base64'}})}};
 const win={Step1ADiscovery:core,Step1AImageInventory:inventory,Tesseract:{async createWorker(){return {async setParameters(p){mode=Number(p.tessedit_pageseg_mode);modes.push(mode)},async recognize(){return {data:{text:mode===6?text:'Example Person\nSenior Project Manager\nMobile: 212-555-0100',confidence:mode===6?90:96}}},async terminate(){terminate++}}}}};
 const Image=function(){Object.defineProperty(this,'src',{set(){this.onerror()}})};
 const office={AsyncResultStatus:{Succeeded:'ok'}};
 // Host image decoder is stubbed: OCR responses are synthetic, not real pixels.
 new Function('window','Office','document','Image','setTimeout','clearTimeout',adapter)(win,office,{},Image,()=>0,()=>{});
 const found=await win.Step1AOutlook.captureSelected(item,[{id:'img-1',src:'cid:one.png@id',discoveryText:'Example Person\n212-555-0100\neperson@example.test'}]);
 check('Only selected original image retrieved',calls.length===1&&calls[0]==='chosen');
 check('Two detailed OCR passes and worker shutdown',modes.join(',')==='6,11'&&terminate===1);
 check('Whole transcription with contact evidence selected',found.length===1&&found[0].status==='detailed'&&found[0].text===text&&found[0].originalData==='data:image/png;base64,YWJj');
 const failed=await win.Step1AOutlook.captureSelected(item,[{id:'missing',src:'cid:missing.png@id',discoveryText:'Example Person\n212-555-0100'}]);
 check('Unreadable image retains preliminary text and review warning',failed[0].status==='fallback'&&failed[0].text==='Example Person\n212-555-0100'&&failed[0].issues.length>0&&calls.length===1);
 const empty=await win.Step1AOutlook.captureSelected(item,[]);
 check('No image means no selected OCR work',empty.length===0&&calls.length===1);
 return checks;
}
module.exports=run;
if(require.main===module)run().then(results=>{for(const name of results)console.log('PASS '+name)}).catch(e=>{console.error(e);process.exitCode=1;});
