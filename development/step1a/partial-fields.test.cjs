// Synthetic data only; actual email tested privately.
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const D=require('./discovery.js'),A=require('./image-inventory.js');
const app=fs.readFileSync(path.resolve(__dirname,'../../app.js'),'utf8');
const api=new Function('window','Office','document',app.replace(/^import[^\n]+\n/,'')+'\nreturn {step1aCandidates,step1aPrepareSelected,stateSuggestionFromZip,v4CredentialList};')({}, {onReady(){}},{});
async function run(){
 const checks=[];const check=(name,ok)=>{assert.ok(ok,name);checks.push(name)};
 const sig='William Example\nCEO\nExample Recycling, LLC.\n17 Main Street Hartford, 06110\nwww.example.test\n1-(860)555-0100\nFREE ELECTRONICS DROP OFF CENTER\n@examplect\nDATA DESTRUCTION SINCE 2007';
 const body='Good morning,\nThat is a free drop off only.\nThank you,\nBill\n\n\n'+sig+'\n\nOn Monday, User Person wrote:\nUser Person\nuser@example.org\n212-555-0101';
 const own={ownEmail:'user@example.org',ownName:'User Person'},inv=A.plainInventory(body);
 const occ=A.combine(inv,[],D,own),choices=A.distinctChoices(inv,occ,[]);
 const item={itemId:'fixture',from:{displayName:'Bill Example',emailAddress:'bill@example.test'}};
 const c=api.step1aCandidates({rows:inv.rows,choices,images:[]},item,own)[0];
 const p=api.step1aPrepareSelected(c).parsed;
 check('Printed full name excludes informal sign-off',choices.length===1&&c.name==='William Example'&&c.text===sig&&p.givenName==='William'&&p.surname==='Example');
 check('Executive acronym is a title, not a credential',p.jobTitle==='CEO'&&!api.v4CredentialList('CEO').length&&!p._audit.credentials.length);
 check('Street, city and postal code retained without printed state',p.street==='17 Main Street'&&p.city==='Hartford'&&p.postalCode==='06110');
 check('ZIP state and country suggestion disclosed',p.state==='CT'&&p.countryOrRegion==='United States'&&!!p._inferredAddress);
 check('Sender alias corroborated by sign-off, surname and explicit domain',p.email==='bill@example.test'&&!!p._emailSource);
 check('Notes contain exactly selected printed information',p.personalNotes===sig&&!p.personalNotes.includes('bill@example.test'));
 check('Social handle not a title or credential',p._audit.recognizedNonField.some(x=>x.text==='@examplect'&&x.category==='social media'));
 const parse=(changes)=>api.step1aPrepareSelected({...c,...changes}).parsed;
 check('Different sender surname cannot supply an email',!parse({sourceSender:{name:'Bill Other',email:'bill@example.test'}}).email);
 check('Different sender domain cannot supply an email',!parse({sourceSender:{name:'Bill Example',email:'bill@other.test'}}).email);
 check('Missing sign-off cannot establish alias association',!parse({sourceRows:c.sourceRows.map(x=>x==='Bill'?'':x)}).email);
 check('Quoted signature cannot inherit current sender address',!parse({sourceRows:['From: Other Person',...c.sourceRows],discovery:{...c.discovery,start:c.discovery.start+1,end:c.discovery.end+1}}).email);
 check('Printed email outranks sender metadata',parse({text:sig+'\ncontact@example.test'}).email==='contact@example.test');
 check('Image-only selection does not inherit sender metadata',!parse({discoveryKind:'image',sourceImages:[{text:sig,status:'detailed',issues:[]}]}).email);
 const partial=parse({text:sig.replace('06110','06390')});
 check('Ambiguous ZIP prefix leaves state blank but retains address',partial.street==='17 Main Street'&&partial.postalCode==='06390'&&!partial.state);
 check('Explicit state is never replaced by ZIP suggestion',parse({text:sig.replace('Hartford, 06110','Hartford, NY 06110')}).state==='NY');
 check('Known credential combinations remain credentials',api.v4CredentialList('CxA+BE, CCP, BECxP, CEM').length===4);
 return checks;
}
module.exports=run;
if(require.main===module)run().then(results=>{for(const name of results)console.log('PASS '+name)}).catch(e=>{console.error(e);process.exitCode=1;});
