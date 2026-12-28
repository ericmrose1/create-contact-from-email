// Production behavior regression tests. Exercise the current discovery,
// selected-signature parser, and Graph payload, not removed legacy helpers.
const fs=require('node:fs'),assert=require('node:assert/strict'),path=require('node:path');
const {test}=require('node:test');
const D=require('../development/step1a/discovery.js'),A=require('../development/step1a/image-inventory.js');
const source=fs.readFileSync(path.join(__dirname,'..','app.js'),'utf8').replace(/^import\s+[^\n]+\n/,'');
const p=new Function('window','Office','document',source+'\nreturn {step1aCandidates,step1aPrepareSelected,structuredAddress,structuredPhones,phoneForOutlook,graphPayload,fieldDiffs,compactSignatureNotes,v4ContactFromSignature,v4OrganizationalHierarchy,selectedSenderEmail,senderLocalMatchesName};')({}, {onReady(){}},{});
const own={ownName:'Owner',ownEmail:'owner@example.com'};
function discover(body,observations=[],sender={displayName:'Northbridge USA',emailAddress:'desk@example.com'}){
 const inv=A.plainInventory(body);
 const occurrences=A.combine(inv,observations,D,own);
 const choices=A.distinctChoices(inv,occurrences,observations);
 const cs=p.step1aCandidates({rows:inv.rows,choices,occurrences,images:observations},{itemId:'fixture',from:sender},own);
 return {inv,occurrences,choices,cs};
}
function parsed(body,sender){return discover(body,[],sender).cs.map(c=>p.step1aPrepareSelected(c));}
function hybrid(sig,logo,status='detailed'){
 const rows=sig.split('\n');
 return p.step1aPrepareSelected({name:rows[0],text:sig,candidateType:'signature',discoveryKind:'hybrid',discovery:{start:0,end:rows.length-1},sourceRows:rows,sourceImages:[{position:1,text:logo,status,issues:[]}]}).parsed;
}
const first=[
'Anna','','Marsh','','Sales & Marketing Director','','Northbridge US Inc',
'','','','','','','','','(717)-305-4694','','+44 01922 714082 (DD)',
'','','anna@example.com','','www.northbridge.example','','1 International Plaza, Philadelphia,',' PA 19153'
].join('\n');
const second=[
'Peter Hale','','Business Development Director','','Sales','','Northbridge Limited',
'','01922 711185','','01922 714077 (DD)','','peter@example.com',
'','Walsall Road, Aldridge, WS9 0SW'
].join('\n');
const message=[
'From: Northbridge USA <desk@example.com>',
'Sent: Tuesday','Subject: Example correspondence','','Hi,','Thanks for the information.','',first,'',
'From: Owner <owner@example.com>','Sent: Monday','Subject: RE: Example correspondence','','Acknowledged.','',
'From: Northbridge USA <desk@example.com>','Sent: Monday','Subject: Example correspondence','',first,'',
'From: Peter Hale <peter@example.com>','Sent: Sunday','Subject: Example correspondence','',second
].join('\n');

test('discover three physical shared-sender signatures before final exact exclusion',()=>{
 const {occurrences,choices}=discover(message);
 assert.equal(occurrences.length,3);
 assert.equal(occurrences.filter(x=>x.label==='Anna Marsh').length,2);
 assert.equal(occurrences.filter(x=>x.label==='Peter Hale').length,1);
 assert.equal(choices.length,2);
 assert.equal(choices.find(x=>x.label==='Anna Marsh').duplicateCount,2);
});
test('wrapped printed identity and email override shared sender metadata',()=>{
 const cs=parsed(message);
 const a=cs.find(x=>x.name==='Anna Marsh');
 assert.ok(a);assert.equal(a.parsed.givenName,'Anna');assert.equal(a.parsed.surname,'Marsh');assert.equal(a.parsed.email,'anna@example.com');
 assert.ok(cs.every(x=>x.parsed.email!==own.ownEmail));
});
test('Notes retain all source signature content except empty layout rows',()=>{
 const a=parsed(message).find(x=>x.name==='Anna Marsh');
 assert.ok(a);assert.equal(a.parsed.personalNotes,p.compactSignatureNotes(first));
 assert.equal(a.parsed.personalNotes.split('\n').length,first.split('\n').filter(x=>x.trim()).length);
 assert.ok(first.includes('\n\n'));
 assert.ok(!a.parsed.personalNotes.includes('Thanks for the information.'));
});
test('wrapped US postal street address stays intact',()=>{
 const a=p.structuredAddress(first);
 for(const [k,v] of Object.entries({street:'1 International Plaza',city:'Philadelphia',state:'PA',postalCode:'19153',countryOrRegion:'United States'}))assert.equal(a[k],v);
});
test('Royal Mail postcode and UK post town have no fabricated US state',()=>{
 const a=p.structuredAddress(second);
 for(const [k,v] of Object.entries({street:'Walsall Road',city:'Aldridge',postalCode:'WS9 0SW',state:'',countryOrRegion:'United Kingdom'}))assert.equal(a[k],v);
});
test('UK international and US telephone normalization',()=>{
 assert.equal(p.phoneForOutlook('+44 01922 714082'),'+441922714082');
 assert.equal(p.phoneForOutlook('01922 714077','United Kingdom'),'+441922714077');
 assert.equal(p.phoneForOutlook('(717)-305-4694'),'7173054694');
});
test('explicit Mobile wins over DD',()=>{
 const q=p.structuredPhones('DD: 01922 714077\nMobile: 07123 456789','United Kingdom');
 assert.equal(q.mobilePhone,'+447123456789');assert.equal(q.businessPhone,'+441922714077');
});
test('DD alone maps to Mobile; DD with extension maps to Business',()=>{
 assert.equal(p.structuredPhones('DD: 01922 714077','United Kingdom').mobilePhone,'+441922714077');
 const q=p.structuredPhones('DD: 01922 714077 ext 50','United Kingdom');assert.equal(q.businessPhone,'+441922714077x50');assert.equal(q.mobilePhone,'');
});
test('Graph payload retains international numbers, postcode and complete Notes',()=>{
 const c=parsed(message).find(x=>x.name==='Peter Hale');assert.ok(c);
 const b=p.graphPayload(c.parsed);assert.equal(b.mobilePhone,'+441922714077');assert.equal(b.businessPhones[0],'+441922711185');assert.equal(b.businessAddress.postalCode,'WS9 0SW');assert.equal(b.personalNotes,p.compactSignatureNotes(second));
});
test('comparison does not report identical name or email as differences',()=>{
 const old={givenName:'Anna',surname:'Marsh',email:'anna@example.com'};
 const diffs=p.fieldDiffs({...old,companyName:'Northbridge US Inc'},old);
 assert.equal(diffs.filter(x=>x.key==='companyName').length,1);assert.ok(!diffs.some(x=>x.key==='givenName'||x.key==='email'));
});
test('prose Good News is not falsely treated as a signature name',()=>{
 const body='From: Team <desk@example.com>\nThe schedule is below.\nGood\nNews\nThis week we have a delivery.\nEmail: team@example.com';
 assert.ok(!discover(body).occurrences.some(x=>x.label==='Good News'));
});
test('Notes formatter trims whitespace-only and zero-width lines, never merges content',()=>{
 const raw='  Name   \r\n \r\n\u200b\r\n  Job Title  \r\n\r\n  +44 01922 714082 (DD)  \r\n\r\n  person@example.com  ';
 const result=p.compactSignatureNotes(raw);
 assert.equal(result,'Name\nJob Title\n+44 01922 714082 (DD)\nperson@example.com');assert.equal(p.compactSignatureNotes(result),result);assert.ok(raw.includes('\r\n\r\n'));
});
test('UK signature and Graph Notes contain no extra empty lines',()=>{
 const c=parsed(message).find(x=>x.name==='Peter Hale');assert.ok(c);
 assert.ok(!/\n\s*\n/.test(c.parsed.personalNotes));assert.equal(p.graphPayload(c.parsed).personalNotes,c.parsed.personalNotes);assert.ok(second.includes('\n\n'));
});
const office='Mona Pierce\nAdministrative Assistant\nJackson Office: 130 E. Cedar, Suite 103, Jackson, WY 83001 | P.O. Box 555, Jackson, WY 83001\nTel: 307.734.1908 | Fax: 307.733.3752\nwww.anw-law.com\nmona@anw-law.com';
test('paired physical and postal addresses with same locality use two Street lines',()=>{
 const a=p.v4ContactFromSignature('Mona Pierce','mona@anw-law.com',office);
 for(const [k,v] of Object.entries({street:'130 E. Cedar, Suite 103\nP.O. Box 555',city:'Jackson',state:'WY',postalCode:'83001',countryOrRegion:'United States'}))assert.equal(a[k],v);
 assert.ok(!a._audit.unaccountedText.includes('P.O. Box'));assert.ok(!a._audit.unaccountedText.includes('130 E. Cedar'));assert.equal(p.graphPayload(a).businessAddress.street,a.street);
});
test('addresses in different cities are not silently combined',()=>{
 const a=p.v4ContactFromSignature('Mona Pierce','mona@anw-law.com',office.replace('P.O. Box 555, Jackson, WY 83001','P.O. Box 555, Cheyenne, WY 82001'));
 assert.equal(a.street,'130 E. Cedar, Suite 103');assert.equal(a.city,'Jackson');assert.ok(a._audit.unaccountedText.includes('Cheyenne'));
});
test('selected logo corroborated by domain initials enriches company, not credentials',()=>{
 const a=hybrid(office,'ALDER\nNORTH\nWEST');
 assert.equal(a.companyName,'Alder North West');assert.equal(a.surname,'Pierce');assert.equal(a.jobTitle,'Administrative Assistant');
 assert.ok(a.personalNotes.includes('ALDER\nNORTH\nWEST'));assert.ok(!a.personalNotes.includes('Company logo identified:'));assert.equal(p.graphPayload(a).companyName,a.companyName);
 assert.equal(p.graphPayload(a).businessAddress.street,'130 E. Cedar, Suite 103\nP.O. Box 555');
});
test('unrelated or preliminary logo OCR cannot replace domain placeholder by initials',()=>{
 assert.ok(hybrid(office,'RANDOM DESIGN STUDIO').companyName!=='Random Design Studio');
 assert.ok(hybrid(office,'ALDER\nNORTH\nWEST','fallback').companyName!=='Alder North West');
 assert.ok(hybrid(office.replace(/anw-law\.com/g,'gmail.com'),'ALDER\nNORTH\nWEST').companyName!=='Alder North West');
});
test('explicit legal firm name is not overwritten by a conflicting selected logo',()=>{
 const a=hybrid('Martin Finch\nDesigner\nPine Tree Design LLC\nmfinch@anw-law.com','ALDER\nNORTH\nWEST');
 assert.equal(a.companyName,'Pine Tree Design LLC');assert.equal(a.surname,'Finch');assert.ok(a.personalNotes.includes('ALDER\nNORTH\nWEST'));
});
test('content IDs match a unique inline attachment, never a neighboring or ambiguous image',()=>{
 const at=[{id:'a',isInline:true,contentId:'logo-aaa',name:'image001.png'},{id:'b',isInline:true,contentId:'logo-bbb',name:'image002.png'}];
 assert.equal(A.matchAttachment({src:'cid:logo-bbb'},at).id,'b');assert.equal(A.matchAttachment({src:'cid:image001.png@abc'},at).id,'a');
 assert.equal(A.matchAttachment({src:'cid:other'},at),null);assert.equal(A.matchAttachment({src:'cid:same.png@abc'},[{name:'same.png',id:'a'},{name:'same.png',id:'b'}]),null);
});
test('forwarded-chain logo association is physical, not based on shared email domain',()=>{
 const body='Mona Pierce\nAdministrative Assistant\nmona@anw-law.com\nTel: 307.734.1908\nFrom: Peter Hale\nPeter Hale\nSales Director\npeter@anw-law.com\nTel: 617.300.1234';
 const {occurrences}=discover(body,[{id:'logo',position:1,status:'examined',discoveryText:'ALDER NORTH WEST'}]);
 assert.equal(occurrences.length,2);assert.equal(occurrences[0].imageIds.join(','),'logo');assert.equal(occurrences[1].imageIds.length,0);
});
test('repeated physical signatures with different graphics remain distinct',()=>{
 const stamp='Mona Pierce\nAdministrative Assistant\nmona@anw-law.com\nTel: 307.734.1908';
 const {choices,occurrences}=discover(stamp+'\nFrom: Earlier\n'+stamp,[{id:'a',position:1,status:'examined',discoveryText:'ALDER NORTH WEST',imageFingerprint:'first'},{id:'b',position:6,status:'examined',discoveryText:'ALDER NORTH WEST',imageFingerprint:'second'}]);
 assert.equal(occurrences.length,2);assert.equal(choices.length,2);assert.equal(choices[0].imageIds.join(','),'a');assert.equal(choices[1].imageIds.join(','),'b');
});
test('all body images may be inventoried, but unrelated images are not signature candidates',()=>{
 const inv=A.plainInventory('No signature here.\n[cid:photo.png@demo]');
 const observations=[{...inv.images[0],status:'examined',discoveryText:'Construction progress'}];
 assert.equal(inv.images.length,1);assert.equal(A.combine(inv,observations,D,own).length,0);
});
test('unassigned graphics cannot be silently attached based on domain alone',()=>{
 const {choices}=discover('Mona Pierce\nAdministrative Assistant\nTel: 307.734.1908\nmona@anw-law.com\nSubject: Other\nSee you soon.',[{id:'unknown',position:5,status:'examined',discoveryText:'ALDER NORTH WEST'}]);
 assert.equal(choices.length,1);assert.equal(choices[0].imageIds.length,0);
});
test('normal scan delegates to current discovery before selected parsing',()=>{
 const scan=source.slice(source.indexOf('async function scan()'),source.indexOf('const APP_CLIENT_ID='));
 assert.ok(scan.includes('Step1AOutlook.discoverItem('));assert.ok(!scan.includes('step1aPrepareSelected('));assert.ok(!scan.includes('imageSignatureCandidate('));assert.ok(!source.includes('function captureSignatureBlocks('));
});
test('a different-surname signer is captured without requiring or borrowing sender email',()=>{
 const body='Thank you for the update.\nBest,\nAria\n\nAria Chambers\nSenior Project Manager\nCopper Vale, Inc.\np:\n(203) 555-0142\nConfidentiality Notice: This communication is confidential.';
 const [a]=parsed(body,{displayName:'Aria Temple',emailAddress:'aria@coppervaleinc.com'});
 assert.equal(a.name,'Aria Chambers');assert.equal(a.parsed.email,'');assert.equal(a.parsed.companyName,'Copper Vale, Inc.');assert.equal(a.parsed.jobTitle,'Senior Project Manager');assert.equal(a.parsed.businessPhone,'2035550142');assert.ok(a.parsed.personalNotes.startsWith('Aria Chambers'));
});
test('different-surname signature occurrences are discovered separately before identical copies are excluded',()=>{
 const stamp='Aria Chambers\nSenior Project Manager\nCopper Vale, Inc.\np:\n203-555-0142';
 const {occurrences,choices}=discover('Best,\nAria\n\n'+stamp+'\nFrom: Earlier\n'+stamp,[],{displayName:'Aria Temple',emailAddress:'aria@coppervaleinc.com'});
 assert.equal(occurrences.length,2);assert.equal(choices.length,1);assert.equal(choices[0].duplicateCount,2);
});
test('never assign sender email to independently identified different person',()=>{
 const [a]=parsed('Hi,\nPlease coordinate with the project team.\n\nKimberly Tate\nSenior Project Manager\nHarbor Design LLC\nOffice: 203-555-0176',{displayName:'Rita Solano',emailAddress:'rita@northbridge.com'});
 assert.equal(a.name,'Kimberly Tate');assert.equal(a.parsed.email,'');assert.equal(a.parsed.givenName,'Kimberly');assert.equal(a.parsed.surname,'Tate');assert.equal(a.parsed.businessPhone,'2035550176');
});
test('explicit signature email overrides unrelated sender metadata',()=>{
 const [a]=parsed('Regards,\nKimberly Tate\nSenior Project Manager\nHarbor Design LLC\nktate@harbordesign.com\nOffice: 203-555-0176',{displayName:'Rita Solano',emailAddress:'rita@northbridge.com'});
 assert.equal(a.name,'Kimberly Tate');assert.equal(a.parsed.email,'ktate@harbordesign.com');
});


// Organizational hierarchy regressions: synthetic fixtures, no private email content.
const agency='Avery Example\nNatural Resource Specialist\nRegional Habitat Monitoring System (RHMS)\nField Operations Division\nDepartment of Resource Protection\n123 Main Street\nExample City, CO 80202\n303-555-0100\navery@example.gov';
test('printed role and parent agency outrank residual and domain guesses',()=>{
 const [a]=parsed('From: Avery Example <avery@example.gov>\n'+agency+'\nFrom: Earlier\nOwner\nowner@example.com');
 assert.equal(a.name,'Avery Example');
 assert.equal(a.parsed.jobTitle,'Natural Resource Specialist');
 assert.equal(a.parsed.companyName,'Department of Resource Protection');
 assert.equal(a.parsed.personalNotes,agency);
 assert.equal(a.parsed.street,'123 Main Street');
 assert.equal(a.parsed.email,'avery@example.gov');
 assert.ok(a.parsed._audit.recognizedNonField.some(x=>x.text==='Field Operations Division'));
 assert.ok(a.parsed._audit.recognizedNonField.some(x=>x.text==='Regional Habitat Monitoring System (RHMS)'));
 assert.ok(!a.parsed._audit.unaccountedText.includes('Field Operations Division'));
});
test('organizational levels work with unfamiliar job titles and educational institutions',()=>{
 const sig='Taylor Example\nResearch Fellow\nMaterials Testing Laboratory\nSchool of Applied Science\nExample University\n212-555-0100\ntaylor@example.edu';
 const q=p.v4ContactFromSignature('Taylor Example','taylor@example.edu',sig);
 assert.equal(q.jobTitle,'Research Fellow');
 assert.equal(q.companyName,'Example University');
 assert.equal(q.personalNotes,sig);
 assert.equal(q._organizationHierarchy.levels.join('|'),'Materials Testing Laboratory|School of Applied Science');
});
test('abbreviated program name need not be an exact first-letter acronym when organizational head is explicit',()=>{
 const sig='Avery Example\nTechnical Liaison\nRegional Resource Protection System (RRRPS)\nMonitoring Division\nMinistry of Resource Protection\navery@example.gov\n303-555-0100';
 const q=p.v4ContactFromSignature('Avery Example','avery@example.gov',sig);
 assert.equal(q.jobTitle,'Technical Liaison');
 assert.equal(q.companyName,'Ministry of Resource Protection');
});
test('printed legal employer still works with a clear subordinate division',()=>{
 const sig='Taylor Example\nField Coordinator\nOperations Division\nExample Building LLC\n212-555-0100\ntaylor@example.com';
 const q=p.v4ContactFromSignature('Taylor Example','taylor@example.com',sig);
 assert.equal(q.jobTitle,'Field Coordinator');assert.equal(q.companyName,'Example Building LLC');
});
test('unexplained intermediate text does not establish a hierarchy by position alone',()=>{
 const sig='Taylor Example\nResearch Fellow\nMaking tomorrow better\nExample University\n212-555-0100\ntaylor@example.edu';
 const q=p.v4ContactFromSignature('Taylor Example','taylor@example.edu',sig);
 assert.equal(q._organizationHierarchy,undefined);
});
test('a different explicit legal entity prevents an assumed parent hierarchy',()=>{
 const sig='Taylor Example\nResearch Fellow\nIndependent Research LLC\nSchool of Applied Science\nExample University\n212-555-0100\ntaylor@example.edu';
 const q=p.v4ContactFromSignature('Taylor Example','taylor@example.edu',sig);
 assert.equal(q._organizationHierarchy,undefined);
});
test('a role is not manufactured when printed hierarchy starts with an organizational unit',()=>{
 const lines=['Taylor Example','Office of Research','School of Applied Science','Example University','212-555-0100','taylor@example.edu'];
 const q=p.v4OrganizationalHierarchy(lines,{email:'taylor@example.edu',businessHomePage:''},'Taylor Example');
 assert.equal(q,null);
});


// Quoted-message sender association and decorated signature names.
const longCard='A.B. “Anna” O’Marsh  EA\nSr. Staff Accountant\nManager Client Advisory Services\nEnrolled agent\nProfessional Advisor\nExample CPA & Associates, P.C.\n123 Main Street Suite 334\nExample City, CT 06405-2912\n203-555-0100 ext. 22\n1-203-555-0101 Fax\nwww.example.com';
const shortCard='AB “Anna” O’Marsh EA\nExample CPA & Associates PC\n203-555-0100 ext 22';
const quoted=(sig,email='aomarsh@example.com')=>"From: Anna O'Marsh <"+email+">\nSent: Tuesday\nTo: Owner <owner@example.com>\nSubject: Example correspondence\n\n"+sig;
const headerCurrent={displayName:'Other Person',emailAddress:'other@example.com'};
test('quoted full signature: boundary, preferred name, apostrophe, credentials, PC, both roles, address and fax',()=>{
 const [x]=parsed(quoted('This week is busy for me please let me know\n\n'+longCard),headerCurrent);
 const q=x.parsed;
 assert.equal(q.givenName,'Anna');assert.equal(q.surname,"O'Marsh, EA");
 assert.equal(q.jobTitle,'Sr. Staff Accountant | Manager Client Advisory Services');
 assert.equal(q.companyName,'Example CPA & Associates, P.C.');
 assert.equal(q.email,'aomarsh@example.com');assert.equal(q.street,'123 Main Street Suite 334');assert.equal(q.city,'Example City');assert.equal(q.state,'CT');assert.equal(q.postalCode,'06405-2912');
 assert.equal(q.businessPhone,'2035550100x22');assert.equal(q.businessFax,'2035550101');
 assert.equal(q.personalNotes,longCard);assert.ok(q._emailSource);assert.ok(!q.personalNotes.includes('aomarsh@example.com'));
});
test('short and full versions of the same signature remain separate without invented title or address',()=>{
 const xs=parsed(quoted(shortCard)+'\nFrom: Earlier <earlier@example.com>\nSent: Monday\n\nHello there.\n'+quoted(longCard),headerCurrent);
 assert.equal(xs.length,2);
 assert.equal(xs[0].parsed.email,'aomarsh@example.com');assert.equal(xs[0].parsed.jobTitle,'');assert.equal(xs[0].parsed.street,'');
 assert.equal(xs[0].parsed.companyName,'Example CPA & Associates PC');assert.equal(xs[1].parsed.street,'123 Main Street Suite 334');
});
test('printed email overrides a matching quoted sender email',()=>{
 const [x]=parsed(quoted(shortCard+'\nanna@different.example'),headerCurrent);
 assert.equal(x.parsed.email,'anna@different.example');assert.ok(!x.parsed._emailSource);
});
test('current sender matching supports full names, initials, middle initials, punctuation and reversed names',()=>{
 for(const local of ['erose','ericrose','eric.m.rose','e.m.rose','rose.e','ericr','eric','rose']){
  assert.ok(p.senderLocalMatchesName('Eric M. Rose',{name:'Eric M. Rose',email:local+'@example.com'}),local);
 }
 assert.ok(p.senderLocalMatchesName("Anna O'Marsh",{name:"Anna O'Marsh",email:'aomarsh@example.com'}));
 assert.ok(p.senderLocalMatchesName('Eric M. Rose',{name:'Rose, Eric M.',email:'erose@example.com'}));
 assert.ok(p.senderLocalMatchesName('Patricia M. Example',{name:'Patty Example',email:'pexample@example.com'}));
});
test('unrelated or ambiguous From address cannot be borrowed on a shared domain',()=>{
 assert.ok(!p.senderLocalMatchesName('Eric M. Rose',{name:'Edward Rose',email:'erose@example.com'}));
 assert.ok(!p.senderLocalMatchesName('Eric M. Rose',{name:'Eric Mason',email:'eric@example.com'}));
 assert.ok(!p.senderLocalMatchesName('Eric M. Rose',{name:'Eric M. Rose',email:'office@example.com'}));
 assert.ok(!p.senderLocalMatchesName('Eric M. Rose',{name:'',email:'rose@example.com'}));
 const [x]=parsed("From: Anna O'Marsh <aomarsh@example.com>\nSent: Tuesday\nFrom: Different Person\nSent: Monday\n"+shortCard,headerCurrent);
 assert.equal(x.parsed.email,'');
});
test('wrapped From address is scoped to the quoted message, not To or Cc',()=>{
 const [x]=parsed("From:\nAnna O'Marsh\n<aomarsh@example.com>\nSent: Monday\nTo: Other Person <other@example.com>\nCc: Else Person <else@example.com>\nSubject: Example\n"+shortCard,headerCurrent);
 assert.equal(x.parsed.email,'aomarsh@example.com');
});
test('identical occurrences retain matching sender context but conflicting inferred addresses remain blank',()=>{
 const matching=parsed(quoted(shortCard)+'\n'+quoted(shortCard),headerCurrent);
 assert.equal(matching.length,1);assert.equal(matching[0].parsed.email,'aomarsh@example.com');
 const conflict=parsed(quoted(shortCard)+'\n'+quoted(shortCard,'anna.omarsh@different.example'),headerCurrent);
 assert.equal(conflict.length,1);assert.equal(conflict[0].parsed.email,'');
 const later=parsed("From: Different Person <different@example.com>\nSent: Monday\n"+shortCard+'\n'+quoted(shortCard),headerCurrent);
 assert.equal(later.length,1);assert.equal(later[0].parsed.email,'aomarsh@example.com');
});
test('selected image uses a From address only when the independently read identity matches and placement is known',()=>{
 const c={discoveryKind:'image',sourceSender:{name:"Anna O'Marsh",email:'aomarsh@example.com'},sourceRows:["From: Anna O'Marsh <aomarsh@example.com>"],discovery:{start:1}};
 assert.equal(p.selectedSenderEmail(c,"Anna O'Marsh",shortCard),'aomarsh@example.com');
 assert.equal(p.selectedSenderEmail({...c,discovery:{...c.discovery,alignmentUncertain:true}},"Anna O'Marsh",shortCard),'');
 assert.equal(p.selectedSenderEmail(c,'Other Person',shortCard),'');
});
