// Synthetic structure fixtures only; no private original emails in the repository.
const assert=require('node:assert/strict');
const D=require('./discovery.js'),A=require('./image-inventory.js');
const T=v=>({nodeType:3,nodeValue:v,textContent:v});
function E(tag,attrs={},...children){
 const el={nodeType:1,tagName:tag.toUpperCase(),childNodes:children.map(c=>typeof c==='string'?T(c):c),style:{},getAttribute:n=>attrs[n]??null,closest(q){let p=this;while(p){if(p.tagName===q.toUpperCase())return p;p=p.parent;}return null}};
 for(const c of el.childNodes)c.parent=el;
 Object.defineProperty(el,'textContent',{get(){return this.childNodes.map(x=>x.textContent).join('')}});
 return el;
}
const inventory=nodes=>A.inventory('',class{parseFromString(){return {body:E('body',{},...nodes)}}});
const p=s=>E('p',{},s);
const marker=(name,...nodes)=>E('div',{id:'Signature','data-signature-name':name},...nodes);
const standard=(name='Example Person')=>[p(name),p('Example Corporation'),p('212-555-0100'),p('person@example.test')];
async function run(){
 const checks=[];const check=(name,value)=>{assert.ok(value,name);checks.push(name)};
 let inv=inventory([p('Cheers,'),p('Example'),marker('Example Person',E('table',{},E('tr',{},E('td',{},E('img',{src:'cid:logo.png@id',width:'93',height:'133'})),E('td',{},p('Example Person'),p('Owner | Operator'),p('m: 212-555-0100'),p('e: person@example.test'),p('Shop Address:'),p('17 Main Lane, Albany NY 12207'))))),p('From: Other'),...standard('Another Person')]);
 let observations=[{...inv.images[0],discoveryText:'EXAMPLE\nCABINETRY',status:'examined'}];let c=A.combine(inv,observations,D);
 check('Table signature retains full span, logo membership and address',c.length===2&&c[0].kind==='hybrid'&&c[0].label==='Example Person'&&c[0].preview.includes('Shop Address:\n17 Main Lane, Albany NY 12207')&&!c[0].preview.includes('Cheers')&&c[0].imageIds.length===1);
 check('Unmarked signature after marked signature retained',c[1].label==='Another Person');
 inv=inventory([marker('Example Person',...standard()),p('From: Earlier'),marker('Example Person',...standard())]);c=A.combine(inv,[],D);
 check('Same HTML id and identity are separate physical signatures',c.length===2&&c[0].id!==c[1].id);
 c=A.reconcileRepresentations(inv,c,inv.body,D);
 check('Two representations reconcile by occurrence, not identity',c.length===2);
 inv=inventory([marker('Example Person',E('div',{'data-signature-name':'Example Person'},...standard()),p('Shop Address:'),p('17 Main Lane, Albany NY 12207'))]);c=A.combine(inv,[],D);
 check('Nested markers retain single outer extent',c.length===1&&c[0].preview.includes('Shop Address:'));
 inv=inventory([marker('',marker('Example Person',...standard()),marker('Another Person',p('Another Person'),p('Another Company'),p('303-555-0101'),p('another@example.test')))]);c=A.combine(inv,[],D);
 check('Multiple nested marked contacts remain separate',c.length===2);
 inv=inventory([marker('Owner Person',p('Owner Person'),p('owner@example.test')),p('From: Another'),marker('Example Person',...standard())]);c=A.combine(inv,[],D,{ownName:'Owner Person',ownEmail:'owner@example.test'});
 check('Own marked signature excluded without losing independent contact',c.length===1&&c[0].label==='Example Person');
 inv=inventory([marker('Example Person',p('Example Person'),E('a',{href:'https://example.test'},p('Company website')))]);c=A.combine(inv,[],D);
 check('Explicit sparse marker and link retained',c.length===1&&c[0].links.length===1&&c[0].links[0].href==='https://example.test');
 let plain=A.plainInventory('His contact is:\n[cid:one.png@id]\nFrom: Another\nAnother Person\nAnother Corporation\n212-555-0100');
 const attachments=[{id:'one',name:'one.png',contentId:'one.png@id',isInline:true},{id:'other',name:'other.png',isInline:true},{id:'file',name:'unrelated.png',isInline:false}];
 plain=A.addUnplacedInline(plain,attachments);
 const calls=[];observations=await A.observe(plain,attachments,att=>{calls.push(att.id);return att.id==='one'?'Example Person\n303-555-0100\nperson@example.test':'Another Person\n505-555-0100\nanother@example.test'});c=A.combine(plain,observations,D);
 check('Plain CID and unplaced inline image inventoried; ordinary attachment ignored',calls.join(',')==='one,other'&&c.some(x=>x.alignmentUncertain)&&c.filter(x=>x.kind==='image').length===2);
 const block='Example Person\nExample Corp\n212-555-0100\nperson@example.test',two='Another Person\nAnother Corp\n303-555-0100\nanother@example.test';
 inv={rows:block.split('\n'),body:block,containers:[]};c=A.reconcileRepresentations(inv,A.combine(inv,[],D),block+'\n\n'+two,D);
 check('Independent unclaimed plain-only contact preserved',c.length===2&&c[1].label==='Another Person');
 const body='Business Address:\nExample LLC\n5355 N Highway 33 Example, ID 83452\n\nShop Address:\n146 Rodeo Drive Example, ID 83422\n\nWe can do that in the coming year.\nCheers,\nExample\n\nExample Person\nOwner | Operator\nm: 307-413-0100\ne: person@example.test\n\nShop Address:\n146 Rodeo Drive, Example ID 83452\n\nFrom: Other Person';
 c=D.textChoices(body);check('Plain fallback keeps signature address and excludes separate body address',c.length===1&&c[0].label==='Example Person'&&c[0].preview.endsWith('146 Rodeo Drive, Example ID 83452'));

 // Deduplication is a separate final display step; physical discovery stays
 // exhaustive, so repeated signatures and variants remain auditable.
 const simple='Example Person\nExample Corporation\n212-555-0100\nperson@example.test';
 const cand=(id,text=simple,kind='text',imageIds=[])=>({id,kind,preview:text,start:0,end:3,imageIds});
 const sigs=[cand('a'),cand('b',simple),cand('c',simple.replace('0100','0101')),cand('d',simple+'\n17 Main Lane, Albany NY 12207')];
 let distinct=A.distinctChoices({links:[]},sigs,[]);
 check('Identical text copies excluded; different phone or added address retained',distinct.length===3&&distinct[0].duplicateCount===2&&distinct[0].duplicateOccurrenceIds.join(',')==='a,b'&&sigs.length===4);
 distinct=A.distinctChoices({links:[]},[cand('a'),cand('b',simple.replace('Example Corporation','New Corporation')),cand('c',simple.replace('Example Person','Example Person\nOwner'))],[]);
 check('Changed employer or title is a separate choice',distinct.length===3);
 distinct=A.distinctChoices({links:[]},[{...cand('a'),links:[{text:'Website',href:'https://example.test/one'}]},{...cand('b'),links:[{text:'Website',href:'https://example.test/two'}]}],[]);
 check('Different hyperlink destinations not collapsed',distinct.length===2);
 const pics=[{id:'x',status:'examined',imageFingerprint:'same-original-bytes',discoveryText:'Example Person'},{id:'y',status:'examined',imageFingerprint:'same-original-bytes',discoveryText:'Example Person typo'},{id:'z',status:'examined',imageFingerprint:'different-original-bytes',discoveryText:'Example Person'}];
 distinct=A.distinctChoices({links:[]},[cand('a','Example Person','image',['x']),cand('b','Example Person typo','image',['y']),cand('c','Example Person','image',['z'])],pics);
 check('Identical original graphics excluded despite OCR variation; changed graphic retained',distinct.length===2&&distinct[0].duplicateCount===2);
 distinct=A.distinctChoices({links:[]},[cand('a',simple,'hybrid',['x']),cand('b',simple,'hybrid',['y']),cand('c',simple,'hybrid',['z']),cand('d',simple.replace('0100','0101'),'hybrid',['x'])],pics);
 check('Hybrid duplicate requires equal visible text and graphics',distinct.length===3&&distinct[0].duplicateCount===2);
 const uncertain=[{id:'u',status:'unread'},{id:'v',status:'unread'}];
 distinct=A.distinctChoices({links:[]},[cand('a',simple,'hybrid',['u']),cand('b',simple,'hybrid',['v'])],uncertain);
 check('Unreadable graphics prevent duplicate exclusion',distinct.length===2);
 distinct=A.distinctChoices({links:[]},[cand('a'),{...cand('b'),alignmentUncertain:true}],[]);
 check('Uncertain physical alignment remains selectable',distinct.length===2);
 distinct=A.distinctChoices({links:[]},[cand('a','Example','image',['x']),{...cand('b','Example','image',['y'])}],pics.map(im=>im.id==='y'?{...im,href:'https://example.test/different'}:im));
 check('Same image with different link remains selectable',distinct.length===2);


 distinct=A.distinctChoices({links:[]},[cand('a'),cand('b',simple.replace('Example Person','EXAMPLE Person')),cand('c',simple.replace('Example Corporation','Example  Corporation')),cand('d',simple.replace('212-555-0100','212.555.0100')),cand('e',simple+'\n')],[]);
 check('No case, internal whitespace, punctuation or captured line normalization',distinct.length===5);
 const rawRows=['Example Person','Example Corporation','person@example.test <mailto:person@example.test>','212-555-0100','Example Person','Example Corporation','person@example.test <mailto:different@example.test>','212-555-0100'];
 distinct=A.distinctChoices({rows:rawRows,format:'plain'},[cand('a'),{...cand('b'),start:4,end:7}],[]);
 check('Different original inline link wrappers are not hidden by display cleanup',distinct.length===2);
 const tiny=[{id:'tiny',position:1,status:'tiny'}];
 distinct=A.distinctChoices({rows:simple.split('\n'),links:[]},[cand('a'),cand('b')],tiny);
 check('Unassigned graphic prevents exact equality',distinct.length===2);
 const placed=[{...pics[0],position:1,width:100,height:80},{...pics[1],position:2,width:100,height:80}];
 distinct=A.distinctChoices({rows:simple.split('\n'),links:[]},[cand('a',simple,'hybrid',['x']),cand('b',simple,'hybrid',['y'])],placed);
 check('Different graphics placement retained as distinct',distinct.length===2);
 const copies=[cand('a'),cand('b'),cand('c')];const frozen=JSON.stringify(copies);
 distinct=A.distinctChoices({links:[]},copies,[]);
 check('Final exclusion retains first original and does not mutate discovery results',distinct.length===1&&distinct[0].id==='a'&&distinct[0].duplicateCount===3&&JSON.stringify(copies)===frozen);

 // Exercise the actual Outlook adapter (mocked Office callback), not only
 // the standalone filter: all physical discoveries exist before exclusion.
 const adapter=require('node:fs').readFileSync(require('node:path').resolve(__dirname,'preview.js'),'utf8');
 const chain=simple+'\nFrom: Other Person\n'+simple+'\nFrom: Earlier\n'+simple.replace('0100','0101');
 const htmlInv=A.plainInventory(chain);htmlInv.format='html';
 const stages=[];
 const wrapped={...A,inventory:()=>htmlInv,combine(...args){stages.push('discover');return A.combine(...args)},reconcileRepresentations(...args){stages.push('reconcile');return A.reconcileRepresentations(...args)},distinctChoices(...args){stages.push('exact-filter');return A.distinctChoices(...args)}};
 const win={Step1ADiscovery:D,Step1AImageInventory:wrapped};
 const Office={CoercionType:{Html:'html',Text:'text'},AsyncResultStatus:{Succeeded:'ok'}};
 new Function('window','Office','document','setTimeout','clearTimeout',adapter)(win,Office,{},()=>0,()=>{});
 const item={body:{getAsync(type,cb){cb({status:'ok',value:type==='html'?'<body>fixture</body>':chain})}},attachments:[],from:{displayName:'Other Person'}};
 const result=await win.Step1AOutlook.discoverItem(item,{},()=>{});
 check('Outlook adapter performs final exact exclusion only after discovery and reconciliation',stages.join(',')==='discover,reconcile,exact-filter'&&result.occurrences.length===3&&result.choices.length===2&&result.choices[0].duplicateCount===2);

 return checks;
}
module.exports=run;
if(require.main===module)run().then(results=>{for(const name of results)console.log('PASS '+name)}).catch(e=>{console.error(e);process.exitCode=1;});
