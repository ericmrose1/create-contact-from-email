// Synthetic regression tests only. Real customer emails remain private.
const assert=require('node:assert/strict');
const {discover}=require('./discovery.js');
const t=(name,fn)=>{fn();console.log('PASS '+name)};
t('unfamiliar job title and company are not rejection criteria',()=>{
  assert.equal(discover({body:'Example Person\nSpecialized Function\nExample Organization\n212-555-0100'}).length,1);
});
t('image referral is independent of current correspondent',()=>{
  const c=discover({body:'Hello colleague,\n\nPlease contact the person listed in the image.\n\nCurrent Correspondent\nExample Organization\n212-555-0100',images:[{id:'1',position:3,discoveryText:'Referred Person\nDifferent Organization\n303-555-0100\nreferral@example.com'}]});
  assert.equal(c.length,2);assert.equal(c.filter(x=>x.kind==='image').length,1);
});
t('same graphic can represent two physical occurrences',()=>{
  const text='Example\n212-555-0100\nperson@example.com';
  const c=discover({images:[{id:'1',position:1,discoveryText:text},{id:'2',position:10,discoveryText:text}]});
  assert.equal(c.length,2);assert.notEqual(c[0].id,c[1].id);
});
t('unrelated photograph without contact evidence is excluded',()=>{
  assert.equal(discover({images:[{id:'1',position:0,discoveryText:'Construction progress'}]}).length,0);
});
t('own contact is excluded',()=>{
  assert.equal(discover({body:'Example Person\nExample Organization\nperson@example.com',ownEmail:'person@example.com'}).length,0);
});
t('quoted occurrences remain separate',()=>{
  assert.equal(discover({body:'Example Person\nExample Organization\n212-555-0100\nFrom: Other Person\nSent: Today\nExample Person\nExample Organization\n212-555-0100'}).length,2);
});
t('repeated signatures without intervening headers remain separate',()=>{
  const block='Example Person\nExample Organization\n212-555-0100\nperson@example.com';
  assert.equal(discover({body:block+'\n'+block}).length,2);
});
t('split name display label retains original lines',()=>{
  const c=discover({body:'Given\nFamily\nUnfamiliar Role\n212-555-0100'})[0];
  assert.equal(c.label,'Given Family');assert.ok(c.preview.startsWith('Given\nFamily'));
});
t('short caption does not cut off the opening signature line',()=>{
  const c=discover({body:'Example Person | Example Organization | Unfamiliar Role\nMaking It Work For Everyone!\n212-555-0100'})[0];
  assert.ok(c.label.startsWith('Example Person'));assert.ok(c.preview.includes('Making It Work For Everyone!'));
});
t('schedule heading and time rows are not signature opening lines',()=>{
  const c=discover({body:'Next week I am available as follows:\nFriday 11/13 at 11:00am or at 2:00pm\nExample Person\nExample Organization\n212-555-0100'});
  assert.equal(c.length,1);assert.equal(c[0].label,'Example Person');
});
t('closing whitespace is not part of the candidate label',()=>{
  const c=discover({body:'Some correspondence.\nThank  you\nExample Person\nExample Organization\n212-555-0100'});
  assert.equal(c.length,1);assert.equal(c[0].label,'Example Person');
});
t('adjacent compact referral cards remain separate',()=>{
  const c=discover({body:'Example Organization\nPerson Alpha: (212) 555-0100\nalpha@example.test\nOther Organization\nPerson Beta: (212) 555-0101\nbeta@example.test'});
  assert.equal(c.length,2);assert.equal(c[0].label,'Person Alpha');assert.equal(c[1].label,'Person Beta');
});
t('payment destination is not a signature',()=>{
  assert.equal(discover({body:'If payment by check is mailed, use this address:\nExample Organization\n17 Main Lane, Example City, NY 11743'}).length,0);
});
t('a copied form Page URL is not a signature',()=>{
  assert.equal(discover({body:'1\nPage Url\nhttps://example.test/request'}).length,0);
});
