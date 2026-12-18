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
