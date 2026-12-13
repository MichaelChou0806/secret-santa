// 執行方式：node tests/ring.test.js gas
// 抽籤邏輯測試
const fs=require('fs'),vm=require('vm');
const ctx={module:{exports:{}}};vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2]+'/Ring.gs','utf8'),ctx);
const R=ctx.module.exports;
ctx.module={exports:{}};vm.runInContext(fs.readFileSync(process.argv[2]+'/Code.gs','utf8'),ctx);
const C=ctx.module.exports;
const assert=require('assert');
for(let n=3;n<=25;n++){
  const ppl=[...Array(n)].map((_,i)=>({email:'p'+i+'@x.com',name:'P'+i}));
  for(let t=0;t<400;t++){
    const rules=[{a:'p0@x.com',b:'p1@x.com',both:true},{a:'p2@x.com',b:'p0@x.com',both:false}];
    const d=R.drawSeeds(ppl,rules);
    const withSeeds=ppl.map(p=>({...p,seed:d.seeds[p.email]}));
    assert.strictEqual(JSON.stringify(R.checkSeeds(withSeeds)),JSON.stringify([]));
    const ring=R.buildRing(withSeeds);
    const recv=new Set(ring.map(r=>r.receiver.email));
    assert.strictEqual(recv.size,n);
    ring.forEach(r=>{assert.notStrictEqual(r.giver.email,r.receiver.email);});
    // 單一環：從第一人走 n 步回到自己
    const m=Object.fromEntries(ring.map(r=>[r.giver.email,r.receiver.email]));
    let cur=ppl[0].email;for(let k=0;k<n;k++)cur=m[cur];assert.strictEqual(cur,ppl[0].email);
    let s=new Set();cur=ppl[0].email;for(let k=0;k<n;k++){s.add(cur);cur=m[cur];}assert.strictEqual(s.size,n);
    if(n>=4){assert.ok(d.ok);assert.strictEqual(JSON.stringify(R.findRuleViolations(ring,rules)),JSON.stringify([]));}
  }
}
// 換 seed 後仍合法
const ppl=[{email:'a@x',name:'A',seed:5},{email:'b@x',name:'B',seed:3},{email:'c@x',name:'C',seed:9}];
assert.strictEqual(R.buildRing(ppl)[0].giver.name,'B');
assert.strictEqual(JSON.stringify(R.checkSeeds([{name:'A',seed:1},{name:'B',seed:1}])),JSON.stringify(['Seed 1 重複：A 和 B']));
assert.strictEqual(JSON.stringify(R.checkSeeds([{name:'A',seed:''}])),JSON.stringify(['A 還沒有 Seed']));
// email 遮蔽
assert.strictEqual(C.maskEmail('alex.chen@lab.edu'),'al•••••en@lab.edu');
assert.strictEqual(C.maskEmail('anna@x.com'),'a•••••a@x.com');
assert.strictEqual(C.maskEmail('bo@x.com'),'b•@x.com');
// 願望清理
const w=C.sanitizeWishes_([{title:' Mug ',link:'amazon.com/x'},{title:''},{title:'a'},{title:'b'},{title:'c'},{title:'d'},{title:'e'}]);
assert.strictEqual(w.length,4);assert.strictEqual(w[0].link,'https://amazon.com/x');
console.log('all tests passed');
