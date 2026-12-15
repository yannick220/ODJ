const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const crypto=require('node:crypto');
const source=fs.readFileSync(require('node:path').join(__dirname,'../apps-script/Code.gs'),'utf8');
const secret='a'.repeat(64),otherSecret='b'.repeat(64);
const hash=value=>crypto.createHash('sha256').update(value).digest('base64');

function sheet(values){
 return {
  values:structuredClone(values),writes:[],
  getLastRow(){return this.values.length},getMaxRows(){return 1000},
  deleteRow(row){this.values.splice(row-1,1)},
  getRange(row,column,height=1,width=1){
   const self=this;
   return {
    setNumberFormat(){return this},
    getDisplayValues(){return self.values.slice(row-1,row-1+height).map(r=>r.slice(column-1,column-1+width))},
    setValues(rows){self.writes.push({row,column,rows:structuredClone(rows)});rows.forEach((r,i)=>{self.values[row-1+i]??=[];r.forEach((v,j)=>self.values[row-1+i][column-1+j]=v)});return this}
   };
  }
 };
}
function fixture(){
 const meetings=sheet([['ID','Date','Statut'],['active','2026-12-17','active'],['archive','2026-12-02','archive']]);
 const points=sheet([['ID','Reunion','Titre','Description','Creation','Auteur'],
  ['mine','active','Mon point','Ligne 1\n\nLigne 3','15/12/2026 20:00:00',hash(secret)],
  ['theirs','active','Autre point','Description','15/12/2026 20:01:00',hash(otherSecret)],
  ['old','archive','Ancien point','Archives','02/12/2026 12:00:00',hash(secret)]]);
 const context=vm.createContext({Utilities:{base64Encode:v=>v,computeDigest:(_,v)=>hash(v),DigestAlgorithm:{SHA_256:'sha256'}}});
 vm.runInContext(source,context);
 return {points,call:q=>context.act_(q,meetings,points,{getDisplayValue:()=>''},{})};
}
const edit={action:'modifierPoint',id:'mine',reunionId:'active',secret,titre:'Titre modifié',description:'Nouvelle description'};

test('editing changes only title and description, preserving ID, owner, date, order and other points',()=>{
 const f=fixture(),before=structuredClone(f.points.values);
 assert.equal(f.call(edit).id,'mine');
 assert.equal(f.points.values.length,before.length);
 assert.deepEqual(f.points.values[1],['mine','active',edit.titre,edit.description,before[1][4],before[1][5]]);
 assert.deepEqual(f.points.values.slice(2),before.slice(2));
 assert.deepEqual(f.points.writes[0],{row:2,column:3,rows:[[edit.titre,edit.description]]});
});
test('another author, missing point, archived point and stale meeting cannot be edited',()=>{
 for(const change of [{secret:otherSecret},{id:'missing'},{id:'old'},{reunionId:'archive'},{secret:''}]){
  const f=fixture(),before=structuredClone(f.points.values);
  assert.throws(()=>f.call({...edit,...change}),/non autorisée|Recharge|auteur absent/);
  assert.deepEqual(f.points.values,before);
 }
});
test('empty or invalid text is rejected without writes; description may be cleared',()=>{
 for(const change of [{titre:'  '},{titre:'x'.repeat(501)},{titre:3},{description:'x'.repeat(40001)},{description:{}}]){
  const f=fixture();assert.throws(()=>f.call({...edit,...change}),/invalide/);assert.equal(f.points.writes.length,0);
 }
 const f=fixture();f.call({...edit,description:''});assert.equal(f.points.values[1][3],'');
});
test('text beginning with spreadsheet formula characters stays literal',()=>{
 for(const prefix of ['=','+','@',"'",'-']){
  const f=fixture();f.call({...edit,titre:prefix+'titre',description:prefix+'description'});
  assert.equal(f.points.writes[0].rows[0][0],"'"+prefix+'titre');
  assert.equal(f.points.writes[0].rows[0][1],"'"+prefix+'description');
 }
});
test('shared reads advertise editing and never expose author hashes',()=>{
 const f=fixture(),state=f.call({action:'lecture'});
 assert.equal(state.capabilities.editPoints,1);assert.equal(state.capabilities.reportPoints,1);
 assert.equal(state.points.length,2);
 assert.equal(JSON.stringify(state).includes(hash(secret)),false);
 assert.deepEqual(Array.from(f.call({action:'mesPoints',secret}).ids),['mine','old']);
});
