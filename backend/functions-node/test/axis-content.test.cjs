const {test}=require('node:test'),a=require('node:assert/strict'),fs=require('fs'),vm=require('vm'),path=require('path'),{createDomain}=require('../src/domain.cjs');
function setup(){const d=createDomain(()=>{throw Error('UNEXPECTED_EXTERNAL_IO')});vm.runInContext(fs.readFileSync(path.resolve(__dirname,'../../../activities/v2/199_act_axis_content.gs'),'utf8'),d.context);const run=(fn,x)=>JSON.parse(d.run(fn,x));return {d,run};}
function fixture(n=8){return {schemaVersion:'axis-content-v1',id:'EIXOS_20261102',revision:1,nature:'ORIENTATIVE',documentedUpdatedAt:'2026-04-12T13:08:04-04:00',guideReference:'Orientative synthetic source',sources:[{title:'Synthetic guide',modifiedTime:'2026-01-01T00:00:00Z',textSha256:'a'.repeat(64)}],items:Array.from({length:n},(_,i)=>({code:'EIXO_0'+(i+1),order:i+1,roman:['I','II','III','IV','V','VI','VII','VIII','IX','X'][i]||String(i+1),name:'Axis '+i,shortName:'Axis',formLabel:'Axis '+i,summary:'Summary',active:true,documentedUpdatedAt:'2026-04-12T13:08:04-04:00',examples:['Example'],keywords:['Keyword'],disciplines:['Discipline'],guide:{scope:'Full guide scope',examples:['Full example'],keywords:['Full keyword'],disciplines:['Full discipline']},administrativeNotes:'PRIVATE_NORMALIZATION_SENTINEL',reference:{path:'presentationPolicyReferences/EIXO_0'+(i+1),revision:1}}))};}
const sign=(run,v)=>run('v=>({...v,contentHash:f4Core_().hash(v)})',v);

test('closed public projection uses canonical publicPages; all 8 complete; no private notes/reference or legacy sheet sections',()=>{const {run}=setup(),v=sign(run,fixture()),before=JSON.stringify(v),r=run('v=>f4AxisContent_().publish(v,{contentHash:v.contentHash,revision:v.revision},"2026-11-02T16:00:00Z")',v);a.equal(r.pages.length,8);a.equal(r.index.sections.length,8);a(r.pages.every(p=>p.sections.length===5&&p.sourceHash===v.contentHash));a(!JSON.stringify(r).includes('PRIVATE_NORMALIZATION'));a(!JSON.stringify(r).includes('presentationPolicyReferences'));a(!JSON.stringify(r).includes('Exemplos da planilha'));a(!JSON.stringify(r).includes('Classifica'));a(!JSON.stringify(r).includes('EIXOS_TEMATICOS_OFICIAIS'));a.equal(JSON.stringify(v),before);});

test('public projection includes complementary-info section only when populated',()=>{const {run}=setup(),f=fixture();f.items[0].complementaryInfo='Orientacao adicional do eixo.';const v=sign(run,f),r=run('v=>f4AxisContent_().publish(v,{contentHash:v.contentHash,revision:v.revision},"2026-11-02T16:00:00Z")',v);a.equal(r.pages[0].sections.length,6);a.equal(r.pages[0].sections[5].id,'complementary-info');a.equal(r.pages[0].sections[5].text,'Orientacao adicional do eixo.');a.equal(r.pages[1].sections.length,5);});

test('public projection supports dynamic quantity of axes (e.g. 9 axes)',()=>{const {run}=setup(),v=sign(run,fixture(9)),r=run('v=>f4AxisContent_().publish(v,{contentHash:v.contentHash,revision:v.revision},"2026-11-02T16:00:00Z")',v);a.equal(r.pages.length,9);a.equal(r.index.sections.length,9);});

test('future content changes never match existing approval; draft not auto published',()=>{const {run}=setup(),v=sign(run,fixture());a.throws(()=>run('v=>{v.items[0].guide.scope="changed";return f4AxisContent_().publish(v,{contentHash:v.contentHash,revision:v.revision},"2026-11-02T16:00:00Z")}',v));a.throws(()=>run('v=>f4AxisContent_().publish(v,{contentHash:"a".repeat(64),revision:1},"2026-11-02T16:00:00Z")',v));});

for(const [name,patch]of Object.entries({empty:v=>v.items=[],duplicate_code:v=>v.items[1].code=v.items[0].code,duplicate_order:v=>v.items[1].order=v.items[0].order,invalid_code:v=>v.items[0].code='bad code',normative:v=>v.nature='NORMATIVE',oversized:v=>v.items[0].guide.scope='x'.repeat(8001)}))test('reject '+name,()=>{const {run}=setup(),v=fixture();patch(v);a.throws(()=>run('v=>f4AxisContent_().validate(v)',sign(run,v)));});

for(const mode of ['authorized','denied','revoked','stale-reference','stale-pointer'])test('administrative snapshot '+mode,()=>{const {run}=setup(),v=sign(run,fixture());const fn=`x=>{const get=p=>{if(p==='canonicalEditorial/EIXOS_CURRENT')return {schemaVersion:'axis-publication-v1',contentId:x.v.id,contentHash:x.mode==='stale-pointer'?'a'.repeat(64):x.v.contentHash,revision:1};if(p==='canonicalEditorial/'+x.v.id)return x.v;const axis=x.v.items.find(a=>a.reference.path===p);return axis?{id:axis.code,usage:'THEMATIC_AXIS',approved:true,active:axis.active,revision:x.mode==='stale-reference'?2:1,name:axis.name,description:axis.summary}:null;};return f4AxisContentRead_({clock:()=>1000,identity:{expiresAt:60000},ports:{commandAccess:()=>false,readWithAuthoritySnapshot:fn=>fn(proofs=>{if(proofs.length!==1||x.mode==='revoked')throw Error('REVOKED')},get),readAuthority:(paths,self,cap)=>{if(cap!=='ACTIVITY_BOARD_READ'||self!==false||paths[0]!=='activityAttendanceRegistry/current'||x.mode==='denied')throw Error('DENIED');return {proof:'existing-policy'};}}});}`;if(mode==='authorized'){const r=run(fn,{v,mode});a(r.ok);a.equal(r.data.items.length,8);a.equal(r.data.validUntil,60000);a.equal(r.data.items[0].administrativeNotes,'PRIVATE_NORMALIZATION_SENTINEL');}else a.throws(()=>run(fn,{v,mode}));});

test('classify change distinguishes editorial and structural adjustments',()=>{
 const {run}=setup(),v=fixture();
 const editorialPatch=JSON.parse(JSON.stringify(v.items));
 editorialPatch[0].summary='Novo resumo editorial';
 editorialPatch[0].guide.scope='Novo escopo editorial';
 const r1=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:editorialPatch});
 a.equal(r1.changeType,'REVIEW_REQUIRED');
 
 const structuralDeactivate=JSON.parse(JSON.stringify(v.items));
 structuralDeactivate[0].active=false;
 const r2=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:structuralDeactivate});
 a.equal(r2.changeType,'STRUCTURAL');
 
 const structuralReorder=JSON.parse(JSON.stringify(v.items));
 structuralReorder[0].order=2;
 structuralReorder[1].order=1;
 const r3=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:structuralReorder});
 a.equal(r3.changeType,'EDITORIAL');
 
 const structuralNewAxis=JSON.parse(JSON.stringify(v.items));
 structuralNewAxis.push({...v.items[0],code:'EIXO_09',order:9,roman:'IX'});
 const r4=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:structuralNewAxis});
 a.equal(r4.changeType,'STRUCTURAL');
 
 const structuralName=JSON.parse(JSON.stringify(v.items));
 structuralName[0].name='Nova Denominação do Eixo';
 const r5=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:structuralName});
 a.equal(r5.changeType,'STRUCTURAL');
 
 const structuralShortName=JSON.parse(JSON.stringify(v.items));
 structuralShortName[0].shortName='Novo Curto';
 const r6=run('x=>f4AxisContent_().classifyChange(x.prior,x.next)',{prior:v.items,next:structuralShortName});
 a.equal(r6.changeType,'STRUCTURAL');
});
