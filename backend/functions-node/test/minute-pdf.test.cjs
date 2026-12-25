const {test}=require('node:test'),a=require('node:assert/strict'),{renderMinutePdf,VERSION}=require('../src/minute-pdf.cjs');
function sample(){return {id:'GOV_'+'a'.repeat(32),revision:4,title:'Ata de homologação',meetingDate:'2026-11-04',body:'Discussão sintética preservada.',references:[],updatedAt:1793840400000,minutes:{number:'DEV-PDF-01',meetingType:'Ordinária',fullText:'A Diretoria sintética reuniu-se para homologação documental. Não houve deliberação institucional real.',documentLayoutVersion:VERSION,images:[],state:'ARCHIVED',contentRevision:1,composition:{people:[{personId:'S1',name:'Pessoa sintética',functions:[{roleKey:'DIRETOR_ADMINISTRATIVO'}]}]},attendance:[{personId:'S1',presence:'PRESENT'}],manifestations:[{personId:'S1',action:'APPROVE_SIGN',contentRevision:1,at:1793840400000,functions:[{roleKey:'DIRETOR_ADMINISTRATIVO'}]}],archive:{at:1793840400000,contentHash:'a'.repeat(64)}}};}
test('PDF is deterministic, searchable, version-bound and does not mutate the archive',()=>{const r=sample(),before=JSON.stringify(r),p=renderMinutePdf(r),other=renderMinutePdf(r);a.deepEqual(p.bytes,other.bytes);a.equal(JSON.stringify(r),before);a.equal(p.sourceHash,r.minutes.archive.contentHash);a(p.bytes.subarray(0,5).equals(Buffer.from('%PDF-')));a(p.bytes.includes(Buffer.from('/ToUnicode')));a.equal(p.pages,1);});
test('long narrative paginates; draft denied as final; changed layout and image rejected',()=>{const r=sample();r.minutes.fullText=Array(45).fill(r.minutes.fullText).join('\n\n');a(renderMinutePdf(r).pages>1);r.minutes.state='DRAFT';a.throws(()=>renderMinutePdf(r),/INVALID/);r.minutes.state='ARCHIVED';r.minutes.documentLayoutVersion='UNKNOWN';a.throws(()=>renderMinutePdf(r),/INVALID/);r.minutes.documentLayoutVersion=VERSION;r.minutes.images=[{mime:'image/png',base64:'AAAA',sha256:'0'.repeat(64),caption:'Sintético'}];a.throws(()=>renderMinutePdf(r),/IMAGE_INVALID/);});
module.exports={sample};

test('immutable PDF bytes are independent of host timezone',()=>{const previous=process.env.TZ;try{process.env.TZ='UTC';const utc=renderMinutePdf(sample());process.env.TZ='America/Cuiaba';a.deepEqual(renderMinutePdf(sample()).bytes,utc.bytes);}finally{if(previous===undefined)delete process.env.TZ;else process.env.TZ=previous;}});

test('automatic expired-deadline archive PDF renders missing absent acknowledgments and automatic origin without altering legacy output',()=>{
 const legacy=renderMinutePdf(sample());
 const autoRec=sample();
 autoRec.minutes.composition.people.push({personId:'S2',name:'Ausente Sintetico',functions:[{roleKey:'DIRETOR_EXTENSAO'}]});
 autoRec.minutes.attendance.push({personId:'S2',presence:'ABSENT'});
 autoRec.minutes.archive={
  at:1793840400000+72*3600000,
  origin:'AUTOMATIC_DEADLINE_EXPIRED',
  contentHash:'a'.repeat(64),
  deadlineApplied:{hours:72,parameterRevision:1,startedAt:1793840400000,dueAt:1793840400000+72*3600000},
  unacknowledgedAbsent:[{personId:'S2',name:'Ausente Sintetico',functions:[{roleKey:'DIRETOR_EXTENSAO'}]}]
 };
 const autoPdf=renderMinutePdf(autoRec);
 a(autoPdf.bytes.subarray(0,5).equals(Buffer.from('%PDF-')));
 a.equal(autoPdf.renderer,VERSION);
 a.notDeepEqual(autoPdf.bytes,legacy.bytes);
 a(autoPdf.size>legacy.size);
 a.deepEqual(renderMinutePdf(sample()).bytes,legacy.bytes);
});
