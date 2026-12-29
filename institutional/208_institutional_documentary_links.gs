// Documentary evidence only. A link never votes, approves or enacts a norm.
function f4InstitutionalDocumentaryLinks_(){
 const C=f4Core_(),F=f4Firestore_(),N=C.need,hash=v=>C.hash(F.encode(v));
 const modalities=['MEETING_MINUTES','ELECTRONIC_DELIBERATION_TERM'];
 const purposes=['APPROVAL','AMENDMENT','REVOCATION'];
 const text=(v,max,min=1)=>typeof v==='string'&&v===v.trim()&&v.length>=min&&v.length<=max&&!/[\x00-\x1f]/.test(v);
 function normalize(get,input,old){
  if(!Object.hasOwn(input,'documentaryEvidence'))return old?.documentaryEvidence||null;
  const d=input.documentaryEvidence;
  if(d===null){N(!old?.documentaryEvidence,'DOCUMENTARY_EVIDENCE_REQUIRED');return null;}
  C.exact(d,['modality','documentDate','documentDatePrecision','documentAuthors','sourceDescription','sourceSha256','relations']);
  N(modalities.includes(d.modality)&&(!input.minutes||d.modality==='MEETING_MINUTES'),'DOCUMENTARY_MODALITY_INVALID');
  N(['DAY','MONTH','YEAR','UNKNOWN'].includes(d.documentDatePrecision),'COMMAND_PAYLOAD_INVALID');
  const pattern={DAY:/^\d{4}-\d{2}-\d{2}$/,MONTH:/^\d{4}-(0[1-9]|1[0-2])$/,YEAR:/^\d{4}$/};
  N(d.documentDatePrecision==='UNKNOWN'?d.documentDate===null:typeof d.documentDate==='string'&&pattern[d.documentDatePrecision].test(d.documentDate),'DOCUMENTARY_DATE_INVALID');
  if(d.documentDatePrecision==='DAY')N(Number.isFinite(Date.parse(d.documentDate+'T12:00:00Z'))&&new Date(d.documentDate+'T12:00:00Z').toISOString().slice(0,10)===d.documentDate,'DOCUMENTARY_DATE_INVALID');
  N(Array.isArray(d.documentAuthors)&&d.documentAuthors.length>0&&d.documentAuthors.length<=20&&d.documentAuthors.every(a=>text(a,160))&&new Set(d.documentAuthors).size===d.documentAuthors.length,'COMMAND_PAYLOAD_INVALID');
  N(text(d.sourceDescription,1500,10)&&/^[a-f0-9]{64}$/.test(d.sourceSha256)&&Array.isArray(d.relations)&&d.relations.length<=10,'COMMAND_PAYLOAD_INVALID');
  N(new Set(d.relations.map(r=>r.normVersionId+'|'+r.relation)).size===d.relations.length,'DOCUMENTARY_RELATION_DUPLICATE');
  const relations=d.relations.map(r=>{
   C.exact(r,['normVersionId','expectedNormRevision','expectedNormHash','relation','evidence']);
   N(C.id(r.normVersionId)&&C.rev(r.expectedNormRevision)&&/^[a-f0-9]{64}$/.test(r.expectedNormHash)&&purposes.includes(r.relation)&&text(r.evidence,1500,10),'COMMAND_PAYLOAD_INVALID');
   const norm=get('institutionalNormVersions/'+r.normVersionId);
   N(norm&&norm.id===r.normVersionId&&norm.revision===r.expectedNormRevision&&hash(norm)===r.expectedNormHash,'NORMATIVE_VERSION_CONFLICT');
   // Hash and revision pin the precise normative text, not its current status.
   // Author names and source declarations are evidence, not verified votes.
   return {...r,normVersion:norm.version,verification:'PENDING_VERIFICATION'};
  });
  return {...d,relations,approvalMeaning:'DOCUMENTARY_EVIDENCE_ONLY',votingImplemented:false};
 }
 function input(d){if(!d)return null;return Object.fromEntries(['modality','documentDate','documentDatePrecision','documentAuthors','sourceDescription','sourceSha256'].map(k=>[k,d[k]]).concat([['relations',d.relations.map(r=>Object.fromEntries(['normVersionId','expectedNormRevision','expectedNormHash','relation','evidence'].map(k=>[k,r[k]])))]]));}
 function page(records,q){
  if(!q)return {records};
  C.exact(q,['query','meetingType','boardId','state','from','to','normVersionId','page',...['procedureType','proposer','documentId','section','bucket','personQuery','roleKey'].filter(k=>Object.hasOwn(q,k))]);
  const sections=['procedures','minutes','records','archive'],buckets=['','mine','ongoing','completed','history','closed','draft','review','archived','evidence','relations'];
  N(!Object.hasOwn(q,'section')||sections.includes(q.section),'COMMAND_PAYLOAD_INVALID');N(!Object.hasOwn(q,'bucket')||buckets.includes(q.bucket),'COMMAND_PAYLOAD_INVALID');
  const belongs=r=>!q.section||q.section==='archive'||q.section==='procedures'&&r.kind==='BOARD_PROCEDURE'||q.section==='minutes'&&!!r.minutes||q.section==='records'&&!r.minutes&&r.kind!=='BOARD_PROCEDURE';
  const bucket=r=>{const s=r.procedure?.state||r.minutes?.state||r.documentaryState;switch(q.bucket){case 'mine':return r.presentation?.myAction===true;case 'ongoing':return ['OPEN','DRAFT','CONSENT_PENDING','DEFENSE_PENDING','SUSPENDED_COMPOSITION'].includes(s);case 'completed':return ['APPROVED','RECORDED','REJECTED','INSUFFICIENT_MANIFESTATIONS'].includes(s);case 'history':return ['APPROVED','RECORDED','REJECTED','INSUFFICIENT_MANIFESTATIONS','CANCELLED','ARCHIVED'].includes(s)||r.procedure?.enactment?.state==='ENACTED'||r.procedure?.type==='ADVISOR_UPDATE';case 'closed':return ['ARCHIVED','CANCELLED'].includes(s);case 'draft':return ['DRAFT','CORRECTIONS_REQUESTED'].includes(s);case 'review':return ['IN_REVIEW','UNDER_REVIEW'].includes(s);case 'archived':return s==='ARCHIVED';case 'evidence':return s==='EVIDENCE_PENDING'||!!r.references?.length;case 'relations':return !!r.documentaryEvidence?.relations?.length;default:return true;}};
  records=records.filter(r=>belongs(r)&&bucket(r));
  for(const k of ['procedureType','proposer','documentId','personQuery','roleKey'])if(Object.hasOwn(q,k))N(typeof q[k]==='string'&&q[k].length<=100,'COMMAND_PAYLOAD_INVALID');
  for(const k of ['query','meetingType','boardId','state','normVersionId'])N(typeof q[k]==='string'&&q[k].length<=100,'COMMAND_PAYLOAD_INVALID');
  for(const k of ['from','to'])N(q[k]===''||/^\d{4}-\d{2}-\d{2}$/.test(q[k])&&Number.isFinite(Date.parse(q[k]+'T12:00:00Z')),'COMMAND_PAYLOAD_INVALID');
  N((!q.from||!q.to||q.from<=q.to)&&Number.isInteger(q.page)&&q.page>=1&&q.page<=100,'COMMAND_PAYLOAD_INVALID');
  const norm=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
  const date=r=>r.meetingDate||(Number.isSafeInteger(r.procedure?.createdAt)?new Date(r.procedure.createdAt-4*3600000).toISOString().slice(0,10):'');
  const rows=records.filter(r=>(!q.query||norm([r.title,r.body,r.minutes?.number,r.minutes?.agenda,r.procedure?.object].join(' ')).includes(norm(q.query)))&&(!q.personQuery||norm([r.presentation?.personName,r.procedure?.target?.personId,r.procedure?.proposer].filter(Boolean).join(' ')).includes(norm(q.personQuery)))&&(!q.roleKey||norm([r.presentation?.roleName,r.procedure?.target?.roleName,r.procedure?.target?.roleId].filter(Boolean).join(' ')).includes(norm(q.roleKey)))&&(!q.meetingType||norm(r.minutes?.meetingType||'').includes(norm(q.meetingType)))&&(!q.boardId||(r.minutes?.boardId||r.procedure?.boardId)===q.boardId)&&(!q.state||(r.minutes?.state||r.procedure?.state||r.documentaryState)===q.state)&&(!q.from||date(r)&&date(r)>=q.from)&&(!q.to||date(r)&&date(r)<=q.to)&&(!q.normVersionId||r.documentaryEvidence?.relations.some(l=>l.normVersionId===q.normVersionId))&&(!q.procedureType||r.procedure?.type===q.procedureType)&&(!q.proposer||r.procedure?.proposer===q.proposer)&&(!q.documentId||r.procedure?.documents.some(d=>d.recordId===q.documentId)||r.references?.some(d=>d.targetId===q.documentId))).sort((a,b)=>date(b).localeCompare(date(a))||a.id.localeCompare(b.id));
  return {records:rows.slice((q.page-1)*10,q.page*10),pagination:{page:q.page,pages:Math.max(1,Math.ceil(rows.length/10)),total:rows.length,pageSize:10},filters:q};
 }
 return {normalize,input,hash,modalities,purposes,page};
}
