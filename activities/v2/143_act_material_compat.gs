// Adapts the existing material form to upload + submission. Neither step issues
// the definitive material receipt, which remains a separate review decision.
function f4ActivitiesMaterialCompat_(options){
 const M=f4ActivitiesModel_(),N=M.need,C=f4Core_(),F=f4Firestore_(),db=F.connect(options.config),ports=options.ports,clock=options.clock||Date.now;
 function begin(input){
  C.exact(input,['operationId','idApresentacao','basis','fileDescriptor']);C.exact(input.basis,['unitRevision','requirementRevision']);
  N(typeof input.idApresentacao==='string'&&input.idApresentacao.startsWith('APU_')&&M.id(input.idApresentacao.slice(4)),'VALIDATION_ERROR');
  const u=db.get('presentationUnitHeads/'+input.idApresentacao.slice(4)),p=u?.presentationRef&&db.get(M.path(u.presentationRef)),rq=p?.materialRequirementRef&&db.get(M.path(p.materialRequirementRef));
  N(u&&p&&rq&&u.revision===input.basis.unitRevision&&rq.revision===input.basis.requirementRevision,'STALE_REVISION','DISPLAYED_MATERIAL_CHANGED');
  const payload={presentationRef:u.presentationRef,requirementRevisionRef:rq.currentRevisionRef,fileDescriptor:input.fileDescriptor};
  if(rq.openCorrectionCount){const rows=db.query({collection:'presentationCorrectionOpportunities',filters:[{field:'presentationRef',op:'EQUAL',value:u.presentationRef}],order:[{field:'__name__',direction:'ASCENDING'}],limit:20}),open=rows.map(r=>r.data).filter(o=>o.status==='OPEN'&&o.notifiedAt&&clock()<=M.ms(o.dueAt));N(rows.length<20&&open.length===1,'HUMAN_DECISION_REQUIRED','CORRECTION_OPPORTUNITY_UNRESOLVED');payload.opportunityRef=M.ref('opportunity',open[0].id);}
  return ports.prepare({operationId:input.operationId,commandType:'ACT.ARTIFACT_UPLOAD_REQUEST',payload});
 }
 function submit(input){
  C.exact(input,['operationId','effectRef','notes',...(Object.hasOwn(input,'publicAvailability')?['publicAvailability']:[])]);N(typeof input.notes==='string'&&input.notes.length<=4000&&input.effectRef?.kind==='outbox','VALIDATION_ERROR');
  const sealed=db.transaction(tx=>{const get=p=>tx.get(p).data(),out=get(M.path(input.effectRef));N(out&&!out.details?.administrativeRegistration&&!out.details?.purpose,'UNRESOLVED_DEPENDENCY');ports.authorizeUpload(get,out);N(out.status==='CONFIRMED'&&out.artifactRef,'UNRESOLVED_DEPENDENCY','UPLOAD_NOT_CONFIRMED');
   const artifact=get(M.path(out.artifactRef));N(artifact?.presentationRef?.id===out.targetRef.id&&artifact.versionId,'UNRESOLVED_DEPENDENCY');
   const provenance=get('commandProvenance/'+out.createdByOperation),ticket=get('memberAdmissionTickets/'+provenance.ticketId),original=ticket.requestEnvelope.payload;
   const pa=typeof f4DocumentManifestations_==='function'?f4DocumentManifestations_().presentationPublicAvailabilityPolicy(get,options.config,clock()):{enabled:false,policyAvailable:false,document:null};
   let publicAvailability=null;
   if(pa.enabled&&pa.policyAvailable){
    const rawPa=input.publicAvailability;
    N(rawPa&&typeof rawPa==='object'&&!Array.isArray(rawPa),'INCOMPLETE_REQUEST','PUBLIC_AVAILABILITY_CHOICE_REQUIRED');
    const optVerNum=Object.hasOwn(rawPa,'versionNumber')?['versionNumber']:[];
    C.exact(rawPa,['authorized','instrumentId','versionId','versionBindingKey','purposeId',...optVerNum]);
    N(typeof rawPa.authorized==='boolean','VALIDATION_ERROR');
    N(rawPa.instrumentId===pa.document.instrumentId&&rawPa.versionId===pa.document.versionId&&rawPa.versionBindingKey===pa.document.versionBindingKey&&rawPa.purposeId===pa.document.purposeId,'STALE_REVISION','PUBLIC_AVAILABILITY_VERSION_CHANGED');
    publicAvailability={authorized:rawPa.authorized,instrumentId:pa.document.instrumentId,versionId:pa.document.versionId,versionBindingKey:pa.document.versionBindingKey,purposeId:pa.document.purposeId,...(typeof pa.document.versionNumber==='string'&&pa.document.versionNumber?{versionNumber:pa.document.versionNumber}:{})};
   }else{
    N(!Object.hasOwn(input,'publicAvailability')||input.publicAvailability===undefined,'CONFIG_CAPABILITY_DISABLED','PUBLIC_AVAILABILITY_POLICY_DISABLED');
   }
   const ref=M.ref('policy','upl_'+input.effectRef.id),items=[{ref:out.artifactRef}],manifest=f4ActivitiesUploadManifest_(M,ref,items,out,input.effectRef);
   const prior=get(M.path(ref));if(prior)N(C.hash(F.encode(prior))===C.hash(F.encode(manifest)),'CONFLICT');else tx.set(M.path(ref),manifest);
   return {ref,presentationRef:out.targetRef,requirementRevisionRef:out.details.requirementRevisionRef,opportunityRef:original.opportunityRef||null,publicAvailability};
  });
  const correction=!!sealed.opportunityRef,payload={presentationRef:sealed.presentationRef,requirementRevisionRef:sealed.requirementRevisionRef,trustedUploadReceiptRef:input.effectRef,notes:input.notes,...(sealed.publicAvailability?{publicAvailability:sealed.publicAvailability}:{}),...(correction?{opportunityRef:sealed.opportunityRef,artifactManifestRef:sealed.ref}:{artifactLinkManifestRef:sealed.ref})};
  return ports.prepare({operationId:input.operationId,commandType:correction?'ACT.MATERIAL_CORRECTION_SUBMIT':'ACT.MATERIAL_SUBMIT',payload});
 }
 return {begin,submit};
}

function f4ActivitiesUploadManifest_(M,ref,items,out,effectRef){
 return {id:ref.id,revision:1,kind:'UPLOAD_ARTIFACT_MANIFEST',state:'SEALED',complete:true,items,digest:M.hash(items),presentationRef:out.targetRef,cycleRef:out.cycleRef,requirementRevisionRef:out.details.requirementRevisionRef,effectRef};
}
