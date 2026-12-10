'use strict';
const {PROJECT,EXECUTOR,fail}=require('./environment.cjs'),G=require('./workspace-storage.cjs');
const {isActiveSelfMember}=require('./self-member-actor.cjs');
const CONTROL='actStorageControl/current',MAX_STORAGE_ACTORS_PROD=128,MAX_STORAGE_ACTORS_DEV=16;
function check(get,uid,parent){
 const s=get(CONTROL),ids=(v,max)=>Array.isArray(v)&&v.length<=max&&v.every(x=>typeof x==='string'&&/^[A-Za-z0-9_-]{1,128}$/.test(x));
 const maxActors=require('./environment.cjs').PRODUCTION?MAX_STORAGE_ACTORS_PROD:MAX_STORAGE_ACTORS_DEV;
 const selfAllowed=s?.selfMembersEnabled===true&&isActiveSelfMember(get,uid,Date.now());
 if(!parent||parent.enabled!==true||!require('./execution-window.cjs').windowLive(parent,Date.now())||!s||s.projectId!==PROJECT||s.enabled!==true||s.syntheticOnly!==!require('./environment.cjs').PRODUCTION||s.provider!=='GOOGLE_CLOUD_STORAGE'||s.bucket!==G.BUCKET||!ids(s.actorUids,maxActors)||new Set(s.actorUids).size!==s.actorUids.length||(s.selfMembersEnabled!==undefined&&s.selfMembersEnabled!==true)||!(s.actorUids.includes(uid)||selfAllowed)||!ids(s.effectIds,60)||!ids(s.scopeIds||[],16)||!ids(s.noticeUnitIds||[],30)||!require('./execution-window.cjs').windowLive(s,Date.now())||parent.availabilityMode!=='PERMANENT'&&(s.availabilityMode==='PERMANENT'||s.expiresAt>parent.expiresAt))fail('PILOT_DISABLED');return s;
}
function effect(get,s,id,uid,write,contains=require('./act-cycle-scope.cjs').contains){
 const out=get('jobOutbox/'+id),owner=out&&get('commandExecutorOwners/'+out.createdByOperation),receipt=out&&get('commandReceipts/'+out.createdByOperation),route=owner?.routeId&&get('commandExecutorRoutes/'+owner.routeId),scope=route&&get('actFlowExecutorScopes/'+route.scopeId);
 const at=out?.createdAt?.toMillis?.();
 const outActorOk=Boolean(out?.actor?.uid&&(s.actorUids.includes(out.actor.uid)||(s.selfMembersEnabled===true&&get('memberAuthBindings/'+out.actor.uid)?.idPessoa)));
 if(!out||!outActorOk||owner?.ownerUid!==out.actor.uid||write&&out.actor.uid!==uid||owner?.executor!==EXECUTOR||receipt?.state!=='COMPLETED'||out.effectKind!=='FILE_CREATE'||scope?.synthetic!==!require('./environment.cjs').PRODUCTION||scope.projectId!==PROJECT||!contains(get,scope,'jobOutbox/'+id)||!(s.effectIds.includes(id)||(s.scopeIds||[]).includes(route.scopeId)&&Number.isFinite(at)&&at>=s.startsAt))fail('AUTHORIZATION_DENIED');
 if(write&&out.details?.administrativeRegistration&&(route?.state!=='ACTIVE'||!route.actorUids?.includes(uid)||!require('./execution-window.cjs').windowLive(route,Date.now())))fail('ACCESS_REVOKED');
 return {out,scope,scopePath:'actFlowExecutorScopes/'+route.scopeId};
}
module.exports={CONTROL,MAX_STORAGE_ACTORS_PROD,MAX_STORAGE_ACTORS_DEV,check,effect};
