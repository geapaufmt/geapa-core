'use strict';
// Requires local Firestore + Auth emulators. Never contacts a remote project.
const cp=require('node:child_process');
(async()=>{
 if(Number(process.versions.node.split('.')[0])!==22)throw Error('NODE_22_REQUIRED');
 for(const url of ['http://127.0.0.1:8187','http://127.0.0.1:9197'])await fetch(url,{signal:AbortSignal.timeout(5000)});
 const env={...process.env,GCLOUD_PROJECT:'demo-geapa-functions-local',FIRESTORE_EMULATOR_HOST:'127.0.0.1:8187',FIREBASE_AUTH_EMULATOR_HOST:'127.0.0.1:9197',GEAPA_AXIS_FIRESTORE_EMULATOR_TEST:'1'};
 const r=cp.spawnSync(process.execPath,['--test','--test-concurrency=1','test/axis-management.test.cjs','test/axis-voting-native.test.cjs','test/axis-rules-native.test.cjs'],{env,stdio:'inherit'});
 if(r.error)throw r.error;process.exitCode=r.status??1;
})().catch(e=>{console.error(e);process.exitCode=1;});
