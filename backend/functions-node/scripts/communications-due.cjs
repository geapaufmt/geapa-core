'use strict';
// Local scheduler tick for CAMP-10 Central de Comunicações V2 (emulator only).
if(process.env.GEAPA_RUNTIME==='EMULATOR')require('../src/local-network.cjs');
const {fence}=require('../src/environment.cjs');
if(!fence().emulator)throw Error('DESTINATION_INVALID');
(async()=>{
 const args=process.argv.slice(2);
 if(args.length&&!(args.length===2&&args[0]==='--database'&&/^communications-audit-[a-f0-9]{32}$/.test(args[1])))throw Error('LOCAL_TEST_DATABASE_INVALID');
 const db=args.length?new (require('@google-cloud/firestore').Firestore)({projectId:fence().projectId,databaseId:args[1]}):(await require('../src/runtime.cjs').runtime()).db;
 try{
  const results=await require('../src/communications.cjs').runDue(db);
  console.log(JSON.stringify(results));
  if(results.some(r=>r.state==='PENDING'||r.state==='FAILED_ISOLATED'))process.exitCode=1;
 }finally{await db.terminate();}
})().catch(e=>{console.error(e.code||'SCHEDULER_FAILED');process.exitCode=1;});
