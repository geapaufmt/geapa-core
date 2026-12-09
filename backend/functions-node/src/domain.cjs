'use strict';
// Request-isolated shared source. No B0 Worker, eval of client code, or external I/O.
const fs=require('node:fs'),p=require('node:path'),vm=require('node:vm'),crypto=require('node:crypto');
const script=new vm.Script(fs.readFileSync(p.join(__dirname,'../generated/domain.gs'),'utf8'),{filename:'current-core.gs'});
const facade=fs.readFileSync(p.join(__dirname,'domain-port.js'),'utf8');
const MAX_DATE_FORMATTERS=64,dateFormatters=new Map();
const ALLOWED_DATE_PATTERNS=new Set(['yyyy-MM-dd','HH:mm',"yyyy-MM-dd'T'HH:mm:ss",'dd/MM/yyyy HH:mm']);
function getDateFormatter(locale,zone,optionsKey,options){
 const key=locale+'|'+zone+'|'+optionsKey;
 let fmt=dateFormatters.get(key);
 if(fmt){dateFormatters.delete(key);dateFormatters.set(key,fmt);return fmt;}
 fmt=new Intl.DateTimeFormat(locale,options);
 if(dateFormatters.size>=MAX_DATE_FORMATTERS)dateFormatters.delete(dateFormatters.keys().next().value);
 dateFormatters.set(key,fmt);
 return fmt;
}
function formatDateCached(date,zone,pattern,deny){
 if(!ALLOWED_DATE_PATTERNS.has(pattern))deny();
 const fmt=getDateFormatter('en-CA',zone,'ymdhms-h23',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'});
 let year,month,day,hour,minute,second;
 for(const part of fmt.formatToParts(date)){
  if(part.type==='year')year=part.value;
  else if(part.type==='month')month=part.value;
  else if(part.type==='day')day=part.value;
  else if(part.type==='hour')hour=part.value;
  else if(part.type==='minute')minute=part.value;
  else if(part.type==='second')second=part.value;
 }
 if(pattern==='yyyy-MM-dd')return `${year}-${month}-${day}`;
 if(pattern==='HH:mm')return `${hour}:${minute}`;
 if(pattern==="yyyy-MM-dd'T'HH:mm:ss")return `${year}-${month}-${day}T${hour}:${minute}:${second}`;
 return `${day}/${month}/${year} ${hour}:${minute}`;
}
function createDomain(io){
 const deny=()=>{throw Object.assign(Error('EXTERNAL_SERVICE_DISABLED'),{code:'EXTERNAL_SERVICE_DISABLED'});};
 const utilities={DigestAlgorithm:{SHA_256:'sha256',SHA_512:'sha512',MD5:'md5'},Charset:{UTF_8:'utf8'},
 computeDigest:(alg,v)=>[...crypto.createHash(alg).update(typeof v==='string'?v:Buffer.from(v.map(x=>x&255))).digest()].map(x=>x>127?x-256:x),
 newBlob:v=>({getBytes:()=>[...Buffer.from(v)],getDataAsString:()=>Buffer.from(v).toString('utf8')}),
 base64Encode:v=>Buffer.from(v.map(x=>x&255)).toString('base64'),base64Decode:v=>[...Buffer.from(v,'base64')],
 formatDate:(date,zone,pattern)=>formatDateCached(date,zone,pattern,deny)};
 const ctx=vm.createContext({Utilities:utilities,__io:io,__profileJson:JSON.stringify(require('./runtime-profile.cjs').profile),console:{log:()=>{},warn:()=>{},error:()=>{}}},{codeGeneration:{strings:false,wasm:false}});
 for(const k of ['UrlFetchApp','ScriptApp','PropertiesService','Session','SpreadsheetApp','DriveApp','GmailApp','MailApp','LockService','CacheService'])ctx[k]=new Proxy({}, {get:()=>deny});
 script.runInContext(ctx,{timeout:10000});vm.runInContext(facade,ctx,{timeout:10000});
 return {run(code,input){ctx.__input=JSON.stringify(input??null);return vm.runInContext(`JSON.stringify((()=>{const input=JSON.parse(__input);return (${code})(input);})())`,ctx,{timeout:10000});},context:ctx};
}
module.exports={createDomain};
