const {test}=require('node:test'),a=require('node:assert/strict'),{renderBoardProcedurePdf:current}=require('../src/board-procedure-pdf.cjs'),render=r=>current(r,'GEAPA_BOARD_PROCEDURE_PDF_1');
const fixture=()=>({kind:'BOARD_PROCEDURE',id:'GOV_'+'a'.repeat(32),revision:5,updatedAt:1794400000000,title:'Proposta sintética de cargo temporário',procedure:{type:'TEMPORARY_OFFICE',state:'APPROVED',rule:'UNANIMITY',boardId:'SYN_BOARD',proposer:'SYN_PRES',createdAt:1794000000000,openedAt:1794100000000,closedAt:1794400000000,object:'Acompanhar o projeto sintético sem efeitos reais.',basis:'Art. 30; ensaio sem habilitação normativa de rito eletrônico.',reason:'Verificação técnica da reprodução documental.',target:{personId:'SYN_TARGET',roleName:'Diretor de projeto sintético'},contentHash:'b'.repeat(64),contentVersion:1,electorate:{people:[{personId:'SYN_PRES',name:'Presidência sintética',functions:[{roleKey:'PRESIDENTE',linkId:'SYN_LINK_1'}]},{personId:'SYN_ADMIN',name:'Administração sintética',functions:[{roleKey:'DIRETOR_ADMINISTRATIVO',linkId:'SYN_LINK_2'}]}]},votes:[{personId:'SYN_PRES',choice:'YES',at:1794300000000,contentVersion:1,operationId:'c'.repeat(32)},{personId:'SYN_ADMIN',choice:'YES',at:1794350000000,contentVersion:1,operationId:'d'.repeat(32)}],documents:[],enactment:{state:'NOT_ENACTED'}}});
test('deterministic official letterhead reproduction, no circular hash on storage descriptors',()=>{const f=fixture(),p=render(f);a.equal(p.bytes.subarray(0,5).toString(),'%PDF-');a.equal(p.renderer,'GEAPA_BOARD_PROCEDURE_PDF_1');a.equal(render(f).sha256,p.sha256);f.procedure.document={sha256:p.sha256};f.procedure.documentHistory=[];a.equal(render(f).sha256,p.sha256);f.procedure.votes[0].choice='NO';a.notEqual(render(f).sha256,p.sha256);});
test('ongoing proposals cannot be represented as final decisions',()=>{for(const state of ['DRAFT','OPEN','DEFENSE_PENDING','CONSENT_PENDING'])a.throws(()=>render({...fixture(),procedure:{...fixture().procedure,state}}),/PROCEDURE_DOCUMENT_NOT_FINAL/);});
test('long records use multiple pages, original data stays unchanged',()=>{const f=fixture();f.procedure.object='Texto sintético longo para verificação da paginação. '.repeat(70);f.procedure.defense={at:1794250000000,statement:'Manifestação sintética preservada. '.repeat(100)};const before=JSON.stringify(f),p=render(f);a(p.pages>=3);a(p.size<4194304);a.equal(JSON.stringify(f),before);});
module.exports={fixture};
test('new renderer preserves v1 bytes and includes canonical enactment in v2',()=>{const f=fixture(),old=render(f),v2=current(f,'GEAPA_BOARD_PROCEDURE_PDF_2');a.equal(old.sha256,require('../src/board-procedure-pdf-v1.cjs').renderBoardProcedurePdf(f).sha256);a.equal(v2.renderer,'GEAPA_BOARD_PROCEDURE_PDF_2');a.notEqual(v2.sha256,old.sha256);f.procedure.enactment={state:'ENACTED',at:f.updatedAt,actorPersonId:'SYN_PRES',functionId:'SYN_FUNCTION',operationId:'f'.repeat(32)};a.notEqual(current(f).sha256,v2.sha256);a.equal(current(f).sha256,current(f).sha256);a.throws(()=>current(f,'UNKNOWN'),/DOCUMENT_RENDERER_UNSUPPORTED/);});

test('v3 preserves v2 reproduction and seals explicit individualized grounds',()=>{const f=fixture(),v2=current(f,'GEAPA_BOARD_PROCEDURE_PDF_2');a.equal(v2.sha256,require('../src/board-procedure-pdf-v2.cjs').renderBoardProcedurePdf(f).sha256);f.procedure.exception={kind:'INDIVIDUAL_TENURE_EXCEPTION',articles:['ART_33_PAR_5','ART_47'],individualGrounds:'Fundamento individual sintético da exceção.'};const pdf=current(f);a.equal(pdf.renderer,'GEAPA_BOARD_PROCEDURE_PDF_3');a.equal(pdf.sha256,current(f).sha256);f.procedure.exception.individualGrounds+=' Texto diferente.';a.notEqual(pdf.sha256,current(f).sha256);});

test('frozen v3 module matches current default byte-for-byte without changing default version',()=>{
 const pdfMod=require('../src/board-procedure-pdf.cjs');
 const frozenV3=require('../src/board-procedure-pdf-v3.cjs');
 a.equal(pdfMod.VERSION,'GEAPA_BOARD_PROCEDURE_PDF_3');
 a.equal(frozenV3.VERSION,'GEAPA_BOARD_PROCEDURE_PDF_3');
 const plain=fixture();
 const enacted=fixture();
 enacted.procedure.enactment={state:'ENACTED',at:enacted.updatedAt,actorPersonId:'SYN_PRES',functionId:'SYN_FUNCTION',operationId:'f'.repeat(32)};
 const withException=fixture();
 withException.procedure.exception={kind:'INDIVIDUAL_TENURE_EXCEPTION',articles:['ART_25'],individualGrounds:'Exceção sintética congelada.'};
 for(const doc of [plain,enacted,withException]){
  const def=pdfMod.renderBoardProcedurePdf(doc);
  const frz=frozenV3.renderBoardProcedurePdf(doc);
  a.equal(def.renderer,'GEAPA_BOARD_PROCEDURE_PDF_3');
  a.equal(def.sha256,frz.sha256);
  a.ok(def.bytes.equals(frz.bytes));
 }
 const v1=pdfMod.renderBoardProcedurePdf(plain,'GEAPA_BOARD_PROCEDURE_PDF_1');
 const v2=pdfMod.renderBoardProcedurePdf(plain,'GEAPA_BOARD_PROCEDURE_PDF_2');
 a.ok(v1.bytes.equals(require('../src/board-procedure-pdf-v1.cjs').renderBoardProcedurePdf(plain).bytes));
 a.ok(v2.bytes.equals(require('../src/board-procedure-pdf-v2.cjs').renderBoardProcedurePdf(plain).bytes));
 a.ok(pdfMod.renderBoardProcedurePdf(plain,'GEAPA_BOARD_PROCEDURE_PDF_4').renderer==='GEAPA_BOARD_PROCEDURE_PDF_4');
 a.throws(()=>pdfMod.renderBoardProcedurePdf(plain,'GEAPA_BOARD_PROCEDURE_PDF_99'),/DOCUMENT_RENDERER_UNSUPPORTED/);
});
