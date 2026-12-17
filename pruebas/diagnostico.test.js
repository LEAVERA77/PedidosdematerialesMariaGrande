// Pruebas del diagnóstico de mails — node pruebas/diagnostico.test.js
const fs=require('fs'), path=require('path'), vm=require('vm');
const codigo = fs.readFileSync(path.join(path.resolve(__dirname,'..'),'apps-script','Code.gs'),'utf8');
let p=0,f=0; const ok=(c,m)=>{ if(c){p++;console.log('  ✓ '+m);}else{f++;console.log('  ✗ '+m);} };

const PROPS_MAIL_MOCK = {
  MAILS_POR_LEGAJO_JSON: JSON.stringify({
    '10246': 'LVERA@EJEMPLO.LOCAL',
    '10486': 'GGRIMALDI@EJEMPLO.LOCAL',
    '11123': 'EECKERT@EJEMPLO.LOCAL',
    '12684': 'FMAIER@EJEMPLO.LOCAL',
    '13870': 'RGIMENEZ@EJEMPLO.LOCAL',
    '13871': 'JESTEBEN@EJEMPLO.LOCAL',
    '16088': 'LMATEO@EJEMPLO.LOCAL'
  }),
  CASILLAS_ALMACEN: 'EECKERT@EJEMPLO.LOCAL',
  CASILLAS_ADMIN: 'LVERA@EJEMPLO.LOCAL,FMAIER@EJEMPLO.LOCAL,LMATEO@EJEMPLO.LOCAL'
};
function correr(datos, opts) {
  opts = opts || {};
  let capturado=null, enviados=[];
  const ctx={
    Logger:{log:(m)=>{} },
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>(k in PROPS_MAIL_MOCK?PROPS_MAIL_MOCK[k]:null),setProperty:()=>{}}) },
    Utilities:{computeDigest:()=>[0],DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1}},
    MailApp:{
      sendEmail:(to,asunto,cuerpo,o)=>{ if(opts.fallaEmail) throw new Error('Service invoked too many times: email'); enviados.push({to,asunto}); },
      getRemainingDailyQuota:()=>1500
    },
    UrlFetchApp:{fetch:(u,op)=>{capturado=JSON.parse(op.payload);return{getResponseCode:()=>204,getContentText:()=>''};}},
    ContentService:{MimeType:{JSON:'j'},createTextOutput:t=>({setMimeType:()=>t})},
    SpreadsheetApp:{openById:()=>({getSheetByName:()=>null})},
    console
  };
  ctx.globalThis=ctx;
  const c=vm.createContext(ctx); vm.runInContext(codigo,c);
  c.datos=datos;
  const resp=JSON.parse(vm.runInContext('doPost({postData:{contents: JSON.stringify(datos)}})',c));
  return {resp, enviados, payload:capturado};
}

const pedido = {accion:'pedido', nro_pedido:'P-20261130-220000-0001', legajo:'10486', usuario:'GRIMALDI, GABRIEL',
  obra:'26P01M01', cuenta:'1555111', centro_costo:'0642', ubicacion:'3320', uso:'3401',
  observaciones:'Prueba', items:[{matricula:'01511306473',cantidad:1}]};

console.log('\n• Pedido de GRIMALDI (10486): la respuesta dice a quién se envió');
let r = correr(pedido);
ok(r.resp.mail && r.resp.mail.enviado === true, 'la respuesta informa enviado: true');
ok(r.resp.mail && r.resp.mail.para.length === 1, 'el pedido avisa SOLO al almacenista: ' + (r.resp.mail && JSON.stringify(r.resp.mail.para)));
ok(r.resp.mail && r.resp.mail.para.indexOf('EECKERT@EJEMPLO.LOCAL') >= 0, 'incluye al encargado de suministro');
ok(r.resp.mail && r.resp.mail.para.indexOf('GGRIMALDI@EJEMPLO.LOCAL') < 0, 'NO copia al solicitante en su propio pedido');
ok(r.resp.mail && r.resp.mail.para.indexOf('LVERA@EJEMPLO.LOCAL') < 0, 'NO copia a los administradores');
ok(r.enviados.length === 1, 'se llamó a MailApp una sola vez (un mail para todos)');
ok(r.enviados[0].to === 'EECKERT@EJEMPLO.LOCAL', 'el campo Para tiene una sola casilla');

console.log('\n• Si MailApp falla, ahora se VE el error');
r = correr(pedido, {fallaEmail:true});
ok(r.resp.mail && r.resp.mail.enviado === false, 'informa enviado: false');
ok(r.resp.mail && /too many times/i.test(r.resp.mail.error), 'devuelve el error real: ' + (r.resp.mail && r.resp.mail.error).slice(0,50));
ok(r.resp.ok === true && r.resp.registrado === true, 'el pedido igual queda registrado (el mail no lo frena)');

console.log('\n• Diagnóstico ?mailtest=10486');
const ctxD={Logger:{log:()=>{}},PropertiesService:{getScriptProperties:()=>({getProperty:k=>(k in PROPS_MAIL_MOCK?PROPS_MAIL_MOCK[k]:null),setProperty:()=>{}})},Utilities:{},MailApp:{sendEmail:()=>{},getRemainingDailyQuota:()=>1500},
  UrlFetchApp:{},ContentService:{MimeType:{JSON:'j'},createTextOutput:t=>({setMimeType:()=>t})},SpreadsheetApp:{},console};
ctxD.globalThis=ctxD; const cd=vm.createContext(ctxD); vm.runInContext(codigo,cd);
const salida = JSON.parse(vm.runInContext("doGet({parameter:{mailtest:'10486'}})", cd));
ok(salida.ok === true, 'mailtest envía el mail de prueba');
ok(salida.mail_del_legajo === 'GGRIMALDI@EJEMPLO.LOCAL', 'informa la casilla del legajo');
ok(salida.destinatarios.length === 1, 'lista el único destinatario del pedido');
ok(salida.cuota_restante === 1500, 'informa la cuota de mails disponible');

console.log('\n──────────────────────────────────────────');
console.log('Pruebas de diagnóstico: '+p+' correctas, '+f+' fallidas');
process.exit(f?1:0);
