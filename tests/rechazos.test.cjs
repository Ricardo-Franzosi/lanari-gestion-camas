/*
 * node --test tests/rechazos.test.cjs
 * Pruebas con datos ficticios; no descargan ni publican datos de pacientes.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const source = html.match(/<script>\s*(\/\* ===== Lógica pura:[\s\S]*?)<\/script>/)[1];
const L = new Function('module', source + '\nreturn L;')({});
const H = ['N°','Fecha','Hora','Mes','Paciente','DNI','N° beneficio PAMI','Tipo','Categoría de motivo','Motivo del rechazo','Diagnóstico','Dónde aguardaba','Estado','Observación','Mail'];
const fila = (n, d, p, dni, ben, tipo, estado) => [n, d, '12:00', 12, p, dni, ben, tipo,'Falta de camas','Falta de camas en UTI','','',estado,'',''];
test('excluye anulaciones originales, avisos, incertidumbre y duplicados de la misma fecha', () => {
  const r = L.parseRechazos([H,
    fila(1,'01/12/2026','Ejemplo Uno','11111111','','Rechazo conformado','Vigente'),
    fila(2,'01/12/2026','Ejemplo Umo','11.111.111','','Rechazo conformado','Vigente'),
    fila(3,'02/12/2026','Ejemplo Dos','22222222','','Rechazo conformado','Anulado'),
    fila(4,'02/12/2026','Ejemplo Dos','22222222','','Anulación','A revisar'),
    fila(5,'03/12/2026','Ejemplo Tres','33333333','','Rechazo conformado','A revisar'),
    fila(6,'04/12/2026','Ejemplo Cuatro','','1234567890/01','Rechazo conformado','Vigente'),
    fila(7,'04/12/2026','Ejemplo Cinco','','123456789001','Rechazo conformado','Vigente'),
    fila(8,'04/12/2026','Ejemplo Seis','','1234567890/02','Rechazo conformado','Vigente'),
    fila(9,'05/12/2026','Ejemplo Uno','11111111','','Rechazo conformado','Vigente'),
    fila(10,'02/12/2026','Ejemplo Dos','22222222','','Anulación','Vigente')]);
  assert.deepEqual(r.filter(x => x.vigente).map(x => x.n), ['1','6','8','9']);
  assert.equal(r.filter(x => x.duplicado).length, 2);
  assert.equal(r.filter(x => x.anulado).length, 1);
  assert.equal(r.filter(x => x.avisoAnulacion).length, 2);
  assert.equal(r.filter(x => x.pendiente).length, 1);
});
test('compila todos los JS de la página', () => { for (const m of html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/g)) new Function(m[1]); });
test('pruebas sintéticas del importador institucional', () => {
  const s = fs.readFileSync(path.join(root, 'apps-script', 'Rechazos.gs'), 'utf8');
  const fn = new Function('PropertiesService', s + '\nreturn probarLogicaRechazos;')({getScriptProperties: () => ({getProperty: () => ''})});
  assert.equal(fn(), 'OK');
});
test('montos liquidados y OP vinculadas se muestran como universos separados', () => {
  const start=html.indexOf('function vRech0()'), end=html.indexOf('function bindRech()',start);
  const stub = [
    "const MESES=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];",
    "const esc=s=>String(s??''); const catCol=()=>''; const countBy=(rs,f)=>Object.entries(rs.reduce((o,r)=>(o[f(r)]=(o[f(r)]||0)+1,o),{}));",
    "const fmtMM=n=>'$ '+(n/1e6).toFixed(1)+' M'; const fmtM=n=>String(n); const fmtN=n=>String(n);",
    "const hbars=()=>''; const nm=()=>''; const factCargando=false; const factError=''; const API='api'; const SES={token:'t'}; const perRecTxt_=p=>p.slice(5)+'/'+p.slice(0,4);"
  ].join('\n');
  const render=new Function('DATA','RF','FACT','F',stub+html.slice(start,end)+'\nreturn vRech0();');
  const DATA={rechazos:L.parseRechazos([H, fila(1,'26/12/2026','Ejemplo Uno','11111111','','Rechazo conformado','Vigente')])};
  const FACT={liq:[{per:'2025-11',grupo:'Débito por recuperos',imp:-9000000},{per:'2026-11',grupo:'Débito por recuperos',imp:-17000000},{per:'2026-11',grupo:'Cargo adm. por rechazo',imp:-1000000}],porNro:{},sinNro:{}};
  const dic=render(DATA,{mes:'12',cat:'all'},FACT,L.fmt);
  assert.match(dic,/Sin OP vinculada al corte 11\/2026/);
  assert.match(dic,/Última liquidación PAMI publicada: 11\/2026/);
  assert.match(dic,/Sin dato<\/b><span>Débitos por recuperos/);
  assert.doesNotMatch(dic,/\$ 0\.0 M/);
  const all=render(DATA,{mes:'all',cat:'all'},FACT,L.fmt);
  assert.match(all,/\$ 17\.0 M<\/b><span>Débitos por recuperos/);
  assert.match(all,/\$ 1\.0 M<\/b><span>Cargos administrativos/);
  assert.match(all,/\$ 18\.0 M<\/b><span>Total descontado/);
  assert.doesNotMatch(all,/Importes informados en listados de recuperos vinculados/);
});

test('entrada directa a #rechazos inicia Facturación y actualiza al terminar, sin visitar otra pestaña', async () => {
  const cut=(a,b)=>html.slice(html.indexOf(a),html.indexOf(b,html.indexOf(a)));
  const src=[
    cut('function render() {','\nconst cls ='),
    cut('function cargarFactSiCorresponde_(v) {','\n// Mismo cruce'),
    cut('async function cargarFact() {','\nconst anioOk ='),
    cut('function vRech() {','\nfunction bindRech()')
  ].join('\n');
  const setup=[
    "let FACT=null, factCargando=false, factError='', factRequestToken=null; let SES={token:'t'}, API='api', DATA={rechazos:[]};",
    "let route='rechazos', calls=0, resolver; const ERR={}; const PRIV=true, GESTION=[], FOTOS={}; let ULT_GESTION='solicitud';",
    "const nodes=new Map(); const $=s=>{ if(!nodes.has(s)) nodes.set(s,{setAttribute(){}}); return nodes.get(s); }; const document={querySelectorAll:()=>[]};",
    "const view=()=>route; const registrarVista=()=>{}; const areaCard=()=>''; const bindRech=()=>{}; const bindEst=()=>{}; const bindFact=()=>{}; const bindOS=()=>{}; const bindTips=()=>{};",
    "const vMapa=()=>'', vMov=()=>'', vEspera=()=>'', vInd=()=>'', vSolicitud=()=>'', vEst=()=>'', vFact=()=>'', vOS=()=>'';",
    "const MESES=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']; const RF={mes:'all',cat:'all'};",
    "const esc=s=>String(s??''); const catCol=()=>''; const countBy=(rs,f)=>Object.entries(rs.reduce((o,r)=>(o[f(r)]=(o[f(r)]||0)+1,o),{})); const F=()=>'';",
    "const fmtMM=n=>'$ '+(n/1e6).toFixed(1)+' M'; const fmtM=n=>String(n); const fmtN=n=>String(n); const hbars=()=>''; const nm=()=>''; const perRecTxt_=p=>p.slice(5)+'/'+p.slice(0,4);",
    "const api=()=>{calls++; return new Promise(r=>{resolver=r;});}; const parseFact=h=>h; const saveSes=()=>{}; const loginView=()=>{};"
  ].join('\n');
  const make=new Function(setup+'\n'+src+'\nreturn {render, html:()=>$("#main").innerHTML, calls:()=>calls, resolve:r=>resolver(r), route:v=>{route=v;}, retry:()=>{factError="";render();}};');
  const app=make();
  app.render(); // simula render tras fetchData en una navegación directa
  assert.equal(app.calls(),1);
  assert.match(app.html(),/Cargando…<\/b><span>Débitos por recuperos/);
  assert.doesNotMatch(app.html(),/período sin dato publicado/);
  app.render(); // re-render durante la misma consulta: no duplicar petición
  assert.equal(app.calls(),1);
  app.resolve({ok:true,hojas:{liq:[{per:'2026-11',grupo:'Débito por recuperos',imp:-17000000},{per:'2026-11',grupo:'Cargo adm. por rechazo',imp:-1000000}],porNro:{},sinNro:{}}});
  await Promise.resolve();
  assert.match(app.html(),/\$ 17\.0 M<\/b><span>Débitos por recuperos/);
  assert.match(app.html(),/\$ 1\.0 M<\/b><span>Cargos administrativos/);
  assert.equal(app.calls(),1);

  const fails=make();
  fails.render(); fails.resolve({ok:false,error:'error de red'});
  await Promise.resolve();
  assert.match(fails.html(),/No disponible/);
  assert.match(fails.html(),/factRetryRech/);
  assert.doesNotMatch(fails.html(),/período sin dato publicado/);
  fails.retry(); assert.equal(fails.calls(),2);
  fails.resolve({ok:true,hojas:{liq:[],porNro:{},sinNro:{}}});
  await Promise.resolve();
  assert.match(fails.html(),/Sin dato<\/b><span>Débitos por recuperos/);
  assert.match(fails.html(),/período sin dato publicado/);

  const mapa=make(); mapa.route('mapa'); mapa.render(); assert.equal(mapa.calls(),0);
  mapa.route('rechazos'); mapa.render(); assert.equal(mapa.calls(),1);
  mapa.resolve({ok:true,hojas:{liq:[],porNro:{},sinNro:{}}}); await Promise.resolve();
});

function cargarLogicaOP() {
  const start=html.indexOf('/* Detalle trazable: una OP');
  const end=html.indexOf('function parseFact(h)',start);
  const cbStart=html.indexOf('function tablaObj(rows)');
  const cbEnd=html.indexOf('/* Módulos del nomenclador',cbStart);
  return new Function('L','esc',html.slice(cbStart,cbEnd)+html.slice(start,end)+'\nreturn {construirDetalleRec_,resumenOpsRech_,aplicacionOPRech_,estadoOPRech_,detalleOPRechazo_};')(L,s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])));
}
test('detalle rechazos: todos los episodios, OP únicas, vínculos compartidos y cohorte separada', () => {
  const f=cargarLogicaOP();
  const guardia=L.parseRechazos([H,
    fila(1,'01/12/2026','Ejemplo Uno','11111111','1111111111/01','Rechazo conformado','Vigente'),
    fila(2,'03/12/2026','Ejemplo Uno','11111111','1111111111/01','Rechazo conformado','Vigente'),
    fila(3,'01/12/2026','Ejemplo Otro','22222222','2222222222/01','Rechazo conformado','Vigente'),
    fila(4,'01/12/2026','Ejemplo Anulado','33333333','3333333333/01','Rechazo conformado','Anulado')
  ]);
  const HO=['op','beneficio','periodo_prest','prestador','monto_recupero','cargo_adm','liquidaciones'];
  const HM=['periodo_liq','periodo_prest','grupo','modulo_cod','importe'];
  const HR=['tipo_fila','clasificacion','n_rechazo_guardia','fecha_rechazo','paciente','beneficio','prestador_que_interno','prestacion_desde','prestacion_hasta','op_inicial','ops'];
  const clas='Rechazo conformado (guardia 2026)';
  const ops=[HO,['9000000001','1111111111','2026-11','Prestador A',100,5,'12/2026'],
    ['9000000001','1111111111','2026-11','Prestador A',100,5,'12/2026'], // no duplica
    ['9000000002','1111111111','2026-12','Prestador B',200,10,'12/2026+01/2027'],
    ['9000000003','2222222222','2026-12','Prestador C',300,15,'01/2027'],
    ['9000000004','3333333333','2026-12','Prestador D',400,20,'01/2027']];
  const mod=[HM,['2026-12','2026-11','Débito por recuperos',69,-100],['2026-12','2026-11','Cargo adm. por rechazo',69,-5],['2026-12','2026-11','Débito por recuperos',5,-999], // no mezclar laboratorio
    ['2027-01','2026-12','Débito por recuperos',69,-250],['2027-01','2026-12','Cargo adm. por rechazo',69,-15]];
  const rech=[HR,['Con recupero',clas,'1, 2','2026-12-01','Ejemplo Uno','1111111111','Prestador A','11/2026','11/2026','9000000001','9000000001'],
    ['Con recupero',clas,'1','2026-12-01','Ejemplo Uno','1111111111','Prestador B','12/2026','12/2026','9000000002','9000000002'],
    ['Con recupero',clas,'99','2026-12-01','Ejemplo Otro','2222222222','Prestador C','12/2026','12/2026','9000000003','9000000003'], // N° desfasado: identidad+fecha
    ['Con recupero',clas,'4','2026-12-01','Ejemplo Anulado','3333333333','Prestador D','12/2026','12/2026','9000000004','9000000004']];
  const d=f.construirDetalleRec_(ops,mod,rech,guardia);
  assert.equal(d.episodios.size,3); assert.equal(d.porNro.get('1').length,2); assert.equal(d.porNro.get('2').length,1);
  assert.equal(d.porNro.get('3').length,1); assert.equal(d.porNro.has('4'),false); assert.equal(d.sinVinculo,1);
  const z=f.resumenOpsRech_(d,d.episodios.values()); assert.equal(z.ids.length,3); assert.equal(z.total,63000);
  assert.equal(f.resumenOpsRech_(d,d.porNro.get('1')).total,31500);
  assert.equal(f.estadoOPRech_(d,d.ops.get('9000000001')),'Conciliado por cohorte unívoca (sin comprobante OP individual)');
  assert.match(f.estadoOPRech_(d,d.ops.get('9000000002')),/varias liquidaciones/);
  assert.equal(f.estadoOPRech_(d,d.ops.get('9000000003')),'Aplicación por OP pendiente');
  assert.equal(d.cohortes.get('2026-12|2027-01').listRec,70000); // excluye la OP de dos liquidaciones
  assert.equal(d.cohortes.get('2026-12|2027-01').exacta,false);
  const v=f.detalleOPRechazo_(d,d.porNro.get('1'),'1','2026-12');
  assert.match(v,/OP compartida/); assert.match(v,/N° 1, 2/); assert.match(v,/sin comprobante OP individual/);
  assert.match(v,/cápita de internación/); assert.match(v,/varias liquidaciones/);
  assert.match(v,/Recupero descontado por OP/); assert.match(v,/Cargo aplicado por OP/); assert.match(v,/No individualizado/);
  assert.match(v,/Última liquidación PAMI publicada: 12\/2026/);
  assert.equal(v.indexOf('9000000002') < v.indexOf('9000000001'),true); // última referencia más reciente primero
  const u=f.aplicacionOPRech_(d,d.ops.get('9000000001')); assert.equal(u.univoca,true); assert.equal(u.rec,10000); assert.equal(u.cargo,500); assert.equal(u.ultimoUnivoco,'2026-12');
  const p=f.aplicacionOPRech_(d,d.ops.get('9000000002')); assert.equal(p.univoca,false); assert.equal(p.rec,null); assert.equal(p.ultimaCohorte,'2027-01');
});
test('no resolver OP duplicada con importes en conflicto ni imputar identidad ambigua', () => {
  const f=cargarLogicaOP();
  const HO=['op','periodo_prest','prestador','monto_recupero','cargo_adm','liquidaciones'];
  const ops=[HO,['9000000001','2026-11','P',100,5,'12/2026'],['9000000001','2026-11','P',101,5,'12/2026']];
  const HR=['tipo_fila','clasificacion','n_rechazo_guardia','fecha_rechazo','paciente','beneficio','ops'];
  const guardia=L.parseRechazos([H,fila(1,'01/12/2026','Ejemplo Uno','11111111','1111111111/01','Rechazo conformado','Vigente')]);
  const rech=[HR,['Con recupero','Rechazo conformado (guardia 2026)','1','2026-12-01','Ejemplo Uno','1111111111','9000000001 9000000002']];
  const d=f.construirDetalleRec_(ops,[],rech,guardia), z=f.resumenOpsRech_(d,d.episodios.values());
  assert.equal(z.pendientes,2); assert.equal(z.conocidas,0); assert.equal(z.ids.length,2); assert.equal(d.ops.get('9000000001').incons,true);
  assert.match(f.estadoOPRech_(d,z.filas[0]),/inconsistente/); assert.match(f.estadoOPRech_(d,z.filas[1]),/no localizada/);
});

test('cohorte íntegra de múltiples OP no permite distinguir descuento individual', () => {
  const f=cargarLogicaOP();
  const HO=['op','periodo_prest','prestador','monto_recupero','cargo_adm','liquidaciones'];
  const HM=['periodo_liq','periodo_prest','grupo','modulo_cod','importe'];
  const ops=[HO,['9000000001','2026-09','P',100,5,'11/2026'],['9000000002','2026-09','P',200,10,'11/2026']];
  const mod=[HM,['2026-11','2026-09','Débito por recuperos',69,-300],['2026-11','2026-09','Cargo adm. por rechazo',69,-15]];
  const d=f.construirDetalleRec_(ops,mod,[],[]), c=d.cohortes.get('2026-09|2026-11');
  assert.equal(c.exacta,true); assert.equal(c.n,2);
  const a=f.aplicacionOPRech_(d,d.ops.get('9000000001'));
  assert.equal(a.univoca,false); assert.equal(a.rec,null); assert.equal(a.cargo,null); assert.equal(a.ultimaCohorte,'2026-11');
  assert.equal(f.estadoOPRech_(d,d.ops.get('9000000001')),'Coincide por cohorte (no individualizado)');
});
