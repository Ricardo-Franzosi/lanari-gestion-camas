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
    "const hbars=()=>''; const nm=()=>''; const factCargando=false; const factError=''; const API='api'; const SES={token:'t'};"
  ].join('\n');
  const render=new Function('DATA','RF','FACT','F',stub+html.slice(start,end)+'\nreturn vRech0();');
  const DATA={rechazos:L.parseRechazos([H, fila(1,'26/12/2026','Ejemplo Uno','11111111','','Rechazo conformado','Vigente')])};
  const FACT={liq:[{per:'2025-11',grupo:'Débito por recuperos',imp:-9000000},{per:'2026-11',grupo:'Débito por recuperos',imp:-17000000},{per:'2026-11',grupo:'Cargo adm. por rechazo',imp:-1000000}],porNro:{},sinNro:{}};
  const dic=render(DATA,{mes:'12',cat:'all'},FACT,L.fmt);
  assert.match(dic,/sin OP conciliadas al corte/);
  assert.match(dic,/Sin dato<\/b><span>Débitos por recuperos/);
  assert.doesNotMatch(dic,/\$ 0\.0 M/);
  const all=render(DATA,{mes:'all',cat:'all'},FACT,L.fmt);
  assert.match(all,/\$ 17\.0 M<\/b><span>Débitos por recuperos/);
  assert.match(all,/\$ 1\.0 M<\/b><span>Cargos administrativos/);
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
    "const fmtMM=n=>'$ '+(n/1e6).toFixed(1)+' M'; const fmtM=n=>String(n); const fmtN=n=>String(n); const hbars=()=>''; const nm=()=>'';",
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
