/* Respaldo en Excel con el formato del libro maestro (modelo: OLGA_COMPROBANTES_2026.xlsx):
 * hojas C, V, G, NE, F350 <MES>, IVA FORM 300 <rango> y COMPROBANTES <MES>, con fórmulas de Excel
 * y encabezados con color. Usa ExcelJS, que se carga solo cuando se hace un respaldo.
 * Las funciones de cálculo (ivaMainDe, formulario300HTML, formulario350HTML, etc.) son las mismas
 * que usa la pantalla, para que el Excel y la aplicación muestren exactamente los mismos números. */
// La lógica de la aplicación vive dentro de una función cerrada en index.html, así que sus funciones
// se reciben explícitamente en "ctx" (ver el final de index.html, donde se llama crearFormatoExcel).
window.crearFormatoExcel = function(ctx){
"use strict";
var S = ctx.S, fechaDMY = ctx.fechaDMY, partirDocumento = ctx.partirDocumento, extractDocRefFromDescripcion = ctx.extractDocRefFromDescripcion,
  ivaMainDe = ctx.ivaMainDe, extractTercFromDescripcion = ctx.extractTercFromDescripcion, nitDeComprobante = ctx.nitDeComprobante,
  nitEmpresaSinDV = ctx.nitEmpresaSinDV, terceroDeComprobante = ctx.terceroDeComprobante, tipoDocTexto = ctx.tipoDocTexto,
  mesDePer = ctx.mesDePer, mesTitulo = ctx.mesTitulo, esMercanciaComp = ctx.esMercanciaComp, cuentaByCodigo = ctx.cuentaByCodigo,
  formulario350HTML = ctx.formulario350HTML, formulario300HTML = ctx.formulario300HTML, periodoIvaDe = ctx.periodoIvaDe,
  nombreArchivoSeguro = ctx.nombreArchivoSeguro;

var EXCELJS_URL = "https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";
var EXCELJS_SRI = "sha384-Pqp51FUN2/qzfxZxBCtF0stpc9ONI6MYZpVqmo8m20SoaQCzf+arZvACkLkirlPz";

function cargarExcelJS(){
  if(window.ExcelJS) return Promise.resolve(window.ExcelJS);
  return new Promise(function(ok, fail){
    var s = document.createElement("script");
    s.src = EXCELJS_URL; s.integrity = EXCELJS_SRI; s.crossOrigin = "anonymous";
    s.onload = function(){ window.ExcelJS ? ok(window.ExcelJS) : fail(new Error("El módulo de Excel no quedó disponible")); };
    s.onerror = function(){ fail(new Error("No se pudo cargar el módulo de formato de Excel (¿sin internet?)")); };
    document.head.appendChild(s);
  });
}

/* ---------- estilos (copiados del libro modelo) ---------- */
var FMT = "_-* #,##0_-;\\-* #,##0_-;_-* \\-??_-;_-@_-";
function relleno(rgb){ return {type:"pattern", pattern:"solid", fgColor:{argb:rgb}}; }
var F_VERDE = relleno("FF348441"), F_AZUL = relleno("FF0070C0"), F_CELESTE = relleno("FF00B0F0");
var FONT_ENC = {name:"Calibri", size:10, bold:true, color:{argb:"FFFFFFFF"}};
var FONT_DATO = {name:"Calibri", size:10};
var FONT_NORM = {name:"Calibri", size:11};
var FONT_CAMB = {name:"Cambria", size:11, bold:true};
function r2(v){ return Math.round((Number(v)||0)*100)/100; }

function estiloCamb(cell, relleno_, numerico){
  cell.font = FONT_CAMB;
  if(relleno_) cell.fill = relleno_;
  if(numerico) cell.numFmt = FMT;
}
function celdaNum(cell, v, formula){
  cell.value = formula ? {formula:formula, result:v} : v;
  cell.font = FONT_NORM; cell.numFmt = FMT;
}
function fechaTxt(iso){ return fechaDMY(iso); }

/* ---------- hojas de datos: C, V, G, NE ---------- */
var ENC_BASE = ["Tipo de documento","CUFE/CUDE","Folio","Prefijo","Divisa","Forma de Pago","Medio de Pago","Fecha Emisión","Fecha Recepción",
  "NIT Emisor","Nombre Emisor","NIT Receptor","Nombre Receptor","EXENTO","BG 19","IVA","BG 5","IVA 5","SUBTOTAL","TOTAL IVA","TOTAL","Total"];
var ANCHOS_DATOS = [24,20,12,10,8,8,8,12,18,14,38,14,38,14,14,14,12,12,14,14,14,14,16,14,16,14];

function esDocSoporteRecibido(c){
  return c.tipo==="NC" && (c.lineas||[]).some(function(l){ return l.cuenta==="424525" || l.cuenta==="413518"; });
}
function filaDatos(c, emp, empresaEmite){
  var d = partirDocumento(extractDocRefFromDescripcion(c.descripcion));
  var s = ivaMainDe(c);
  var nombre = extractTercFromDescripcion(c.descripcion), nit = nitDeComprobante(c), nitE = nitEmpresaSinDV(emp);
  var tm = terceroDeComprobante(c);
  var esNC = /^Nota Cr/.test(c.descripcion||"");
  var lineas = c.lineas||[];
  var ret = 0, retVenta = 0, descuentoGlobal = 0;
  lineas.forEach(function(l){
    var cta = (l.cuenta||"").slice(0,4);
    if(cta==="2365") ret += (Number(l.credito)||0) - (Number(l.debito)||0);
    if(cta==="1355") retVenta += (Number(l.debito)||0) - (Number(l.credito)||0);
    // Descuento/bonificación del proveedor (factura con descuento global): la DIAN reporta el Total ya con el descuento restado.
    if(l.cuenta==="143595") descuentoGlobal += (Number(l.credito)||0) - (Number(l.debito)||0);
  });
  return {
    tipoDoc: (c.tipo==="CE" || esDocSoporteRecibido(c)) ? "Documento soporte" : tipoDocTexto(c),
    cufe: c.cufe||"", folio: d.folio, prefijo: d.prefijo, fecha: fechaTxt(c.fecha), iso: c.fecha||"",
    nitE: empresaEmite ? nitE : nit, nomE: empresaEmite ? emp.nombre : nombre,
    nitR: empresaEmite ? nit : nitE, nomR: empresaEmite ? nombre : emp.nombre,
    iva19: s.iva - (s.iva5||0), bg5: (s.iva5||0)>0 ? (s.iva5/5*100) : 0, iva5: s.iva5||0, total: s.main + s.iva - descuentoGlobal,
    ret: ret, retVenta: retVenta, neg: esNC, juridica: tm ? !!tm.es_juridica : true
  };
}
function filaNomina(c, emp){
  var d = partirDocumento(extractDocRefFromDescripcion(c.descripcion));
  return {
    tipoDoc: "Nomina Individual", cufe: c.cufe||"", folio: d.folio, prefijo: d.prefijo, fecha: fechaTxt(c.fecha), iso: c.fecha||"",
    nitE: nitEmpresaSinDV(emp), nomE: emp.nombre, nitR: "", nomR: extractTercFromDescripcion(c.descripcion)||c.descripcion||"",
    iva19: 0, bg5: 0, iva5: 0, total: Number(c.total_debito)||0, ret: 0, retVenta: 0, neg: false, juridica: true
  };
}
// tipo: "C" (con retención PJ/PN), "V" (retenciones que le practicaron + resumen por día), "G", "NE"
function hojaDatos(wb, nombre, filas, tipo){
  var ws = wb.addWorksheet(nombre, {views:[{state:"frozen", ySplit:1}]});
  var conPN = tipo==="C";
  var enc = ENC_BASE.concat(conPN ? ["BASE RETENCION PJ","RETENCION","BASE RETENCION PN","RETENCION"] : ["BASE RETENCION","RETENCION"]);
  ANCHOS_DATOS.forEach(function(w, i){ if(i < enc.length + 3) ws.getColumn(i+1).width = w; });
  var h = ws.getRow(1); h.height = 29.25;
  enc.forEach(function(t, i){
    var c = h.getCell(i+1);
    c.value = t; c.font = FONT_ENC; c.fill = F_VERDE; c.alignment = {horizontal:"center", vertical:"middle", wrapText:true};
  });
  var porDia = {};
  filas.forEach(function(f, i){
    var r = i + 2, row = ws.getRow(r);
    var txt = function(col, v){ if(v===""||v==null) return; var c = row.getCell(col); c.value = String(v); c.font = FONT_DATO; };
    var num = function(col, v, formula){ var c = row.getCell(col); c.value = formula ? {formula:formula, result:v} : v; c.font = FONT_DATO; c.numFmt = FMT; };
    txt(1, f.tipoDoc); txt(2, f.cufe); txt(3, f.folio); txt(4, f.prefijo); txt(5, "COP"); txt(8, f.fecha);
    txt(10, f.nitE); txt(11, f.nomE); txt(12, f.nitR); txt(13, f.nomR);
    var P = r2(f.iva19), Q = r2(f.bg5), R = r2(f.iva5), V = r2(f.total);
    var O = P/19*100, N = V-O-P-Q-R, S = N+O+Q, T = P+R, U = S+T;
    num(14, N, "V"+r+"-O"+r+"-P"+r+"-Q"+r+"-R"+r);
    num(15, O, "P"+r+"/19*100");
    num(16, P); num(17, Q); num(18, R);
    num(19, S, "N"+r+"+O"+r+"+Q"+r);
    num(20, T, "P"+r+"+R"+r);
    num(21, U, "S"+r+"+T"+r);
    num(22, V);
    var monto = tipo==="V" ? f.retVenta : f.ret;
    var baseF = f.neg ? "-S"+r : "S"+r, baseV = f.neg ? -S : S;
    if(conPN){
      var pj = f.juridica !== false;
      if(monto && pj){ num(23, baseV, baseF); num(24, r2(monto)); num(25, 0); num(26, 0); }
      else if(monto){ num(23, 0); num(24, 0); num(25, baseV, baseF); num(26, r2(monto)); }
      else { num(23, 0); num(24, 0); num(25, 0); num(26, 0); }
    } else {
      if(monto){ num(23, baseV, baseF); num(24, r2(monto)); } else { num(23, 0); num(24, 0); }
    }
    if(tipo==="V" && f.iso){ porDia[f.iso] = (porDia[f.iso]||0) + V; }
  });
  if(tipo==="V"){
    var hz = ws.getRow(1);
    [["Fecha Emisión",26],["Total del día",27]].forEach(function(p){
      var c = hz.getCell(p[1]); c.value = p[0]; c.font = FONT_ENC; c.fill = F_VERDE; c.alignment = {horizontal:"center", vertical:"middle", wrapText:true};
    });
    Object.keys(porDia).sort().forEach(function(iso, i){
      var r = i + 2, row = ws.getRow(r);
      var a = row.getCell(26); a.value = fechaTxt(iso); a.font = FONT_DATO;
      var b = row.getCell(27); b.value = {formula:"SUMIF(H:H,Z"+r+",V:V)", result:r2(porDia[iso])}; b.font = FONT_DATO; b.numFmt = FMT;
    });
  }
  return ws;
}

/* ---------- COMPROBANTES <MES> ---------- */
function hojaComprobantes(wb, per, nombreEmpresa, nombreHoja){
  var list = S.comprobantes.filter(function(c){ return c.periodo===per; });
  var LABELS = {FV:"COMPROBANTE DE VENTAS", FV_NC:"COMPROBANTE DE DEVOLUCIONES EN VENTAS", FV_ARR:"COMPROBANTE DE INGRESOS POR ARRENDAMIENTO", FV_SEMOV:"COMPROBANTE DE VENTA DE SEMOVIENTES",
    FC:"COMPROBANTE DE COMPRAS", FC_NC:"COMPROBANTE DE DEVOLUCIONES EN COMPRAS", FC_GASTO:"COMPROBANTE DE GASTOS", DC:"COMPROBANTE DE DESCUENTOS COMERCIALES CONDICIONADOS", CV:"COMPROBANTE DE COSTO DE VENTA"};
  var bloques = {};
  list.forEach(function(c){
    var desc = c.descripcion||"", key;
    var esDevol = /^Nota Crédito/.test(desc), esDC = /^Descuento Condicionado/.test(desc);
    var esIngEsp = (c.lineas||[]).some(function(l){ return l.cuenta==="424525"||l.cuenta==="413518"; });
    if(esDC) key = "DC";
    else if(c.tipo==="FV" || (c.tipo==="NC" && esIngEsp)){
      if(esDevol) key = "FV_NC";
      else key = (c.lineas||[]).some(function(l){return l.cuenta==="424525";}) ? "FV_ARR" : ((c.lineas||[]).some(function(l){return l.cuenta==="413518";}) ? "FV_SEMOV" : "FV");
    } else if(c.tipo==="FC" || c.tipo==="CE"){
      key = esDevol ? "FC_NC" : (esMercanciaComp(c) ? "FC" : "FC_GASTO");
    } else key = c.tipo;
    if(!bloques[key]) bloques[key] = {};
    (c.lineas||[]).forEach(function(l){
      var cu = l.cuenta||"";
      if(!bloques[key][cu]) bloques[key][cu] = {d:0,c:0};
      bloques[key][cu].d += Number(l.debito)||0;
      bloques[key][cu].c += Number(l.credito)||0;
    });
  });
  var orden = ["FV","FV_NC","FC","FC_NC","CV","FC_GASTO","DC","FV_ARR","FV_SEMOV","RC","CE","NC","NM"];
  var claves = Object.keys(bloques).sort(function(a,b){ var x = orden.indexOf(a), y = orden.indexOf(b); return (x<0?99:x)-(y<0?99:y); });
  var ws = wb.addWorksheet(nombreHoja);
  ws.getColumn(1).width = 48; ws.getColumn(2).width = 20; ws.getColumn(3).width = 20;
  var a1 = ws.getCell("A1"); a1.value = nombreEmpresa.toUpperCase()+" - COMPROBANTES CONTABLES"; estiloCamb(a1, F_AZUL);
  var a2 = ws.getCell("A2"); a2.value = mesTitulo(per)+" "+mesDePer(per).anio; estiloCamb(a2, F_CELESTE);
  var h = ws.getRow(4);
  [["Cuenta",false],["Débito",true],["Crédito",true]].forEach(function(p, i){ var c = h.getCell(i+1); c.value = p[0]; estiloCamb(c, null, p[1]); });
  var r = 5, subtotales = [], totD = 0, totC = 0;
  claves.forEach(function(k){
    var etiqueta = LABELS[k] || ("COMPROBANTE "+String(k).toUpperCase());
    var t = ws.getRow(r).getCell(1); t.value = etiqueta; estiloCamb(t, F_CELESTE);
    r++;
    var primera = r, sd = 0, sc = 0;
    Object.keys(bloques[k]).sort().forEach(function(cu){
      var v = bloques[k][cu], ac = cuentaByCodigo(cu), row = ws.getRow(r);
      var a = row.getCell(1); a.value = cu+"-"+(ac ? ac.nombre : ""); a.font = FONT_NORM;
      if(v.d) celdaNum(row.getCell(2), r2(v.d)); else row.getCell(2).numFmt = FMT;
      if(v.c) celdaNum(row.getCell(3), r2(v.c)); else row.getCell(3).numFmt = FMT;
      sd += v.d; sc += v.c; r++;
    });
    var ultima = r - 1, rowS = ws.getRow(r);
    var as = rowS.getCell(1); as.value = "Subtotal "+etiqueta; estiloCamb(as);
    var bs = rowS.getCell(2); bs.value = {formula:"SUM(B"+primera+":B"+ultima+")", result:r2(sd)}; estiloCamb(bs, null, true);
    var cs = rowS.getCell(3); cs.value = {formula:"SUM(C"+primera+":C"+ultima+")", result:r2(sc)}; estiloCamb(cs, null, true);
    subtotales.push(r); totD += sd; totC += sc;
    r += 2;
  });
  var rowT = ws.getRow(r);
  var at = rowT.getCell(1); at.value = "TOTAL GENERAL"; estiloCamb(at, F_CELESTE);
  var bt = rowT.getCell(2); bt.value = {formula: subtotales.map(function(x){ return "B"+x; }).join("+") || "0", result:r2(totD)}; estiloCamb(bt, null, true);
  var ct = rowT.getCell(3); ct.value = {formula: subtotales.map(function(x){ return "C"+x; }).join("+") || "0", result:r2(totC)}; estiloCamb(ct, null, true);
  return ws;
}

/* ---------- F350 <MES> ---------- */
function hoja350(wb, per, nombreEmpresa, nombreHoja){
  formulario350HTML(per);   // calcula el detalle y lo deja en S._det350
  var d = S._det350;
  if(!d || !d.filas || !d.filas.length) return false;
  var cfg = S.config || {};
  var tasaComp = cfg.tasa_compras!=null ? cfg.tasa_compras : 2.5, tasaArr = cfg.tasa_arrendamientos!=null ? cfg.tasa_arrendamientos : 3.5;
  var secs = ctx.secciones350().filter(function(sec){ return d.filas.some(function(x){ return x.sec===sec[0]; }); });
  var ws = wb.addWorksheet(nombreHoja);
  [36.4, 42, 14, 36, 16, 16].forEach(function(w, i){ ws.getColumn(i+1).width = w; });
  var a1 = ws.getCell("A1"); a1.value = nombreEmpresa.toUpperCase()+" - RETENCIÓN EN LA FUENTE POR COMPRAS"; estiloCamb(a1, F_AZUL);
  var a2 = ws.getCell("A2"); a2.value = mesTitulo(per)+" "+mesDePer(per).anio+" · Base para el Formulario 350 (Declaración mensual de retención en la fuente)"; a2.font = FONT_NORM;
  var a4 = ws.getCell("A4"); a4.value = "RESUMEN PARA FORMULARIO 350"; estiloCamb(a4, F_CELESTE);
  var hr = ws.getRow(6);
  ["Concepto","Casilla base","Base","Casilla retención","Retención"].forEach(function(t, i){ var c = hr.getCell(i+1); c.value = t; estiloCamb(c, null, i===2||i===4); });
  var filaResumen = 7, filaTotal = filaResumen + secs.length;
  var filaDetalle = filaTotal + 5;
  var layout = secs.map(function(sec){
    var f = d.filas.filter(function(x){ return x.sec===sec[0]; });
    var tit = filaDetalle, ini = tit + 2, fin = ini + f.length - 1;
    filaDetalle = fin + 3;
    return {sec:sec, filas:f, tit:tit, ini:ini, fin:fin};
  });
  var sumB = 0, sumR = 0;
  layout.forEach(function(L, i){
    var r = filaResumen + i, row = ws.getRow(r);
    var b = 0, rt = 0; L.filas.forEach(function(x){ b += x.base; rt += x.ret; });
    sumB += b; sumR += rt;
    var cas = String(L.sec[2]).split(" / ");
    var num = function(v){ return /^\d+$/.test(v||"") ? parseInt(v, 10) : (v||""); };
    var c1 = row.getCell(1); c1.value = L.sec[1]; c1.font = FONT_NORM;
    var c2 = row.getCell(2); c2.value = num(cas[0]); c2.font = FONT_NORM;
    celdaNum(row.getCell(3), r2(b), "SUM(E"+L.ini+":E"+L.fin+")");
    var c4 = row.getCell(4); c4.value = num(cas[1]); c4.font = FONT_NORM;
    celdaNum(row.getCell(5), r2(rt), "SUM(F"+L.ini+":F"+L.fin+")");
  });
  var rowT = ws.getRow(filaTotal);
  var at = rowT.getCell(1); at.value = "TOTAL"; estiloCamb(at);
  var bt = rowT.getCell(3); bt.value = {formula:"SUM(C"+filaResumen+":C"+(filaTotal-1)+")", result:r2(sumB)}; estiloCamb(bt, null, true);
  var et = rowT.getCell(5); et.value = {formula:"SUM(E"+filaResumen+":E"+(filaTotal-1)+")", result:r2(sumR)}; estiloCamb(et, null, true);
  layout.forEach(function(L){
    var t = ws.getRow(L.tit).getCell(1); t.value = "DETALLE - "+L.sec[1].toUpperCase(); estiloCamb(t, F_CELESTE);
    var tasa = /^arr/.test(L.sec[0]) ? tasaArr : (/^comp/.test(L.sec[0]) ? tasaComp : null);
    var hh = ws.getRow(L.tit+1);
    ["NIT","Tercero","Fecha","Tipo Documento","Base","Retención"+(tasa!=null ? " "+tasa+"%" : "")].forEach(function(tx, i){ var c = hh.getCell(i+1); c.value = tx; estiloCamb(c, null, i>=4); });
    L.filas.forEach(function(x, i){
      var row = ws.getRow(L.ini + i);
      [x.nit, x.tercero, fechaTxt(x.fecha), x.tipoDoc].forEach(function(v, j){ var c = row.getCell(j+1); c.value = v==null ? "" : String(v); c.font = FONT_NORM; });
      celdaNum(row.getCell(5), r2(x.base)); celdaNum(row.getCell(6), r2(x.ret));
    });
  });
  return true;
}

/* ---------- IVA FORM 300 <rango> ---------- */
function hoja300(wb, per, nombreEmpresa, nombreHoja){
  formulario300HTML(per);   // deja el cálculo en S._res300
  var r = S._res300; if(!r || !r.bruto) return false;
  var g = r.bruto, bim = r.bim, hay5 = r.hay5;
  var m2 = mesDePer(bim.periodos[bim.periodos.length-1]);
  var ws = wb.addWorksheet(nombreHoja);
  ws.getColumn(1).width = 78; for(var k=2;k<=5;k++) ws.getColumn(k).width = 22;
  var a1 = ws.getCell("A1"); a1.value = nombreEmpresa.toUpperCase()+" - IVA (FORMULARIO 300)"; estiloCamb(a1, F_AZUL);
  var a2 = ws.getCell("A2"); a2.value = mesTitulo(bim.periodos[0])+"-"+mesTitulo(bim.periodos[bim.periodos.length-1])+" "+m2.anio+" · Declaración del Impuesto sobre las Ventas - IVA ("+bim.tipo+") · Periodo DIAN "+bim.codigo; a2.font = FONT_NORM;
  var ptr = 4, V = {}, R = {};
  var seccion = function(titulo){
    var t = ws.getRow(ptr).getCell(1); t.value = titulo; estiloCamb(t, F_CELESTE); ptr++;
    var h = ws.getRow(ptr);
    [["Concepto",false],["Casilla",false],["Valor",true]].forEach(function(p, i){ var c = h.getCell(i+1); c.value = p[0]; estiloCamb(c, null, p[1]); });
    ptr++;
  };
  // fila de casilla: valor fijo, o fórmula con su resultado calculado; "total" = en negrita
  var fila = function(cas, etiqueta, valor, formula, total){
    var row = ws.getRow(ptr);
    V[cas] = r2(valor); R[cas] = ptr;
    var a = row.getCell(1), b = row.getCell(2), c = row.getCell(3);
    a.value = etiqueta; b.value = cas;
    if(total){ estiloCamb(a); estiloCamb(b); c.value = formula ? {formula:formula, result:V[cas]} : V[cas]; estiloCamb(c, null, true); }
    else { a.font = FONT_NORM; b.font = FONT_NORM; celdaNum(c, V[cas], formula); }
    ptr++;
  };
  var ref = function(cas){ return "C"+R[cas]; };
  var suma = function(lista){ return lista.map(ref).join("+"); };
  var salto = function(){ ptr++; };

  seccion("INGRESOS (VENTAS)");
  fila(28, "Por operaciones gravadas a la tarifa general (antes de devoluciones)", r.c28);
  if(hay5) fila(27, "Por operaciones gravadas al 5% (antes de devoluciones)", r.v5);
  fila(35, "Por operaciones exentas/excluidas", r.c35);
  var l41 = hay5 ? [28,27,35] : [28,35];
  fila(41, "Total ingresos brutos", l41.reduce(function(a,c){ return a+V[c]; }, 0), suma(l41), true);
  fila(42, "Devoluciones en ventas anuladas, rescindidas o resueltas", r.c42);
  fila(43, "Total ingresos netos recibidos durante el período", V[41]-V[42], ref(41)+"-"+ref(42), true);
  salto();
  seccion("IMPUESTO GENERADO");
  fila(59, "A la tarifa general (IVA generado en ventas, sin descontar devoluciones)", g.vNiva - g.vNiva5);
  if(hay5) fila(58, "A la tarifa del 5% (IVA generado en ventas, sin descontar devoluciones)", g.vNiva5);
  fila(66, "IVA recuperado en devoluciones en compras anuladas, rescindidas o resueltas", g.cDiva);
  var l67 = hay5 ? [59,58,66] : [59,66];
  fila(67, "Total impuesto generado por operaciones gravadas ("+(hay5?"59 + 58 + 66":"59 + 66")+")", l67.reduce(function(a,c){ return a+V[c]; }, 0), suma(l67), true);
  salto();
  seccion("COMPRAS");
  fila(51, "De bienes gravados a la tarifa general (nacionales, antes de devoluciones)", r.c51);
  if(hay5) fila(50, "De bienes gravados a la tarifa del 5% (antes de devoluciones)", r.comp5);
  fila(54, "De bienes y servicios excluidos, exentos y no gravados", r.c54);
  var l55 = hay5 ? [51,50,54] : [51,54];
  fila(55, "Total compras e importaciones brutas", l55.reduce(function(a,c){ return a+V[c]; }, 0), suma(l55), true);
  fila(56, "Devoluciones en compras anuladas, rescindidas o resueltas en este período", r.c56);
  fila(57, "Total compras netas realizadas durante el período", V[55]-V[56], ref(55)+"-"+ref(56), true);
  salto();
  seccion("IMPUESTOS DESCONTABLES");
  fila(72, "Por compras de bienes gravados a la tarifa general (sin descontar devoluciones)", g.cNiva - g.cNiva5);
  if(hay5) fila(71, "Por compras de bienes gravados a la tarifa del 5% (sin descontar devoluciones)", g.cNiva5);
  var l77 = hay5 ? [72,71] : [72];
  fila(77, "Total impuesto pagado o facturado", l77.reduce(function(a,c){ return a+V[c]; }, 0), suma(l77), true);
  fila(79, "IVA resultante por devoluciones en ventas anuladas, rescindidas o resueltas", g.vDiva);
  fila(81, "Total impuestos descontables (77 + 79)", V[77]+V[79], ref(77)+"+"+ref(79), true);
  salto();
  seccion("LIQUIDACIÓN");
  fila(82, "Saldo a pagar por el período fiscal (67 − 81)", Math.max(V[67]-V[81],0), "MAX("+ref(67)+"-"+ref(81)+",0)", true);
  fila(83, "Saldo a favor del período fiscal (81 − 67)", Math.max(V[81]-V[67],0), "MAX("+ref(81)+"-"+ref(67)+",0)", true);
  fila(84, "Saldo a favor del período fiscal anterior", r.c84 || 0);
  fila(85, "Retenciones por IVA que le practicaron", 0);
  fila(88, "Total saldo a pagar (82 − 84 − 85)", Math.max(V[82]-V[84]-V[85],0), "MAX("+ref(82)+"-"+ref(84)+"-"+ref(85)+",0)", true);
  fila(89, "Total saldo a favor (83 + 84 + 85 − 82)", Math.max(V[83]+V[84]+V[85]-V[82],0), "MAX("+ref(83)+"+"+ref(84)+"+"+ref(85)+"-"+ref(82)+",0)", true);
  salto();
  var tm = ws.getRow(ptr).getCell(1); tm.value = "DESGLOSE MENSUAL (referencia)"; estiloCamb(tm); ptr++;
  var hm = ws.getRow(ptr);
  ["Mes","IVA generado (59)","IVA recuperado devol. compras (66)","IVA compras (72)","IVA devol. ventas (79)"].forEach(function(t, i){ var c = hm.getCell(i+1); c.value = t; estiloCamb(c); });
  ptr++;
  r.meses.forEach(function(x){
    var row = ws.getRow(ptr);
    var a = row.getCell(1); a.value = mesTitulo(x.periodo); a.font = FONT_NORM;
    celdaNum(row.getCell(2), r2(x.vNiva)); celdaNum(row.getCell(3), r2(x.cDiva)); celdaNum(row.getCell(4), r2(x.cNiva)); celdaNum(row.getCell(5), r2(x.vDiva));
    ptr++;
  });
  return true;
}

/* ---------- libro completo de una empresa ---------- */
// Debe llamarse con los datos de la empresa ya cargados en S (ver conDatosDeEmpresa en index.html).
async function libroOlgaDeEmpresa(e){
  var ExcelJS = await cargarExcelJS();
  var emp = e, comps = S.comprobantes;
  var wb = new ExcelJS.Workbook();
  wb.creator = "Cuadre"; wb.created = new Date();
  var esPersonal = function(c){ return /\[personal\]/.test(c.descripcion||""); };
  var esDiverso = function(c){ return /\[diverso\]/.test(c.descripcion||""); };
  var esNCtxt = function(c){ return /^Nota Cr/.test(c.descripcion||""); };
  var ventas = comps.filter(function(c){ return c.tipo==="FV" || esDocSoporteRecibido(c); });
  var compras = comps.filter(function(c){ return c.tipo==="FC" && !esPersonal(c) && !esDiverso(c) && esMercanciaComp(c); });
  var gastos = comps.filter(function(c){ return (c.tipo==="FC" || c.tipo==="CE") && !esPersonal(c) && (esDiverso(c) || !esMercanciaComp(c)) && !esNCtxt(c); });
  var nominas = comps.filter(function(c){ return c.tipo==="NM"; });
  var porFecha = function(a, b){ return (a.iso<b.iso) ? -1 : (a.iso>b.iso ? 1 : 0); };
  var filasC = compras.map(function(c){ return filaDatos(c, emp, false); }).sort(porFecha);
  var filasV = ventas.map(function(c){ return filaDatos(c, emp, !esDocSoporteRecibido(c)); }).sort(porFecha);
  var filasG = gastos.map(function(c){ return filaDatos(c, emp, false); }).sort(porFecha);
  var filasN = nominas.map(function(c){ return filaNomina(c, emp); }).sort(porFecha);
  hojaDatos(wb, "C", filasC, "C");
  hojaDatos(wb, "V", filasV, "V");
  hojaDatos(wb, "G", filasG, "G");
  hojaDatos(wb, "NE", filasN, "NE");

  var anios = {}; comps.forEach(function(c){ if(c.periodo) anios[c.periodo.slice(0,4)] = 1; });
  var anioTxt = Object.keys(anios).sort().slice(-1)[0] || "";
  var variosAnios = Object.keys(anios).length > 1;
  var nombreMes = function(per){ var m = mesDePer(per); return m.nombre + (variosAnios ? " "+m.anio : ""); };
  var periodos = Object.keys(comps.reduce(function(o, c){ if(c.periodo) o[c.periodo] = 1; return o; }, {})).sort();

  periodos.slice().reverse().forEach(function(per){ hoja350(wb, per, emp.nombre, ("F350 "+nombreMes(per)).slice(0,31)); });
  var vistos = {};
  periodos.slice().reverse().forEach(function(per){
    var bim = periodoIvaDe(per);
    var clave = bim.codigo+"|"+bim.label;
    if(vistos[clave]) return;
    vistos[clave] = 1;
    var a = mesDePer(bim.periodos[0]), b = mesDePer(bim.periodos[bim.periodos.length-1]);
    hoja300(wb, per, emp.nombre, ("IVA FORM 300 "+a.abr+"-"+b.abr+" "+b.anio).slice(0,31));
  });
  periodos.forEach(function(per){ hojaComprobantes(wb, per, emp.nombre, ("COMPROBANTES "+nombreMes(per)).slice(0,31)); });

  var buf = await wb.xlsx.writeBuffer();
  var nLineas = comps.reduce(function(a, c){ return a + (c.lineas||[]).length; }, 0);
  var primero = nombreArchivoSeguro(emp.nombre).split("_")[0].toUpperCase() || "EMPRESA";
  return {buf: buf, anio: anioTxt, nComps: comps.length, nLineas: nLineas, nTerc: S.terceros.length, nombreBase: primero+"_COMPROBANTES_"+anioTxt};
}

return {libroOlgaDeEmpresa: libroOlgaDeEmpresa, cargarExcelJS: cargarExcelJS};
};
