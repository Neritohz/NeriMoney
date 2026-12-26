'use strict';
/* Crea un archivo .xlsx real sin internet ni librerías.
   Un .xlsx es un ZIP con archivos XML adentro: aquí se arman ambos. */

const TABLA_CRC = Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1;
  return n >>> 0;
});
function crc32(bytes) {
  let c = 0xFFFFFFFF;
  for (const b of bytes) c = TABLA_CRC[(c ^ b) & 255] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}
function armarZip(archivos) {
  const cod = new TextEncoder(), partes = [], indice = [];
  let pos = 0;
  for (const [nombre, texto] of archivos) {
    const n = cod.encode(nombre), d = cod.encode(texto), crc = crc32(d);
    const local = new DataView(new ArrayBuffer(30)), central = new DataView(new ArrayBuffer(46));
    local.setUint32(0, 0x04034b50, true); central.setUint32(0, 0x02014b50, true);
    central.setUint16(4, 20, true);
    for (const [v, i] of [[local, 4], [central, 6]]) {
      v.setUint16(i, 20, true); v.setUint16(i + 2, 0x0800, true);
      v.setUint16(i + 8, 0x21, true); // fecha fija: 1/1/1980
      v.setUint32(i + 10, crc, true); v.setUint32(i + 14, d.length, true); v.setUint32(i + 18, d.length, true);
      v.setUint16(i + 22, n.length, true);
    }
    central.setUint32(42, pos, true);
    partes.push(local, n, d); indice.push(central, n);
    pos += 30 + n.length + d.length;
  }
  const largo = indice.reduce((s, p) => s + p.byteLength, 0), fin = new DataView(new ArrayBuffer(22));
  fin.setUint32(0, 0x06054b50, true);
  fin.setUint16(8, archivos.length, true); fin.setUint16(10, archivos.length, true);
  fin.setUint32(12, largo, true); fin.setUint32(16, pos, true);
  return new Blob([...partes, ...indice, fin], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const xml = (t) => String(t).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const letra = (i) => (i > 25 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') + String.fromCharCode(65 + i % 26);
const serial = (iso) => { const [a, m, d] = iso.split('-').map(Number); return Date.UTC(a, m - 1, d) / 86400000 + 25569; };

// estilos: 0 normal, 1 encabezado, 2 fecha, 3 dinero, 4 mes
const txt = (v, s = 0) => (r) => `<c r="${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
const num = (v, s = 3) => (r) => `<c r="${r}" s="${s}"><v>${v}</v></c>`;
const formula = (f, v) => (r) => `<c r="${r}" s="3"><f>${xml(f)}</f><v>${v}</v></c>`;

function hoja(filas, anchos, columnasFijas) {
  const ultima = letra(anchos.length - 1) + filas.length;
  const panel = columnasFijas
    ? '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>'
    : '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    + `<sheetViews><sheetView workbookViewId="0">${panel}</sheetView></sheetViews>`
    + '<cols>' + anchos.map((a, i) => `<col min="${i + 1}" max="${i + 1}" width="${a}" customWidth="1"/>`).join('') + '</cols>'
    + '<sheetData>' + filas.map((f, i) => `<row r="${i + 1}">` + f.map((c, j) => c(letra(j) + (i + 1))).join('') + '</row>').join('') + '</sheetData>'
    + `<autoFilter ref="A1:${ultima}"/></worksheet>`;
}

function crearExcel(movimientos, categorias, nombreMedio) {
  const orden = [...movimientos].sort((a, b) => a.fecha.localeCompare(b.fecha) || a.creado - b.creado);
  const enc = (t) => txt(t, 1), tipoTxt = { gasto: 'Gasto', ingreso: 'Ingreso' };
  const detalle = [['Fecha', 'Tipo', 'Categoría', 'Medio', 'Nota', 'Monto (S/)'].map(enc),
    ...orden.map((m) => [num(serial(m.fecha), 2), txt(tipoTxt[m.tipo]), txt(m.cat), txt(nombreMedio(m.medio)), txt(m.nota || ''), num((m.monto / 100).toFixed(2))])];

  const suma = (mes, tipo, cat) => (orden.reduce((s, m) => s + (m.fecha.startsWith(mes) && m.tipo === tipo && (!cat || m.cat === cat) ? m.monto : 0), 0) / 100).toFixed(2);
  const meses = [...new Set(orden.map((m) => m.fecha.slice(0, 7)))];
  const resumen = [['Mes', 'Ingresos', 'Gastos', 'Te queda', ...categorias].map(enc), ...meses.map((mes, i) => {
    const r = i + 2;
    const f = (tipo, cat) => `SUMIFS(Movimientos!$F:$F,Movimientos!$B:$B,"${tipoTxt[tipo]}",Movimientos!$A:$A,">="&$A${r},Movimientos!$A:$A,"<"&EDATE($A${r},1)`
      + (cat ? `,Movimientos!$C:$C,${cat}` : '') + ')';
    return [num(serial(mes + '-01'), 4), formula(f('ingreso'), suma(mes, 'ingreso')), formula(f('gasto'), suma(mes, 'gasto')),
      formula(`B${r}-C${r}`, (suma(mes, 'ingreso') - suma(mes, 'gasto')).toFixed(2)),
      ...categorias.map((c, j) => formula(f('gasto', letra(j + 4) + '$1'), suma(mes, 'gasto', c)))];
  })];

  const cab = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', NS = 'http://schemas.openxmlformats.org/';
  const REL = NS + 'officeDocument/2006/relationships', PAQ = NS + 'package/2006/', PRIN = NS + 'spreadsheetml/2006/main';
  const TIPO = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  return armarZip([
    ['[Content_Types].xml', cab + `<Types xmlns="${PAQ}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${TIPO}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TIPO}worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${TIPO}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${TIPO}styles+xml"/></Types>`],
    ['_rels/.rels', cab + `<Relationships xmlns="${PAQ}relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', cab + `<workbook xmlns="${PRIN}" xmlns:r="${REL}"><sheets><sheet name="Movimientos" sheetId="1" r:id="rId1"/><sheet name="Resumen por mes" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Movimientos!$A$1:$F$${detalle.length}</definedName><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'Resumen por mes'!$A$1:$${letra(categorias.length + 3)}$${resumen.length}</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`],
    ['xl/_rels/workbook.xml.rels', cab + `<Relationships xmlns="${PAQ}relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', cab + `<styleSheet xmlns="${PRIN}"><numFmts count="3"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="#,##0.00"/><numFmt numFmtId="166" formatCode="mmm\\ yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B6B5E"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
    ['xl/worksheets/sheet1.xml', hoja(detalle, [13, 11, 18, 20, 36, 14])],
    ['xl/worksheets/sheet2.xml', hoja(resumen, [13, 13, 13, 13, ...categorias.map((c) => Math.max(13, c.length + 5))], true)]
  ]);
}
