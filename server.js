const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');
const { 
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
  PageBreak, ImageRun, LevelFormat, convertInchesToTwip 
} = require('docx');
const JSZip = require('jszip');

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

// Configure Multer for Excel file uploads in-memory
const storage = multer.memoryStorage();
const upload = multer({
    storage: storage,
    fileFilter: (req, file, cb) => {
        const ext = path.extname(file.originalname).toLowerCase();
        if (ext === '.xlsx' || ext === '.xls') {
            cb(null, true);
        } else {
            cb(new Error('Hanya diperbolehkan mengupload file Excel (.xlsx / .xls)'));
        }
    }
});

// Server State: Dashboard Data (in-memory copy of "Realisasi Gate Out")
let dashboardDataset = [];

// Helper to normalize Excel date values
function parseExcelDate(val) {
    if (!val || val === '-') return null;
    const d = new Date(val);
    return isNaN(d.getTime()) ? null : d;
}

// Helper to safe-format string or '-'
function safeStr(val) {
    if (val === undefined || val === null || val === '' || val === '-') return '-';
    if (val instanceof Date) return val.toISOString().split('T')[0];
    return String(val).trim();
}

// ============================================================================
// REVISED SURAT PERINGATAN LONGSTAY GENERATOR - PT Terminal Petikemas Surabaya
// ============================================================================

// ─── KONSTANTA LAYOUT ────────────────────────────────────────────────────────
// A4: 11906 × 16838 twip, margin 2.54 cm = 1440 twip
const MARGIN        = convertInchesToTwip(1);           // 1440 twip
const CONTENT_WIDTH = 11906 - (MARGIN * 2);             // 9026 twip
const FONT          = 'Arial';
const FONT_SIZE     = 22;   // 11pt  (half-points)
const FONT_SIZE_TBL = 18;   // 9pt   (half-points) — untuk isi tabel
const SPACING       = { line: 360, lineRule: 'auto' };  // 1.5 line

// Indent level (twip)
const IND_L1 = 720;    // poin 1., 2., 3.
const IND_L2 = 1440;   // poin a. b. c. ...
const IND_L3 = 2160;   // poin (i) (ii)
const HANG   = 360;

// ─── KODE TARIF ──────────────────────────────────────────────────────────────
const PENUMPUKAN_KEYS = ['CMI.1', 'CMI.2', 'CMII.1', 'CMII.2', 'CMII.3'];
const TARIF_LABELS = {
  BK1: 'Behandle Karantina 1', BK2: 'Behandle Karantina 2',
  'CMI.1': 'Penumpukan', 'CMI.2': null, 'CMII.1': null, 'CMII.2': null, 'CMII.3': null,
  CMD: 'Denda Penumpukan',  GE1: 'Gerakan Ekstra 1',   GEE: 'Gerakan Ekstra Ekspor',
  LIS: 'Supply Listrik',    LOF: 'Lift Off',            LON: 'Lift On',
  MOB: 'Monitoring On Board', MON: 'Monitoring Reefer', PAS: 'Pas Pelabuhan',
  RCO: 'Receiving Cost',    STR: 'Stripping',           STU: 'Stuffing',
  WGS: 'Weighting Surcharge', VGM: 'VGM',
};
const TARIF_KEYS = Object.keys(TARIF_LABELS);

const EXCEL_COLS = [
  'Month','Container Name','Size','Status','Type','Arrival Ts',
  'LOP','LOP Address','Days','Consignee Name','Consignee Address',
  'Type Clearance','Number','Date',
  ...TARIF_KEYS,
  'Letter I LOP','Date Letter I LOP',
  'Letter I Consignee','Date Letter I Consignee',
  'Letter II LOP','Date Letter II LOP',
  'Letter II Consignee','Date Letter II Consignee',
  'Letter III LOP','Date Letter III LOP',
  'Letter III Consignee','Date Letter III Consignee',
];

// ─── FORMAT HELPERS ───────────────────────────────────────────────────────────
const BULAN = ['Januari','Februari','Maret','April','Mei','Juni',
               'Juli','Agustus','September','Oktober','November','Desember'];

function formatTanggal(d)      { if (!d) return ''; const dt = toDate(d); return `${dt.getDate()} ${BULAN[dt.getMonth()]} ${dt.getFullYear()}`; }
function formatTanggalSlash(d) { if (!d) return ''; const dt = toDate(d); return `${String(dt.getDate()).padStart(2,'0')}/${String(dt.getMonth()+1).padStart(2,'0')}/${dt.getFullYear()}`; }
function namaBulan(n)          { return BULAN[(parseInt(n)||1)-1] || 'Mei'; }
function toDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'string') { const m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) return new Date(+m[3],+m[2]-1,+m[1]); }
  return new Date(v);
}

function joinDan(arr) {
  if (!arr||!arr.length) return '';
  if (arr.length===1) return arr[0];
  if (arr.length===2) return arr[0]+' dan '+arr[1];
  return arr.slice(0,-1).join(', ')+', dan '+arr[arr.length-1];
}

function formatRupiah(n) {
  if (!n||isNaN(n)) return 'Rp 0';
  return 'Rp '+Math.round(n).toLocaleString('id-ID');
}

function terbilang(angka) {
  const sat = ['','Satu','Dua','Tiga','Empat','Lima','Enam','Tujuh','Delapan','Sembilan','Sepuluh','Sebelas'];
  function conv(n) {
    if (n<12)   return sat[n];
    if (n<20)   return sat[n-10]+' Belas';
    if (n<100)  return sat[Math.floor(n/10)]+' Puluh'+(n%10?' '+sat[n%10]:'');
    if (n<200)  return 'Seratus'+(n%100?' '+conv(n%100):'');
    if (n<1000) return sat[Math.floor(n/100)]+' Ratus'+(n%100?' '+conv(n%100):'');
    if (n<2000) return 'Seribu'+(n%1000?' '+conv(n%1000):'');
    if (n<1e6)  return conv(Math.floor(n/1000))+' Ribu'+(n%1000?' '+conv(n%1000):'');
    if (n<1e9)  return conv(Math.floor(n/1e6))+' Juta'+(n%1e6?' '+conv(n%1e6):'');
    return conv(Math.floor(n/1e9))+' Miliar'+(n%1e9?' '+conv(n%1e9):'');
  }
  const n = Math.round(Math.abs(angka));
  return n===0 ? 'Nol Rupiah' : conv(n)+' Rupiah';
}

const KATA_ANGKA = ['','satu','dua','tiga','empat','lima','enam','tujuh','delapan','sembilan','sepuluh',
                    'sebelas','dua belas','tiga belas','empat belas','lima belas',
                    'enam belas','tujuh belas','delapan belas','sembilan belas','dua puluh'];
function angkaKata(n) { return KATA_ANGKA[n] || n.toString(); }
function fmtJumlah(n) { return `${n} (${angkaKata(n)})`; }

// ─── PARSE EXCEL ─────────────────────────────────────────────────────────────
function parseExcel(buf) {
  const wb  = xlsx.read(buf, { type:'buffer', cellDates:true });
  const ws  = wb.Sheets[wb.SheetNames[0]];
  const raw = xlsx.utils.sheet_to_json(ws, { defval:null, raw:false });
  return raw.map(row => {
    const r = {};
    for (const k of Object.keys(row)) r[k.trim()] = row[k];
    for (const f of ['Arrival Ts','Date','Date Letter I LOP','Date Letter I Consignee',
                     'Date Letter II LOP','Date Letter II Consignee',
                     'Date Letter III LOP','Date Letter III Consignee'])
      if (r[f]) r[f] = toDate(r[f]);
    for (const k of TARIF_KEYS) r[k] = parseFloat(r[k])||0;
    r['Days'] = parseInt(r['Days'])||0;
    return r;
  });
}

// ─── LOGIKA SURAT ─────────────────────────────────────────────────────────────
function tentukanSurat(row) {
  const [il, ic, iil, iic, iiil] = [
    row['Letter I LOP'], row['Letter I Consignee'],
    row['Letter II LOP'], row['Letter II Consignee'],
    row['Letter III LOP'],
  ];
  if (!il)   return { level:1, pihak:'LOP' };
  if (!ic)   return { level:1, pihak:'Consignee' };
  if (!iil)  return { level:2, pihak:'LOP' };
  if (!iic)  return { level:2, pihak:'Consignee' };
  if (!iiil) return { level:3, pihak:'LOP' };
  return       { level:3, pihak:'Consignee' };
}

function groupBaris(rows) {
  const map = new Map();
  for (const row of rows) {
    const { level, pihak } = tentukanSurat(row);
    const name = pihak==='LOP' ? (row['LOP']||'') : (row['Consignee Name']||'');
    const key  = `${level}_${pihak}_${name}`;
    if (!map.has(key)) map.set(key, { level, pihak, recipientName:name, rows:[] });
    map.get(key).rows.push(row);
  }
  return [...map.values()];
}

// ─── TARIF ────────────────────────────────────────────────────────────────────
function hitungTarif(row) {
  const penumpukan = PENUMPUKAN_KEYS.reduce((s,k)=>s+(row[k]||0),0);
  const items = [];
  if (penumpukan>0) items.push({ label:'Penumpukan', nilai:penumpukan });
  for (const k of TARIF_KEYS) {
    if (PENUMPUKAN_KEYS.includes(k)||!TARIF_LABELS[k]) continue;
    const v = row[k]||0;
    if (v>0) items.push({ label:TARIF_LABELS[k], nilai:v });
  }
  return { items, total: items.reduce((s,i)=>s+i.nilai,0) };
}

// ─── DOCX BUILDING BLOCKS ────────────────────────────────────────────────────
function r(text, opts={}) {
  return new TextRun({ text, font:FONT, size:opts.size||FONT_SIZE,
    bold:opts.bold||false, italics:opts.italic||false });
}

function emptyPara() {
  return new Paragraph({ children:[r('')], spacing:SPACING });
}

// Paragraph rata kiri (untuk header surat)
function paraLeft(children) {
  return new Paragraph({ children, spacing:SPACING, alignment:AlignmentType.LEFT });
}

// Paragraph justify tanpa numbering
function paraJ(children, opts={}) {
  return new Paragraph({
    children: Array.isArray(children) ? children : [r(children)],
    spacing: SPACING,
    alignment: AlignmentType.JUSTIFIED,
    indent: opts.indent,
  });
}

// Paragraph BERNOMOR (gunakan numbering)
function paraNum(children, level, numRef) {
  return new Paragraph({
    numbering: { reference: numRef, level },
    children: Array.isArray(children) ? children : [r(children)],
    spacing: SPACING,
    alignment: AlignmentType.JUSTIFIED,
  });
}

// ─── BORDER TABEL ────────────────────────────────────────────────────────────
const B = { style:BorderStyle.SINGLE, size:4, color:'000000' };
const cellBorders = { top:B, bottom:B, left:B, right:B };

function mkCell(paragraphs, width, opts={}) {
  return new TableCell({
    children: paragraphs,
    borders: cellBorders,
    width: { size:width, type:WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    margins: { top:60, bottom:60, left:120, right:120 },
    shading: opts.header ? { fill:'FFFFFF', type:ShadingType.CLEAR } : undefined,
    columnSpan: opts.colspan||undefined,
  });
}

function cellPara(text, opts={}) {
  return new Paragraph({
    children: [new TextRun({ text:String(text||''), font:FONT, size:FONT_SIZE_TBL, bold:opts.bold||false })],
    alignment: opts.align||AlignmentType.LEFT,
    spacing: { line:276, lineRule:'auto' },
  });
}

// ─── TABEL 1: DETAIL CONTAINER ───────────────────────────────────────────────
function buatTabelContainer(rows) {
  // Lebar: No(500) ContNo(1500) Size(550) Status(650) Type(600) ArrivalTs(1300) NamaImportir(sisanya)
  const W = [500,1500,550,650,600,1300,1926]; // total = 9026
  const hdr = (t,w) => mkCell([new Paragraph({ children:[new TextRun({ text:t,font:FONT,size:FONT_SIZE_TBL,bold:true })], alignment:AlignmentType.CENTER, spacing:{line:276,lineRule:'auto'} })], w, {header:true});

  const sorted = [...rows].sort((a,b)=>(b.Days||0)-(a.Days||0));
  const dataRows = sorted.map((row,i) => new TableRow({ children:[
    mkCell([cellPara(i+1,{align:AlignmentType.CENTER})],          W[0]),
    mkCell([cellPara(row['Container Name']||'')],                  W[1]),
    mkCell([cellPara(row['Size']||'',{align:AlignmentType.CENTER})],W[2]),
    mkCell([cellPara(row['Status']||'',{align:AlignmentType.CENTER})],W[3]),
    mkCell([cellPara(row['Type']||'',{align:AlignmentType.CENTER})], W[4]),
    mkCell([cellPara(formatTanggalSlash(row['Arrival Ts']),{align:AlignmentType.CENTER})],W[5]),
    mkCell([cellPara(row['Consignee Name']||'')],                   W[6]),
  ]}));

  return new Table({
    width: { size:CONTENT_WIDTH, type:WidthType.DXA },
    columnWidths: W,
    rows: [
      new TableRow({ children:[ hdr('No',W[0]),hdr('Container No',W[1]),hdr('Size',W[2]),hdr('Status',W[3]),hdr('Type',W[4]),hdr('Arrival Ts',W[5]),hdr('Nama Importir',W[6]) ], tableHeader:true }),
      ...dataRows,
    ],
  });
}

// ─── TABEL 2: RINCIAN TARIF ──────────────────────────────────────────────────
// Spacing single (240) untuk semua sel tabel ini
// No. dan Container No pakai rowSpan sesuai jumlah item per container
function buatTabelTarif(rows) {
  const W = [450, 1500, 4500, 2576]; // total = 9026
  const SP1 = { line: 240, lineRule: 'auto' }; // spacing single

  // Helper paragraph single-spacing untuk tabel ini
  function tp(text, opts = {}) {
    return new Paragraph({
      children: [new TextRun({ text: String(text||''), font: FONT, size: FONT_SIZE_TBL, bold: opts.bold||false })],
      alignment: opts.align || AlignmentType.LEFT,
      spacing: SP1,
    });
  }

  // Cell dengan rowspan
  function spanCell(paragraphs, width, rowSpan, opts = {}) {
    return new TableCell({
      children: paragraphs,
      borders: cellBorders,
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 60, bottom: 60, left: 120, right: 120 },
      rowSpan: rowSpan || undefined,
      columnSpan: opts.colspan || undefined,
    });
  }

  // Header cell
  function hdr(text, width) {
    return new TableCell({
      children: [new Paragraph({ children:[new TextRun({ text, font:FONT, size:FONT_SIZE_TBL, bold:true })], alignment:AlignmentType.CENTER, spacing:SP1 })],
      borders: cellBorders,
      width: { size: width, type: WidthType.DXA },
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 60, bottom: 60, left: 120, right: 120 },
    });
  }

  const dataRows = [];
  let grandTotal = 0;
  let no = 1;

  for (const row of rows) {
    const { items, total } = hitungTarif(row);
    grandTotal += total;
    // +1 untuk baris Total
    const span = items.length + 1;

    items.forEach((item, idx) => {
      if (idx === 0) {
        // Baris pertama container: No + ContainerNo pakai rowSpan = items.length (TIDAK include baris Total)
        dataRows.push(new TableRow({ children: [
          spanCell([tp(String(no), { align: AlignmentType.CENTER })], W[0], items.length),
          spanCell([tp(row['Container Name']||'')],                   W[1], items.length),
          spanCell([tp(item.label)],                                  W[2], 1),
          spanCell([tp(formatRupiah(item.nilai), { align: AlignmentType.RIGHT })], W[3], 1),
        ]}));
      } else {
        // Baris berikutnya: hanya Rincian Biaya + Biaya (No & ContainerNo sudah di-span)
        dataRows.push(new TableRow({ children: [
          spanCell([tp(item.label)],                                               W[2], 1),
          spanCell([tp(formatRupiah(item.nilai), { align: AlignmentType.RIGHT })], W[3], 1),
        ]}));
      }
    });

    // Baris Total: colspan 3 kolom (No+ContainerNo+RincianBiaya) → Biaya bold
    dataRows.push(new TableRow({ children: [
      new TableCell({
        children: [tp('Total', { align: AlignmentType.CENTER, bold: true })],
        borders: cellBorders,
        columnSpan: 3,
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 60, bottom: 60, left: 120, right: 120 },
      }),
      spanCell([tp(formatRupiah(total), { align: AlignmentType.RIGHT, bold: true })], W[3], 1),
    ]}));

    no++;
  }

  // Grand Total: colspan 3 kolom pertama
  dataRows.push(new TableRow({ children: [
    new TableCell({
      children: [tp('Grand Total', { align: AlignmentType.CENTER, bold: true })],
      borders: cellBorders,
      columnSpan: 3,
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 60, bottom: 60, left: 120, right: 120 },
    }),
    spanCell([tp(formatRupiah(grandTotal), { align: AlignmentType.RIGHT, bold: true })], W[3], 1),
  ]}));

  return {
    tabel: new Table({
      width: { size: CONTENT_WIDTH, type: WidthType.DXA },
      columnWidths: W,
      rows: [
        new TableRow({ children: [hdr('No.',W[0]), hdr('Container No',W[1]), hdr('Rincian Biaya',W[2]), hdr('Biaya',W[3])], tableHeader: true }),
        ...dataRows,
      ],
    }),
    grandTotal,
  };
}

// ─── BUILD ISI SURAT ─────────────────────────────────────────────────────────
function buildIsiSurat(group, logoBuffer, letterNumber, docxDate) {
  const { level, pihak, rows } = group;
  const isLOP = pihak === 'LOP';
  const isSP1LOP = level === 1 && isLOP; // Apakah surat pertama (SP I LOP) tanpa merujuk
  const hasMerujuk = !isSP1LOP; // Semua selain SP I LOP memiliki bagian merujuk
  // Karena ada bagian "Merujuk" sebagai poin 1 di surat selain SP I LOP,
  // maka nomor urut poin utama bergeser:
  // - SP I LOP: poin 1=ucapan terima kasih, 2=data container, 3=penutup
  // - Lainnya: poin 1=merujuk, 2=ucapan terima kasih, 3=data container, 4=penutup
  // "angka 2/3 huruf d" mengacu ke poin data container
  const nomorPoinData = level === 1 ? 2 : 3; // angka yang disebut dalam kalimat "biaya tersebut pada angka X huruf d"
  const romawi = { 1:'I', 2:'II', 3:'III' }[level];
  const sample = rows[0];
  const bulanStr = namaBulan(sample['Month']);
  const tahun = sample['Arrival Ts'] ? toDate(sample['Arrival Ts']).getFullYear() : new Date().getFullYear();
  const tglSurat = formatTanggal(docxDate || new Date());
  const recipientName = isLOP ? (sample['LOP']||'') : (sample['Consignee Name']||'');
  const recipientAddress = isLOP ? (sample['LOP Address']||'') : (sample['Consignee Address']||'');
  const sorted = [...rows].sort((a,b)=>(b.Days||0)-(a.Days||0));

  // Grand total
  let grandTotal = 0;
  for (const row of rows) {
    const { total } = hitungTarif(row);
    grandTotal += total;
  }

  // Numbering config
  const NUM_REF = 'surat-num';
  const numberingConfig = [{
    reference: NUM_REF,
    levels: [
      // level 0 → 1. 2. 3.
      { level:0, format:LevelFormat.DECIMAL, text:'%1.', alignment:AlignmentType.LEFT, style:{ paragraph:{ indent:{ left:IND_L1, hanging:HANG }, spacing:SPACING }, run:{ font:FONT, size:FONT_SIZE } } },
      // level 1 → a. b. c.
      { level:1, format:LevelFormat.LOWER_LETTER, text:'%2.', alignment:AlignmentType.LEFT, style:{ paragraph:{ indent:{ left:IND_L2, hanging:HANG }, spacing:SPACING }, run:{ font:FONT, size:FONT_SIZE } } },
      // level 2 → (i) (ii) (iii)
      { level:2, format:LevelFormat.LOWER_ROMAN, text:'(%3)', alignment:AlignmentType.LEFT, style:{ paragraph:{ indent:{ left:IND_L3, hanging:HANG }, spacing:SPACING }, run:{ font:FONT, size:FONT_SIZE } } },
    ],
  }];

  const children = [];

  // ── LOGO ─────────────────────────────────────────────────────────────────
  if (logoBuffer) {
    children.push(new Paragraph({
      children:[new ImageRun({ data:logoBuffer, transformation:{ width:160, height:70 }, type:'png' })],
      alignment: AlignmentType.RIGHT,
      spacing: { after:240 },
    }));
  }

  // ── HEADER: Nomor / Lampiran / Perihal ────────────────────────────────────
  const NB = { style:BorderStyle.NONE, size:0, color:'FFFFFF' };
  const noB = { top:NB, bottom:NB, left:NB, right:NB };
  const W_HDR_L = Math.round(CONTENT_WIDTH * 0.55);
  const W_HDR_R = CONTENT_WIDTH - W_HDR_L;
  children.push(new Table({
    width: { size:CONTENT_WIDTH, type:WidthType.DXA },
    columnWidths: [W_HDR_L, W_HDR_R],
    borders: { top:NB, bottom:NB, left:NB, right:NB, insideH:NB, insideV:NB },
    rows:[new TableRow({ children:[
      new TableCell({ children:[
        paraLeft([r(`Nomor\t: ${letterNumber || ''}`)]),
        paraLeft([r('Lampiran : -')]),
        paraLeft([r('Perihal\t: Peringatan Ke-'+romawi+' Petikemas '), r('Longstay',{italic:true}), r(' Periode '+bulanStr+' '+tahun)]),
        paraLeft([r('\t\t '+recipientName)]),
      ], borders:noB, width:{size:W_HDR_L,type:WidthType.DXA}, margins:{top:0,bottom:0,left:0,right:0} }),
      new TableCell({ children:[
        paraLeft([r('')]),
        paraLeft([r('')]),
        new Paragraph({ children:[r(`Surabaya, ${tglSurat}`)], alignment:AlignmentType.RIGHT, spacing:SPACING }),
      ], borders:noB, width:{size:W_HDR_R,type:WidthType.DXA}, margins:{top:0,bottom:0,left:0,right:0} }),
    ]}),
  ]}));

  children.push(emptyPara());

  // ── KEPADA ────────────────────────────────────────────────────────────────
  children.push(paraLeft([r(`Kepada Yth. Pimpinan ${recipientName}`)]));
  children.push(paraLeft([r(recipientAddress)]));
  children.push(paraLeft([r('di')]));
  children.push(paraLeft([r('Surabaya')]));
  children.push(emptyPara());
  children.push(paraLeft([r('Dengan hormat,')]));
  children.push(emptyPara());

  // ── BAGIAN MERUJUK ────────────────────────────────────────────────────────
  if (level === 1 && !isLOP) {
    // SP I Consignee: satu kalimat merujuk ke Letter I LOP saja
    children.push(paraJ([
      r('Merujuk pada surat nomor '),
      r(sample['Letter I LOP']||''),
      r(` Tanggal ${formatTanggal(sample['Date Letter I LOP'])} Perihal Peringatan Ke-I Petikemas `),
      r('Longstay',{italic:true}),
      r(` Periode ${bulanStr} ${tahun} ${sample['LOP']||''}.`),
    ]));
    children.push(emptyPara());
  } else if (level >= 2 || (level === 3)) {
    // SP II LOP, SP II Consignee, SP III LOP, SP III Consignee:
    // poin 1 bernomor berisi list referensi surat sebelumnya
    const refs = [];
    if (sample['Letter I LOP']) refs.push({ nomor:sample['Letter I LOP'], tgl:formatTanggal(sample['Date Letter I LOP']), ke:'I', nama:sample['LOP']||'' });
    if (sample['Letter I Consignee']) refs.push({ nomor:sample['Letter I Consignee'], tgl:formatTanggal(sample['Date Letter I Consignee']), ke:'I', nama:sample['Consignee Name']||'' });
    if (sample['Letter II LOP']) refs.push({ nomor:sample['Letter II LOP'], tgl:formatTanggal(sample['Date Letter II LOP']), ke:'II', nama:sample['LOP']||'' });
    if (sample['Letter II Consignee']) refs.push({ nomor:sample['Letter II Consignee'], tgl:formatTanggal(sample['Date Letter II Consignee']), ke:'II', nama:sample['Consignee Name']||'' });

    if (refs.length) {
      children.push(paraNum([r('Merujuk pada surat dibawah ini:')], 0, NUM_REF));
      refs.forEach((ref) => {
        children.push(paraNum(
          [r(`Nomor ${ref.nomor} tanggal ${ref.tgl} Perihal Peringatan Ke-${ref.ke} Petikemas `), r('Longstay',{italic:true}), r(` Periode ${bulanStr} ${tahun} ${ref.nama}.`)],
          1, NUM_REF
        ));
      });
    }
  }

  // ── POIN TERIMA KASIH ─────────────────────────────────────────────────────
  children.push(paraNum(
    [r(`Pertama-tama PT Terminal Petikemas Surabaya (TPS) mengucapkan terima kasih bahwa ${recipientName} mempercayakan bisnis kepada TPS, dalam hal ini adalah untuk memberikan layanan jasa kepelabuhanan dan jasa terkait kepelabuhanan.`)],
    0, NUM_REF
  ));

  // ── POIN DATA CONTAINER ───────────────────────────────────────────────────
  const jumlahCont = rows.length;
  // "masing-masing" hanya jika container lebih dari 1
  const kataMasingMasing = jumlahCont > 1 ? 'masing-masing ' : '';
  children.push(paraNum(
    [r(`Bahwa berdasarkan data yang tercatat pada sistem TPS, terdapat ${fmtJumlah(jumlahCont)} unit petikemas `),
     r('longstay',{italic:true}),
     r(' dengan detail tersebut di bawah ini:')],
    0, NUM_REF
  ));

  // 2a/3a. Lama penumpukan
  const daysStr = joinDan([...new Set(sorted.map(r2=>String(r2['Days']||0)))]);
  const arrivStr = joinDan([...new Set(sorted.map(r2=>formatTanggalSlash(r2['Arrival Ts'])))]);
  children.push(paraNum(
    [r(`Petikemas dibongkar dan ditumpuk di lapangan penumpukan TPS ${kataMasingMasing}selama ${daysStr} hari terhitung sejak tanggal ${arrivStr} hingga tanggal surat ini.`)],
    1, NUM_REF
  ));

  // 2b/3b. Nomor SPPB
  const uniqueNums = [...new Set(rows.map(rx=>rx['Number']).filter(Boolean))];
  const uniqueDates = [...new Set(rows.map(rx=>formatTanggal(rx['Date'])).filter(Boolean))];
  const typeClear = rows[0]?.['Type Clearance']||'SPPB';
  children.push(paraNum(
    [r(`Petikemas sudah mendapatkan respon ${typeClear} dengan ${uniqueNums.length>1?'masing-masing nomor':'nomor'} ${joinDan(uniqueNums)} tertanggal ${joinDan(uniqueDates)}, dengan detail informasi berikut:`)],
    1, NUM_REF
  ));

  // Tabel container
  children.push(emptyPara());
  children.push(buatTabelContainer(sorted));
  children.push(emptyPara());

  // 2c/3c. Masih di lapangan
  children.push(paraNum(
    [r('Bahwa hingga tanggal surat ini, petikemas tersebut masih berada di lapangan penumpukan TPS sehingga berdampak pada kinerja TPS.')],
    1, NUM_REF
  ));

  // 2d/3d. Biaya
  const isLampiran = rows.length > 5;
  const biayaAkhir = isLampiran ? ', sesuai dengan rincian yang tercantum pada lampiran.' : ', sesuai dengan rincian yang tercantum pada tabel sebagai berikut :';
  if (isLOP) {
    const byConsignee = new Map();
    for (const row of rows) {
      const cn = row['Consignee Name']||'';
      if (!byConsignee.has(cn)) byConsignee.set(cn,0);
      byConsignee.set(cn, byConsignee.get(cn)+hitungTarif(row).total);
    }
    const entries = [...byConsignee.entries()];
    const biayaText = entries.map(([cn,tot])=>`${cn} dari TPS sejak tanggal bongkar sampai dengan tanggal surat ini adalah sebesar ${formatRupiah(tot)} (${terbilang(tot)})`).join(' dan ');
    children.push(paraNum(
      [r(`Bahwa biaya yang timbul atas jasa kepelabuhanan dan/atau jasa terkait kepelabuhanan sesuai layanan jasa yang telah diberikan TPS kepada dan dinikmati oleh ${biayaText} sebelum pajak, materai, dan biaya administrasi pembuatan `),
       r('job order',{italic:true}), r(biayaAkhir)],
      1, NUM_REF
    ));
  } else {
    children.push(paraNum(
      [r(`Bahwa biaya yang timbul atas jasa kepelabuhanan dan/atau jasa terkait kepelabuhanan sesuai layanan jasa yang telah diberikan TPS kepada dan dinikmati oleh ${recipientName} dari TPS sejak tanggal bongkar sampai dengan tanggal surat ini adalah sebesar ${formatRupiah(grandTotal)} (`),
       r(terbilang(grandTotal),{italic:true,bold:true}),
       r(`) sebelum pajak, materai, dan biaya administrasi pembuatan `),
       r('job order',{italic:true}), r(biayaAkhir)],
      1, NUM_REF
    ));
  }

  // Tabel tarif (jika ≤5 container)
  const { tabel:tabelTarif } = buatTabelTarif(sorted);
  if (!isLampiran) {
    children.push(emptyPara());
    children.push(tabelTarif);
    children.push(emptyPara());
  }

  // 2e/3e. Biaya menyesuaikan
  // Nomor poin data container: 2 (SP I LOP) atau 3 (semua yang ada merujuk)
  children.push(paraNum(
    [r(`Bahwa biaya tersebut pada angka ${nomorPoinData} huruf d di atas akan terus disesuaikan berdasarkan lamanya waktu penumpukan petikemas dan tarif yang berlaku di TPS.`)],
    1, NUM_REF
  ));

  // 2f/3f. Harapan tindaklanjut
  children.push(paraNum(
    [r(`Bahwa TPS akan sangat menghargai apabila ${recipientName} dapat membantu dilakukannya tindaklanjut terhadap ${fmtJumlah(jumlahCont)} petikemas yang menjadi objek peringatan dalam surat ini, dalam waktu selambat-lambatnya 7 (tujuh) hari kalender sejak tanggal surat ini, masing-masing sebagai berikut:`)],
    1, NUM_REF
  ));

  // (i) bayar
  const consigneesInLetter = isLOP ? [...new Set(rows.map(rx=>rx['Consignee Name']).filter(Boolean))] : [recipientName];
  children.push(paraNum(
    [r(`Menyelesaikan kewajiban pembayaran biaya atas jasa kepelabuhanan dan/atau jasa terkait kepelabuhanan sesuai layanan jasa yang telah diberikan TPS kepada ${joinDan(consigneesInLetter)} sesuai dengan tarif yang berlaku di TPS;`)],
    2, NUM_REF
  ));

  // (ii) keluarkan container
  children.push(paraNum(
    [r('Mengeluarkan petikemas '), r('longstay',{italic:true}), r(' tersebut dari lapangan penumpukan TPS;')],
    2, NUM_REF
  ));

  // 2g/3g. Narahubung
  children.push(paraNum(
    [r('Dalam rangka penyelesaian hal dimaksud dalam surat ini, Saudari Ratu Sawitri R.P, Asistant Manager Hubungan Pelanggan TPS merupakan narahubung yang tepat dan oleh karenanya dapat dihubungi melalui nomor telepon 031-3202073 atau nomor WA 082132232895.')],
    1, NUM_REF
  ));

  // ── POIN PENUTUP ──────────────────────────────────────────────────────────
  children.push(paraNum(
    [r(`Demikian Peringatan ${romawi} ini disampaikan, TPS akan sangat menghargai perhatian dan kerjasama yang baik ${recipientName}, dalam penyelesaian `),
     r('longstay container',{italic:true}), r(' ini, terima kasih.')],
    0, NUM_REF
  ));

  children.push(emptyPara());
  children.push(emptyPara());

  // ── TTD ───────────────────────────────────────────────────────────────────
  const W_LEFT = Math.round(CONTENT_WIDTH * 0.5);
  const W_RIGHT = CONTENT_WIDTH - W_LEFT;
  children.push(new Table({
    width:{ size:CONTENT_WIDTH, type:WidthType.DXA },
    columnWidths:[W_LEFT, W_RIGHT],
    borders:{ top:NB, bottom:NB, left:NB, right:NB, insideH:NB, insideV:NB },
    rows:[new TableRow({ children:[
      new TableCell({ children:[new Paragraph({ children:[r('')] })], borders:noB, width:{size:W_LEFT,type:WidthType.DXA} }),
      new TableCell({ children:[
        new Paragraph({ children:[r('PT TERMINAL PETIKEMAS SURABAYA',{bold:true})], alignment:AlignmentType.CENTER, spacing:SPACING }),
        new Paragraph({ children:[r('PLT. DIREKTUR OPERASI',{bold:true})], alignment:AlignmentType.CENTER, spacing:SPACING }),
        emptyPara(), emptyPara(), emptyPara(), emptyPara(),
        new Paragraph({ children:[r('NOOR BUDIWAN',{bold:true})], alignment:AlignmentType.CENTER, spacing:SPACING }),
      ], borders:noB, width:{size:W_RIGHT,type:WidthType.DXA} }),
    ]}),
  ]}));

  // ── LAMPIRAN (>5 container) ───────────────────────────────────────────────
  if (isLampiran) {
    children.push(new Paragraph({ children:[new PageBreak()], spacing:SPACING }));
    // Judul lampiran: bold + underline
    children.push(new Paragraph({
      children:[r('Biaya Yang Timbul atas Jasa Kepelabuhanan dan/atau Jasa Terkait Kepelabuhanan', { bold:true, underline:{} })],
      spacing:SPACING,
    }));
    children.push(emptyPara());

    if (isLOP) {
      // Per consignee: "A. PT. X", "B. PT. Y"
      const byConsignee = new Map();
      for (const row of sorted) {
        const cn = row['Consignee Name']||'';
        if (!byConsignee.has(cn)) byConsignee.set(cn,[]);
        byConsignee.get(cn).push(row);
      }
      const alfaKapital = (i) => String.fromCharCode(65 + i);
      let idx = 0;
      for (const [cn, cRows] of byConsignee) {
        children.push(new Paragraph({
          children:[r(`${alfaKapital(idx)}.\t${cn}`, {bold:true})],
          spacing:SPACING,
        }));
        children.push(emptyPara());
        const { tabel } = buatTabelTarif(cRows);
        children.push(tabel);
        children.push(emptyPara());
        idx++;
      }
    } else {
      // Bukan LOP, langsung tabel
      children.push(tabelTarif);
    }
  }

  return { children, numberingConfig };
}

// ─── GENERATE DOCX ───────────────────────────────────────────────────────────
async function generateDocx(group, logoBuffer, letterNumber, docxDate) {
  const { children, numberingConfig } = buildIsiSurat(group, logoBuffer, letterNumber, docxDate);

  const doc = new Document({
    numbering: { config: numberingConfig },
    styles: {
      default: {
        document: {
          run: { font:FONT, size:FONT_SIZE },
          paragraph: { spacing:SPACING },
        },
      },
    },
    sections:[{
      properties:{
        page:{
          size:{ width:11906, height:16838 },
          margin:{ top:MARGIN, bottom:MARGIN, left:MARGIN, right:MARGIN },
        },
      },
      children,
    }],
  });

  return Packer.toBuffer(doc);
}

// ─── GENERATE TEMPLATE EXCEL ─────────────────────────────────────────────────
function generateTemplate() {
  const wb = xlsx.utils.book_new();
  const contoh = {
    'Month':5, 'Container Name':'CSNU7189494', 'Size':40, 'Status':'FULL', 'Type':'DRY',
    'Arrival Ts':'31/03/2026 19:34', 'LOP':'PT Ocean Network Express Indonesia',
    'LOP Address':'Jalan Perak 34, Surabaya', 'Days':61, 'Consignee Name':'PT. PAL Indonesia',
    'Consignee Address':'Kenjeran 234, Surabaya', 'Type Clearance':'SPPB',
    'Number':'059079/WBC.11/KPP.MP.01/2026', 'Date':'30/04/2026',
    'BK1':0,'BK2':0,'CMI.1':5000000,'CMI.2':5000000,'CMII.1':5000000,'CMII.2':5000000,'CMII.3':73600,
    'CMD':2250000,'GE1':0,'GEE':0,'LIS':0,'LOF':0,'LON':429000,'MOB':0,'MON':0,
    'PAS':10000,'RCO':0,'STR':0,'STU':0,'WGS':0,'VGM':0,
    'Letter I LOP':'','Date Letter I LOP':'','Letter I Consignee':'','Date Letter I Consignee':'',
    'Letter II LOP':'','Date Letter II LOP':'','Letter II Consignee':'','Date Letter II Consignee':'',
    'Letter III LOP':'','Date Letter III LOP':'','Letter III Consignee':'','Date Letter III Consignee':'',
  };
  const ws = xlsx.utils.json_to_sheet([contoh],{ header:EXCEL_COLS });
  ws['!cols'] = EXCEL_COLS.map(c=>({ wch:Math.max(c.length+2,15) }));
  xlsx.utils.book_append_sheet(wb, ws, 'Data Longstay');

  const petunjuk = [
    ['PETUNJUK PENGISIAN TEMPLATE SURAT PERINGATAN LONGSTAY TPS'],[''],
    ['KOLOM','KETERANGAN','CONTOH'],
    ['Month','Nomor bulan (1-12)','5'],
    ['Container Name','Nomor container','CSNU7189494'],
    ['Size','20, 40, atau 45','40'],['Status','FULL atau EMPTY','FULL'],
    ['Type','DRY, OVR, RFR, dll','DRY'],
    ['Arrival Ts','Tanggal kedatangan DD/MM/YYYY HH:mm','31/03/2026 19:34'],
    ['LOP','Nama perusahaan LOP','PT Ocean Network Express Indonesia'],
    ['LOP Address','Alamat LOP','Jalan Perak 34, Surabaya'],
    ['Days','Lama penumpukan (hari)','61'],
    ['Consignee Name','Nama consignee/importir','PT. PAL Indonesia'],
    ['Consignee Address','Alamat consignee','Kenjeran 234, Surabaya'],
    ['Type Clearance','SPPB, BC23, dll','SPPB'],
    ['Number','Nomor clearance','059079/WBC.11/KPP.MP.01/2026'],
    ['Date','Tanggal clearance DD/MM/YYYY','30/04/2026'],[''],
    ['TARIF — isi 0 jika tidak ada'],
    ['CMI.1 s.d CMII.3','Penumpukan hari ke-1 s.d ke-5+','5000000'],
    ['CMD','Denda Penumpukan','2250000'],['LON','Lift On','429000'],
    ['PAS','Pas Pelabuhan','10000'],['...','(lihat kolom template)',''],[''],
    ['RIWAYAT SURAT — kosongkan jika belum pernah dikirim'],
    ['Letter I LOP','Nomor SP I ke LOP',''],
    ['Date Letter I LOP','Tanggal SP I LOP DD/MM/YYYY',''],
    ['... dst','',''],[''],
    ['LOGIKA OTOMATIS:'],
    ['Semua kosong','→ Generate SP I LOP'],
    ['SP I LOP terisi','→ Generate SP I Consignee'],
    ['SP I keduanya terisi','→ Generate SP II LOP'],
    ['SP I + SP II LOP','→ Generate SP II Consignee'],
    ['SP I + SP II semua','→ Generate SP III LOP'],
    ['SP I + SP II + SP III LOP','→ Generate SP III Consignee'],
  ];
  const wsPet = xlsx.utils.aoa_to_sheet(petunjuk);
  wsPet['!cols'] = [{ wch:28 },{ wch:50 },{ wch:40 }];
  xlsx.utils.book_append_sheet(wb, wsPet, 'Petunjuk');
  return xlsx.write(wb,{ type:'buffer', bookType:'xlsx' });
}

// ==========================================
// API ENDPOINTS
// ==========================================

const sqlite3 = require('sqlite3').verbose();
const dbPath = process.env.DATABASE_URL || path.join(__dirname, 'longstay.db');
const db = new sqlite3.Database(dbPath);

// Helper to save/update a single record in SQLite
function saveRecordToDb(record) {
    db.run(`
        INSERT OR REPLACE INTO containers (
            no, containerNo, size, status, type, documentType, stackTs, gateOutTs, lopName, consigneeName,
            numLetterILop, dateLetterILop, numLetterIILop, dateLetterIILop, numLetterIIILop, dateLetterIIILop,
            numLetterIConsignee, dateLetterIConsignee, numLetterIIConsignee, dateLetterIIConsignee, numLetterIIIConsignee, dateLetterIIIConsignee
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `, [
        record.no,
        record.containerNo.toUpperCase().trim(),
        record.size,
        record.status,
        record.type,
        record.documentType,
        record.stackTs ? new Date(record.stackTs).toISOString() : null,
        record.gateOutTs ? new Date(record.gateOutTs).toISOString() : null,
        record.lopName,
        record.consigneeName,
        record.numLetterILop,
        record.dateLetterILop ? new Date(record.dateLetterILop).toISOString() : null,
        record.numLetterIILop,
        record.dateLetterIILop ? new Date(record.dateLetterIILop).toISOString() : null,
        record.numLetterIIILop,
        record.dateLetterIIILop ? new Date(record.dateLetterIIILop).toISOString() : null,
        record.numLetterIConsignee,
        record.dateLetterIConsignee ? new Date(record.dateLetterIConsignee).toISOString() : null,
        record.numLetterIIConsignee,
        record.dateLetterIIConsignee ? new Date(record.dateLetterIIConsignee).toISOString() : null,
        record.numLetterIIIConsignee,
        record.dateLetterIIIConsignee ? new Date(record.dateLetterIIIConsignee).toISOString() : null
    ], (err) => {
        if (err) console.error('[ERROR] Gagal menyimpan/memperbarui record di SQLite:', err);
    });
}

// Helper to delete a record from SQLite
function deleteRecordFromDb(containerNo) {
    db.run(`DELETE FROM containers WHERE UPPER(containerNo) = ?`, [containerNo.toUpperCase()], (err) => {
        if (err) console.error('[ERROR] Gagal menghapus record dari SQLite:', err);
    });
}

// Load dynamic data on startup
function initDataStore() {
    // Create DB table if not exists
    db.serialize(() => {
        db.run(`
            CREATE TABLE IF NOT EXISTS containers (
                no INTEGER,
                containerNo TEXT PRIMARY KEY,
                size INTEGER,
                status TEXT,
                type TEXT,
                documentType TEXT,
                stackTs TEXT,
                gateOutTs TEXT,
                lopName TEXT,
                consigneeName TEXT,
                numLetterILop TEXT,
                dateLetterILop TEXT,
                numLetterIILop TEXT,
                dateLetterIILop TEXT,
                numLetterIIILop TEXT,
                dateLetterIIILop TEXT,
                numLetterIConsignee TEXT,
                dateLetterIConsignee TEXT,
                numLetterIIConsignee TEXT,
                dateLetterIIConsignee TEXT,
                numLetterIIIConsignee TEXT,
                dateLetterIIIConsignee TEXT
            )
        `, (err) => {
            if (err) {
                console.error('[ERROR] Gagal membuat tabel SQLite:', err);
                return;
            }

            // Check if containers table is empty
            db.get(`SELECT COUNT(*) as count FROM containers`, (err, row) => {
                if (err) {
                    console.error('[ERROR] Gagal mengecek tabel SQLite:', err);
                    return;
                }

                if (row.count === 0) {
                    // Seed from Excel
                    const filePath = path.join(__dirname, 'Rekapitulasi Surat Longstay.xlsx');
                    if (!fs.existsSync(filePath)) {
                        console.warn(`[WARN] File Excel tidak ditemukan. Memulai dengan SQLite kosong.`);
                        return;
                    }
                    
                    try {
                        console.log(`[INFO] SQLite kosong. Membaca data awal dari ${filePath}...`);
                        const workbook = xlsx.readFile(filePath, { cellDates: true });
                        const sheetName = 'Realisasi Gate Out';
                        const sheet = workbook.Sheets[sheetName];
                        if (!sheet) {
                            console.error(`[ERROR] Sheet "${sheetName}" tidak ditemukan di file Excel.`);
                            return;
                        }

                        const rawRows = xlsx.utils.sheet_to_json(sheet, { raw: true, defval: '' });
                        const parsed = rawRows.map((row) => {
                            const normalizedRow = {};
                            for (const key in row) {
                                const cleanKey = key.trim().replace(/\s+/g, ' ');
                                normalizedRow[cleanKey] = row[key];
                            }

                            const gateOutTs = parseExcelDate(normalizedRow['Gate Out Ts']);
                            if (gateOutTs && gateOutTs.getFullYear() > 2026) {
                                return null;
                            }

                            const containerNo = safeStr(normalizedRow['Container No']).toUpperCase().trim();
                            if (!containerNo || containerNo === '-') return null;

                            return {
                                no: parseInt(normalizedRow['No'], 10) || 0,
                                containerNo,
                                size: parseInt(normalizedRow['Size'] || normalizedRow['Size '], 10) || 20,
                                status: safeStr(normalizedRow['Status']),
                                type: safeStr(normalizedRow['Type']),
                                documentType: safeStr(normalizedRow['Document Type']),
                                stackTs: parseExcelDate(normalizedRow['Stack Ts']),
                                gateOutTs: gateOutTs,
                                lopName: safeStr(normalizedRow['LOP Name']),
                                consigneeName: safeStr(normalizedRow['Consignee Name']),
                                
                                numLetterILop: safeStr(normalizedRow['Number Letter I LOP']),
                                dateLetterILop: parseExcelDate(normalizedRow['Date Letter I LOP']),
                                numLetterIILop: safeStr(normalizedRow['Number Letter II LOP'] || normalizedRow['Number  Letter II LOP']),
                                dateLetterIILop: parseExcelDate(normalizedRow['Date Letter II LOP'] || normalizedRow['Date  Letter II LOP']),
                                numLetterIIILop: safeStr(normalizedRow['Number Letter III LOP'] || normalizedRow['Number  Letter III LOP']),
                                dateLetterIIILop: parseExcelDate(normalizedRow['Date Letter III LOP'] || normalizedRow['Date  Letter III LOP']),
                                
                                numLetterIConsignee: safeStr(normalizedRow['Number Letter I Consignee'] || normalizedRow['Number  Letter I Consignee']),
                                dateLetterIConsignee: parseExcelDate(normalizedRow['Date Number Letter I Consignee'] || normalizedRow['Date Number  Letter I Consignee'] || normalizedRow['Date Letter I Consignee']),
                                numLetterIIConsignee: safeStr(normalizedRow['Number Number Letter II Consignee'] || normalizedRow['Number Number  Letter II Consignee']),
                                dateLetterIIConsignee: parseExcelDate(normalizedRow['Date Number Letter II Consignee'] || normalizedRow['Date Number  Letter II Consignee'] || normalizedRow['Date Letter II Consignee']),
                                numLetterIIIConsignee: safeStr(normalizedRow['Number Number Letter III Consignee'] || normalizedRow['Number Number  Letter III Consignee']),
                                dateLetterIIIConsignee: parseExcelDate(normalizedRow['Date Number Letter III Consignee'] || normalizedRow['Date Number  Letter III Consignee'] || normalizedRow['Date Letter III Consignee']),
                            };
                        }).filter(Boolean);

                        // Save all parsed to DB
                        const stmt = db.prepare(`
                            INSERT OR REPLACE INTO containers (
                                no, containerNo, size, status, type, documentType, stackTs, gateOutTs, lopName, consigneeName,
                                numLetterILop, dateLetterILop, numLetterIILop, dateLetterIILop, numLetterIIILop, dateLetterIIILop,
                                numLetterIConsignee, dateLetterIConsignee, numLetterIIConsignee, dateLetterIIConsignee, numLetterIIIConsignee, dateLetterIIIConsignee
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        `);

                        parsed.forEach(p => {
                            stmt.run(
                                p.no, p.containerNo, p.size, p.status, p.type, p.documentType,
                                p.stackTs ? p.stackTs.toISOString() : null,
                                p.gateOutTs ? p.gateOutTs.toISOString() : null,
                                p.lopName, p.consigneeName,
                                p.numLetterILop, p.dateLetterILop ? p.dateLetterILop.toISOString() : null,
                                p.numLetterIILop, p.dateLetterIILop ? p.dateLetterIILop.toISOString() : null,
                                p.numLetterIIILop, p.dateLetterIIILop ? p.dateLetterIIILop.toISOString() : null,
                                p.numLetterIConsignee, p.dateLetterIConsignee ? p.dateLetterIConsignee.toISOString() : null,
                                p.numLetterIIConsignee, p.dateLetterIIConsignee ? p.dateLetterIIConsignee.toISOString() : null,
                                p.numLetterIIIConsignee, p.dateLetterIIIConsignee ? p.dateLetterIIIConsignee.toISOString() : null
                            );
                            
                            // Map calculated fields for memory array
                            let dwellDays = 0;
                            if (p.stackTs && p.gateOutTs) {
                                const diffTime = Math.abs(p.gateOutTs - p.stackTs);
                                dwellDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
                            }
                            p.dwellDays = dwellDays;

                            let lastLetter = 'None';
                            if (p.numLetterIIIConsignee && p.numLetterIIIConsignee !== '-') {
                                lastLetter = 'SP III Consignee';
                            } else if (p.numLetterIIILop && p.numLetterIIILop !== '-') {
                                lastLetter = 'SP III LOP';
                            } else if (p.numLetterIIConsignee && p.numLetterIIConsignee !== '-') {
                                lastLetter = 'SP II Consignee';
                            } else if (p.numLetterIILop && p.numLetterIILop !== '-') {
                                lastLetter = 'SP II LOP';
                            } else if (p.numLetterIConsignee && p.numLetterIConsignee !== '-') {
                                lastLetter = 'SP I Consignee';
                            } else if (p.numLetterILop && p.numLetterILop !== '-') {
                                lastLetter = 'SP I LOP';
                            }
                            p.lastLetterLevel = lastLetter;

                            dashboardDataset.push(p);
                        });
                        stmt.finalize();
                        console.log(`[INFO] Berhasil menanamkan ${dashboardDataset.length} data awal ke SQLite dan memori.`);
                    } catch (err) {
                        console.error('[ERROR] Gagal memuat data awal dari Excel ke SQLite:', err);
                    }
                } else {
                    // Load from SQLite
                    db.all(`SELECT * FROM containers`, (err, rows) => {
                        if (err) {
                            console.error('[ERROR] Gagal membaca data dari SQLite:', err);
                            return;
                        }

                        dashboardDataset = rows.map(r => {
                            const p = {
                                no: r.no,
                                containerNo: r.containerNo,
                                size: r.size,
                                status: r.status,
                                type: r.type,
                                documentType: r.documentType,
                                stackTs: r.stackTs ? new Date(r.stackTs) : null,
                                gateOutTs: r.gateOutTs ? new Date(r.gateOutTs) : null,
                                lopName: r.lopName,
                                consigneeName: r.consigneeName,
                                
                                numLetterILop: r.numLetterILop,
                                dateLetterILop: r.dateLetterILop ? new Date(r.dateLetterILop) : null,
                                numLetterIILop: r.numLetterIILop,
                                dateLetterIILop: r.dateLetterIILop ? new Date(r.dateLetterIILop) : null,
                                numLetterIIILop: r.numLetterIIILop,
                                dateLetterIIILop: r.dateLetterIIILop ? new Date(r.dateLetterIIILop) : null,
                                
                                numLetterIConsignee: r.numLetterIConsignee,
                                dateLetterIConsignee: r.dateLetterIConsignee ? new Date(r.dateLetterIConsignee) : null,
                                numLetterIIConsignee: r.numLetterIIConsignee,
                                dateLetterIIConsignee: r.dateLetterIIConsignee ? new Date(r.dateLetterIIConsignee) : null,
                                numLetterIIIConsignee: r.numLetterIIIConsignee,
                                dateLetterIIIConsignee: r.dateLetterIIIConsignee ? new Date(r.dateLetterIIIConsignee) : null,
                            };

                            let dwellDays = 0;
                            if (p.stackTs && p.gateOutTs) {
                                const diffTime = Math.abs(p.gateOutTs - p.stackTs);
                                dwellDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
                            }
                            p.dwellDays = dwellDays;

                            let lastLetter = 'None';
                            if (p.numLetterIIIConsignee && p.numLetterIIIConsignee !== '-') {
                                lastLetter = 'SP III Consignee';
                            } else if (p.numLetterIIILop && p.numLetterIIILop !== '-') {
                                lastLetter = 'SP III LOP';
                            } else if (p.numLetterIIConsignee && p.numLetterIIConsignee !== '-') {
                                lastLetter = 'SP II Consignee';
                            } else if (p.numLetterIILop && p.numLetterIILop !== '-') {
                                lastLetter = 'SP II LOP';
                            } else if (p.numLetterIConsignee && p.numLetterIConsignee !== '-') {
                                lastLetter = 'SP I Consignee';
                            } else if (p.numLetterILop && p.numLetterILop !== '-') {
                                lastLetter = 'SP I LOP';
                            }
                            p.lastLetterLevel = lastLetter;

                            return p;
                        });

                        console.log(`[INFO] Berhasil memuat ${dashboardDataset.length} data dari database SQLite ke memori.`);
                    });
                }
            });
        });
    });
}

// Run startup load
initDataStore();

// 1. Authentication Endpoint
app.post('/api/login', (req, res) => {
    const { username, password } = req.body;
    if (username === 'admin' && password === 'admin44') {
        res.json({ success: true, user: { username: 'admin', role: 'Administrator' } });
    } else {
        res.status(401).json({ success: false, message: 'Username atau password salah.' });
    }
});

// 2. Fetch Dashboard Dataset
app.get('/api/dashboard-data', (req, res) => {
    // Unique list values for dashboard filters
    const lops = [...new Set(dashboardDataset.map(d => d.lopName).filter(Boolean))].sort();
    const consignees = [...new Set(dashboardDataset.map(d => d.consigneeName).filter(Boolean))].sort();
    
    // Extracted months from Gate Out Ts for selector (Capped at Year 2026!)
    const months = [...new Set(dashboardDataset.map(d => {
        if (!d.gateOutTs) return null;
        const date = new Date(d.gateOutTs);
        if (isNaN(date.getTime())) return null;
        const y = date.getFullYear();
        if (y > 2026) return null; // cap
        const m = String(date.getMonth() + 1).padStart(2, '0');
        return `${y}-${m}`;
    }).filter(Boolean))].sort().reverse();

    res.json({
        success: true,
        data: dashboardDataset,
        filterOptions: {
            lops,
            consignees,
            months
        }
    });
});

// 3. Add Container Record to Dashboard
app.post('/api/dashboard-data', (req, res) => {
    try {
        const record = req.body;
        
        // Validation
        if (!record.containerNo) {
            return res.status(400).json({ success: false, message: 'Nomor Container wajib diisi.' });
        }
        
        // Uniqueness check
        const exists = dashboardDataset.some(d => d.containerNo.toLowerCase() === record.containerNo.toLowerCase());
        if (exists) {
            return res.status(400).json({ success: false, message: `Container ${record.containerNo} sudah terdaftar di database.` });
        }

        const stackTs = record.stackTs ? new Date(record.stackTs) : null;
        const gateOutTs = record.gateOutTs ? new Date(record.gateOutTs) : null;

        if (stackTs && gateOutTs && gateOutTs < stackTs) {
            return res.status(400).json({ success: false, message: 'Tanggal Gate Out tidak boleh sebelum Tanggal Stack.' });
        }

        // Standardize new record
        const newRecord = {
            no: dashboardDataset.length > 0 ? Math.max(...dashboardDataset.map(d => d.no)) + 1 : 1,
            containerNo: record.containerNo.toUpperCase().trim(),
            size: parseInt(record.size, 10) || 20,
            status: record.status || 'FULL',
            type: record.type || 'DRY',
            documentType: record.documentType || 'SPPB',
            stackTs: stackTs,
            gateOutTs: gateOutTs,
            lopName: record.lopName || '-',
            consigneeName: record.consigneeName || '-',
            
            numLetterILop: record.numLetterILop || '-',
            dateLetterILop: record.dateLetterILop ? new Date(record.dateLetterILop) : null,
            numLetterIILop: record.numLetterIILop || '-',
            dateLetterIILop: record.dateLetterIILop ? new Date(record.dateLetterIILop) : null,
            numLetterIIILop: record.numLetterIIILop || '-',
            dateLetterIIILop: record.dateLetterIIILop ? new Date(record.dateLetterIIILop) : null,
            
            numLetterIConsignee: record.numLetterIConsignee || '-',
            dateLetterIConsignee: record.dateLetterIConsignee ? new Date(record.dateLetterIConsignee) : null,
            numLetterIIConsignee: record.numLetterIIConsignee || '-',
            dateLetterIIConsignee: record.dateLetterIIConsignee ? new Date(record.dateLetterIIConsignee) : null,
            numLetterIIIConsignee: record.numLetterIIIConsignee || '-',
            dateLetterIIIConsignee: record.dateLetterIIIConsignee ? new Date(record.dateLetterIIIConsignee) : null,
        };

        // Recalculate Dwell Days
        let dwellDays = 0;
        if (newRecord.stackTs && newRecord.gateOutTs) {
            const diffTime = Math.abs(newRecord.gateOutTs - newRecord.stackTs);
            dwellDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
        }
        newRecord.dwellDays = dwellDays;

        // Recalculate Last Letter
        let lastLetter = 'None';
        if (newRecord.numLetterIIIConsignee && newRecord.numLetterIIIConsignee !== '-') {
            lastLetter = 'SP III Consignee';
        } else if (newRecord.numLetterIIILop && newRecord.numLetterIIILop !== '-') {
            lastLetter = 'SP III LOP';
        } else if (newRecord.numLetterIIConsignee && newRecord.numLetterIIConsignee !== '-') {
            lastLetter = 'SP II Consignee';
        } else if (newRecord.numLetterIILop && newRecord.numLetterIILop !== '-') {
            lastLetter = 'SP II LOP';
        } else if (newRecord.numLetterIConsignee && newRecord.numLetterIConsignee !== '-') {
            lastLetter = 'SP I Consignee';
        } else if (newRecord.numLetterILop && newRecord.numLetterILop !== '-') {
            lastLetter = 'SP I LOP';
        }
        newRecord.lastLetterLevel = lastLetter;

        dashboardDataset.unshift(newRecord); // Insert at beginning
        saveRecordToDb(newRecord); // Persist to database!

        res.json({ success: true, message: `Container ${newRecord.containerNo} berhasil ditambahkan!`, record: newRecord });
    } catch (err) {
        res.status(500).json({ success: false, message: 'Server error: ' + err.message });
    }
});

// 4. Update Container Inline (Dashboard)
app.put('/api/dashboard-data/:containerNo', (req, res) => {
    try {
        const containerNo = req.params.containerNo.toUpperCase();
        const updates = req.body;

        const idx = dashboardDataset.findIndex(d => d.containerNo === containerNo);
        if (idx === -1) {
            return res.status(404).json({ success: false, message: 'Container tidak ditemukan.' });
        }

        const existing = dashboardDataset[idx];

        // Format dates if supplied
        const stackTs = updates.stackTs !== undefined ? (updates.stackTs ? new Date(updates.stackTs) : null) : existing.stackTs;
        const gateOutTs = updates.gateOutTs !== undefined ? (updates.gateOutTs ? new Date(updates.gateOutTs) : null) : existing.gateOutTs;

        if (stackTs && gateOutTs && gateOutTs < stackTs) {
            return res.status(400).json({ success: false, message: 'Tanggal Gate Out tidak boleh sebelum Tanggal Stack.' });
        }

        // Apply fields safely
        const updated = {
            ...existing,
            size: updates.size !== undefined ? (parseInt(updates.size, 10) || 20) : existing.size,
            status: updates.status !== undefined ? safeStr(updates.status) : existing.status,
            type: updates.type !== undefined ? safeStr(updates.type) : existing.type,
            documentType: updates.documentType !== undefined ? safeStr(updates.documentType) : existing.documentType,
            stackTs,
            gateOutTs,
            lopName: updates.lopName !== undefined ? safeStr(updates.lopName) : existing.lopName,
            consigneeName: updates.consigneeName !== undefined ? safeStr(updates.consigneeName) : existing.consigneeName,
            
            numLetterILop: updates.numLetterILop !== undefined ? safeStr(updates.numLetterILop) : existing.numLetterILop,
            dateLetterILop: updates.dateLetterILop !== undefined ? (updates.dateLetterILop ? new Date(updates.dateLetterILop) : null) : existing.dateLetterILop,
            numLetterIILop: updates.numLetterIILop !== undefined ? safeStr(updates.numLetterIILop) : existing.numLetterIILop,
            dateLetterIILop: updates.dateLetterIILop !== undefined ? (updates.dateLetterIILop ? new Date(updates.dateLetterIILop) : null) : existing.dateLetterIILop,
            numLetterIIILop: updates.numLetterIIILop !== undefined ? safeStr(updates.numLetterIIILop) : existing.numLetterIIILop,
            dateLetterIIILop: updates.dateLetterIIILop !== undefined ? (updates.dateLetterIIILop ? new Date(updates.dateLetterIIILop) : null) : existing.dateLetterIIILop,
            
            numLetterIConsignee: updates.numLetterIConsignee !== undefined ? safeStr(updates.numLetterIConsignee) : existing.numLetterIConsignee,
            dateLetterIConsignee: updates.dateLetterIConsignee !== undefined ? (updates.dateLetterIConsignee ? new Date(updates.dateLetterIConsignee) : null) : existing.dateLetterIConsignee,
            numLetterIIConsignee: updates.numLetterIIConsignee !== undefined ? safeStr(updates.numLetterIIConsignee) : existing.numLetterIIConsignee,
            dateLetterIIConsignee: updates.dateLetterIIConsignee !== undefined ? (updates.dateLetterIIConsignee ? new Date(updates.dateLetterIIConsignee) : null) : existing.dateLetterIIConsignee,
            numLetterIIIConsignee: updates.numLetterIIIConsignee !== undefined ? safeStr(updates.numLetterIIIConsignee) : existing.numLetterIIIConsignee,
            dateLetterIIIConsignee: updates.dateLetterIIIConsignee !== undefined ? (updates.dateLetterIIIConsignee ? new Date(updates.dateLetterIIIConsignee) : null) : existing.dateLetterIIIConsignee,
        };

        // Recompute fields
        let dwellDays = 0;
        if (updated.stackTs && updated.gateOutTs) {
            const diffTime = Math.abs(updated.gateOutTs - updated.stackTs);
            dwellDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
        }
        updated.dwellDays = dwellDays;

        let lastLetter = 'None';
        if (updated.numLetterIIIConsignee && updated.numLetterIIIConsignee !== '-') {
            lastLetter = 'SP III Consignee';
        } else if (updated.numLetterIIILop && updated.numLetterIIILop !== '-') {
            lastLetter = 'SP III LOP';
        } else if (updated.numLetterIIConsignee && updated.numLetterIIConsignee !== '-') {
            lastLetter = 'SP II Consignee';
        } else if (updated.numLetterIILop && updated.numLetterIILop !== '-') {
            lastLetter = 'SP II LOP';
        } else if (updated.numLetterIConsignee && updated.numLetterIConsignee !== '-') {
            lastLetter = 'SP I Consignee';
        } else if (updated.numLetterILop && updated.numLetterILop !== '-') {
            lastLetter = 'SP I LOP';
        }
        updated.lastLetterLevel = lastLetter;

        dashboardDataset[idx] = updated;
        saveRecordToDb(updated); // Persist to database!

        res.json({ success: true, message: `Container ${containerNo} berhasil diperbarui!`, record: updated });
    } catch (err) {
        res.status(500).json({ success: false, message: 'Server error: ' + err.message });
    }
});

// 5. Delete Container Row
app.delete('/api/dashboard-data/:containerNo', (req, res) => {
    const containerNo = req.params.containerNo.toUpperCase();
    const idx = dashboardDataset.findIndex(d => d.containerNo === containerNo);
    if (idx === -1) {
        return res.status(404).json({ success: false, message: 'Container tidak ditemukan.' });
    }
    
    dashboardDataset.splice(idx, 1);
    deleteRecordFromDb(containerNo); // Remove from database!
    res.json({ success: true, message: `Data container ${containerNo} berhasil dihapus.` });
});

// 6. Template download for Excel
app.get('/api/download-template', (req, res) => {
    try {
        const buffer = generateTemplate();
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=Template_SuratPeringatan_Longstay.xlsx');
        res.send(buffer);
    } catch (err) {
        res.status(500).json({ success: false, message: 'Server error: ' + err.message });
    }
});

// 7. Parse uploaded Excel for Surat Maker
app.post('/api/parse-manifest', upload.single('manifest'), (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ success: false, message: 'Mohon upload file Excel (.xlsx).' });
        }

        const rows = parseExcel(req.file.buffer);
        if (rows.length === 0) {
            return res.status(400).json({ success: false, message: 'File Excel kosong atau format tidak sesuai.' });
        }

        // Required manifest columns check
        const sampleRow = rows[0];
        const rawKeys = Object.keys(sampleRow);
        const requiredFields = ['Container Name', 'Size', 'Status', 'Type', 'Arrival Ts', 'LOP', 'Consignee Name'];
        const missing = requiredFields.filter(f => !rawKeys.includes(f));
        if (missing.length > 0) {
            return res.status(400).json({
                success: false,
                message: `Format kolom tidak valid. Kolom berikut tidak ditemukan: ${missing.join(', ')}`
            });
        }

        // Process containers
        const parsedContainers = rows.map((row, index) => {
            const { level, pihak } = tentukanSurat(row);
            const romawi = { 1:'I', 2:'II', 3:'III' }[level];
            const nextLetter = `SP ${romawi} ${pihak}`;
            
            const { total } = hitungTarif(row);
            const penumpukan = PENUMPUKAN_KEYS.reduce((s, k) => s + (row[k] || 0), 0);

            return {
                id: index + 1,
                month: safeStr(row['Month']),
                containerNo: safeStr(row['Container Name']),
                size: parseInt(row['Size'], 10) || 20,
                status: safeStr(row['Status']),
                type: safeStr(row['Type']),
                arrivalTs: row['Arrival Ts'],
                lopName: safeStr(row['LOP']),
                lopAddress: safeStr(row['LOP Address']),
                days: parseInt(row['Days'], 10) || 0,
                consigneeName: safeStr(row['Consignee Name']),
                consigneeAddress: safeStr(row['Consignee Address']),
                typeClearance: safeStr(row['Type Clearance']),
                documentNo: safeStr(row['Number']),
                documentDate: row['Date'],

                // Tariffs
                ...row, // include CMI.1, CMD, BK1, BK2, LON, etc.
                penumpukan,
                total,

                // History Letters
                sp1LopNum: safeStr(row['Letter I LOP']),
                date1Lop: row['Date Letter I LOP'],
                sp1ConsNum: safeStr(row['Letter I Consignee']),
                date1Cons: row['Date Letter I Consignee'],
                sp2LopNum: safeStr(row['Letter II LOP']),
                date2Lop: row['Date Letter II LOP'],
                sp2ConsNum: safeStr(row['Letter II Consignee']),
                date2Cons: row['Date Letter II Consignee'],
                sp3LopNum: safeStr(row['Letter III LOP']),
                date3Lop: row['Date Letter III LOP'],
                sp3ConsNum: safeStr(row['Letter III Consignee']),
                date3Cons: row['Date Letter III Consignee'],

                // Determined action
                nextLetter
            };
        });

        // Group letters by next action + LOP or Consignee
        const groups = groupBaris(rows);
        const letterList = groups.map((g, idx) => {
            const romawi = { 1:'I', 2:'II', 3:'III' }[g.level];
            const nextLvl = `SP ${romawi} ${g.pihak}`;
            const recipientType = g.pihak;
            
            // Map container details
            const mappedContainers = g.rows.map(row => parsedContainers.find(c => c.containerNo === row['Container Name']));

            return {
                id: idx + 1,
                recipientType,
                recipientName: g.recipientName,
                recipientAddress: recipientType === 'LOP' ? g.rows[0]['LOP Address'] : g.rows[0]['Consignee Address'],
                level: nextLvl,
                month: g.rows[0]['Month'],
                containers: mappedContainers,
                totalContainers: g.rows.length,
                totalValue: mappedContainers.reduce((sum, c) => sum + c.total, 0)
            };
        });

        res.json({
            success: true,
            summary: {
                totalContainers: parsedContainers.length,
                totalLops: [...new Set(parsedContainers.map(c => c.lopName))].filter(c => c !== '-').length,
                totalConsignees: [...new Set(parsedContainers.map(c => c.consigneeName))].filter(c => c !== '-').length,
                totalLettersIdentified: letterList.length
            },
            containers: parsedContainers,
            letters: letterList
        });

    } catch (err) {
        res.status(500).json({ success: false, message: 'Server error: ' + err.message });
    }
});

// 8. Generate Letters .docx Endpoint using User's Exact buildIsiSurat Formatting
app.post('/api/generate-letters', async (req, res) => {
    try {
        const { startingNumber, letterDate, letters } = req.body;
        
        if (!letters || letters.length === 0) {
            return res.status(400).json({ success: false, message: 'Tidak ada surat yang dipilih untuk digenerate.' });
        }

        const docxDate = letterDate ? new Date(letterDate) : new Date();
        const zip = new JSZip();

        // Sequential letter number counter
        let currentNumStr = startingNumber || 'TPS/LS/2026/001';
        let numPrefix = '';
        let numSeq = 1;
        let numSuffix = '';

        // Try parsing sequential number e.g. "TPS/LS/2026/001" -> prefix="TPS/LS/2026/", seq=1, suffix=""
        const match = currentNumStr.match(/^(.*?)([0-9]+)([^0-9]*)$/);
        if (match) {
            numPrefix = match[1];
            numSeq = parseInt(match[2], 10);
            numSuffix = match[3];
        }

        for (let i = 0; i < letters.length; i++) {
            const letterData = letters[i];
            
            // Format current sequence number
            const seqStr = String(numSeq).padStart(match ? match[2].length : 3, '0');
            const letterNumber = match ? `${numPrefix}${seqStr}${numSuffix}` : `${currentNumStr}_${i + 1}`;
            numSeq++;

            // Reconstruct exact "group" matching what buildIsiSurat needs
            const group = {
                level: letterData.level.split(' ')[1] === 'I' ? 1 : letterData.level.split(' ')[1] === 'II' ? 2 : 3,
                pihak: letterData.recipientType,
                rows: letterData.containers.map(c => {
                    const row = {};
                    row['Month'] = c.month;
                    row['Container Name'] = c.containerNo;
                    row['Size'] = c.size;
                    row['Status'] = c.status;
                    row['Type'] = c.type;
                    row['Arrival Ts'] = c.arrivalTs ? new Date(c.arrivalTs) : null;
                    row['LOP'] = c.lopName;
                    row['LOP Address'] = c.lopAddress;
                    row['Days'] = c.days;
                    row['Consignee Name'] = c.consigneeName;
                    row['Consignee Address'] = c.consigneeAddress;
                    row['Type Clearance'] = c.typeClearance;
                    row['Number'] = c.documentNo;
                    row['Date'] = c.documentDate ? new Date(c.documentDate) : null;
                    
                    // Tariffs
                    for (const k of TARIF_KEYS) {
                        row[k] = c[k] || 0;
                    }
                    
                    // History letters
                    row['Letter I LOP'] = c.sp1LopNum === '-' ? '' : c.sp1LopNum;
                    row['Date Letter I LOP'] = c.date1Lop ? new Date(c.date1Lop) : null;
                    row['Letter I Consignee'] = c.sp1ConsNum === '-' ? '' : c.sp1ConsNum;
                    row['Date Letter I Consignee'] = c.date1Cons ? new Date(c.date1Cons) : null;
                    row['Letter II LOP'] = c.sp2LopNum === '-' ? '' : c.sp2LopNum;
                    row['Date Letter II LOP'] = c.date2Lop ? new Date(c.date2Lop) : null;
                    row['Letter II Consignee'] = c.sp2ConsNum === '-' ? '' : c.sp2ConsNum;
                    row['Date Letter II Consignee'] = c.date2Cons ? new Date(c.date2Cons) : null;
                    row['Letter III LOP'] = c.sp3LopNum === '-' ? '' : c.sp3LopNum;
                    row['Date Letter III LOP'] = c.date3Lop ? new Date(c.date3Lop) : null;
                    row['Letter III Consignee'] = c.sp3ConsNum === '-' ? '' : c.sp3ConsNum;
                    row['Date Letter III Consignee'] = c.date3Cons ? new Date(c.date3Cons) : null;

                    return row;
                })
            };

            // Compile Document Buffer using user's formatting algorithm
            const buffer = await generateDocx(group, null, letterNumber, docxDate);
            
            // Standard naming: SP_[Level]_[Pihak]_[RecipientName]_[Month].docx
            const safeName = letterData.recipientName.replace(/[^a-zA-Z0-9]/g, '_').substring(0, 30);
            const romawi = { 1:'I', 2:'II', 3:'III' }[group.level];
            const filename = `SP_${romawi}_${group.pihak}_${safeName}_${namaBulan(group.rows[0]['Month'])}.docx`;
            
            zip.file(filename, buffer);
        }

        // Generate zip buffer
        const zipBuffer = await zip.generateAsync({ type: 'nodebuffer' });

        res.setHeader('Content-Type', 'application/zip');
        res.setHeader('Content-Disposition', 'attachment; filename=Surat_Peringatan_TPS.zip');
        res.send(zipBuffer);

    } catch (err) {
        console.error('Error generating letters:', err);
        res.status(500).json({ success: false, message: 'Server error saat membuat surat: ' + err.message });
    }
});

// Root routes serving the client SPA
app.get('*', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// Start Server
app.listen(PORT, () => {
    console.log(`[OK] Server LongstayAutoMaker 2.0 aktif di http://localhost:${PORT}`);
});
