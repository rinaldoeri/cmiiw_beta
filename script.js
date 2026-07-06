/* =====================================================================
   1. ZIP READER (xlsx/xlsm = zip). Native DecompressionStream untuk
      inflate (deflate-raw) -> tidak butuh library eksternal apapun,
      sehingga file ini tetap 100% portable & bisa jalan offline.
   ===================================================================== */
function readZipEntries(buf){
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let eocd = -1;
  for(let i = buf.length - 22; i >= 0; i--){
    if(view.getUint32(i, true) === 0x06054b50){ eocd = i; break; }
  }
  if(eocd === -1) throw new Error('Bukan file zip (xlsx/xlsm) yang valid.');
  const cdOffset = view.getUint32(eocd + 16, true);
  const cdCount = view.getUint16(eocd + 10, true);
  let p = cdOffset;
  const entries = [];
  for(let i = 0; i < cdCount; i++){
    const sig = view.getUint32(p, true);
    if(sig !== 0x02014b50) throw new Error('Struktur zip tidak terbaca.');
    const method = view.getUint16(p + 10, true);
    const compSize = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const localHeaderOffset = view.getUint32(p + 42, true);
    const name = new TextDecoder('utf-8').decode(buf.slice(p + 46, p + 46 + nameLen));
    entries.push({ name, method, compSize, localHeaderOffset });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

async function extractEntry(buf, entry){
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const p = entry.localHeaderOffset;
  const nameLen = view.getUint16(p + 26, true);
  const extraLen = view.getUint16(p + 28, true);
  const dataStart = p + 30 + nameLen + extraLen;
  const compData = buf.slice(dataStart, dataStart + entry.compSize);
  if(entry.method === 0) return compData;
  if(entry.method === 8){
    const ds = new DecompressionStream('deflate-raw');
    const writer = ds.writable.getWriter();
    writer.write(compData);
    writer.close();
    const chunks = [];
    const reader = ds.readable.getReader();
    while(true){
      const { done, value } = await reader.read();
      if(done) break;
      chunks.push(value);
    }
    let total = 0; chunks.forEach(c => total += c.length);
    const out = new Uint8Array(total);
    let off = 0; chunks.forEach(c => { out.set(c, off); off += c.length; });
    return out;
  }
  throw new Error('Metode kompresi zip tidak didukung (' + entry.method + ').');
}

async function loadZipText(buf, entries, name){
  const map = {};
  entries.forEach(e => map[e.name] = e);
  if(!map[name]) return null;
  const bytes = await extractEntry(buf, map[name]);
  return new TextDecoder('utf-8').decode(bytes);
}

/* =====================================================================
   2. XLSX PARSING (pakai DOMParser bawaan browser)
   ===================================================================== */
function parseXml(text){
  return new DOMParser().parseFromString(text, 'application/xml');
}

function parseSharedStrings(doc){
  if(!doc) return [];
  const sis = doc.getElementsByTagName('si');
  const out = [];
  for(const si of sis) out.push(si.textContent);
  return out;
}

function getCellValue(cEl, sharedStrings){
  const t = cEl.getAttribute('t');
  if(t === 's'){
    const v = cEl.getElementsByTagName('v')[0];
    if(!v) return '';
    const idx = parseInt(v.textContent, 10);
    return sharedStrings[idx] !== undefined ? sharedStrings[idx] : '';
  }
  if(t === 'inlineStr'){
    const is = cEl.getElementsByTagName('is')[0];
    return is ? is.textContent : '';
  }
  if(t === 'b'){
    const v = cEl.getElementsByTagName('v')[0];
    return v && v.textContent === '1' ? 'TRUE' : 'FALSE';
  }
  const v = cEl.getElementsByTagName('v')[0];
  return v ? v.textContent : '';
}

function parseSheetToRows(doc, sharedStrings){
  const data = {};
  let lastRow = 0;
  const dim = doc.getElementsByTagName('dimension')[0];
  if(dim){
    const ref = dim.getAttribute('ref') || '';
    const m = ref.match(/:[A-Z]+(\d+)/);
    if(m) lastRow = parseInt(m[1], 10);
  }
  const rowEls = doc.getElementsByTagName('row');
  for(const rowEl of rowEls){
    const rNum = parseInt(rowEl.getAttribute('r'), 10);
    if(rNum > lastRow) lastRow = rNum;
    const rowData = {};
    const cellEls = rowEl.getElementsByTagName('c');
    for(const cEl of cellEls){
      const ref = cEl.getAttribute('r') || '';
      const m = ref.match(/^([A-Z]+)(\d+)$/);
      if(!m) continue;
      rowData[m[1]] = getCellValue(cEl, sharedStrings);
    }
    data[rNum] = rowData;
  }
  return { data, lastRow };
}

function cellStr(data, row, col){
  const r = data[row];
  if(!r) return '';
  const v = r[col];
  return (v === undefined || v === null) ? '' : String(v);
}

async function extractContractLines(arrayBuffer){
  const buf = new Uint8Array(arrayBuffer);
  const entries = readZipEntries(buf);

  const wbXmlText = await loadZipText(buf, entries, 'xl/workbook.xml');
  if(!wbXmlText) throw new Error('xl/workbook.xml tidak ditemukan di dalam file.');
  const wbDoc = parseXml(wbXmlText);
  const sheetEls = wbDoc.getElementsByTagName('sheet');
  let targetRid = null;
  for(const s of sheetEls){
    if(s.getAttribute('name') === 'Contract Lines'){
      targetRid = s.getAttribute('r:id');
      break;
    }
  }
  if(!targetRid) throw new Error('Sheet "Contract Lines" tidak ditemukan di dalam workbook.');

  const relsText = await loadZipText(buf, entries, 'xl/_rels/workbook.xml.rels');
  const relsDoc = parseXml(relsText);
  const relEls = relsDoc.getElementsByTagName('Relationship');
  let target = null;
  for(const r of relEls){
    if(r.getAttribute('Id') === targetRid){ target = r.getAttribute('Target'); break; }
  }
  if(!target) throw new Error('Relasi sheet "Contract Lines" tidak ditemukan.');
  const sheetPath = 'xl/' + target.replace(/^\/?xl\//, '').replace(/^\.?\//, '');

  const sstText = await loadZipText(buf, entries, 'xl/sharedStrings.xml');
  const sharedStrings = sstText ? parseSharedStrings(parseXml(sstText)) : [];

  const sheetText = await loadZipText(buf, entries, sheetPath);
  if(!sheetText) throw new Error('File sheet "Contract Lines" (' + sheetPath + ') tidak ditemukan.');
  const sheetDoc = parseXml(sheetText);

  return parseSheetToRows(sheetDoc, sharedStrings);
}

/* =====================================================================
   3. HELPER ANGKA & TANGGAL (mengikuti locale Indonesia: titik = pemisah
      ribuan, koma = desimal -- sesuai cara macro VBA aslinya membaca
      angka pada workbook ini)
   ===================================================================== */
function toNumberID(raw){
  if(raw === null || raw === undefined) return NaN;
  let s = String(raw).trim();
  if(s === '') return NaN;
  if(/^-?\d+$/.test(s)) return parseFloat(s);
  if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) return parseFloat(s.replace(/\./g,'').replace(',', '.'));
  if(/^-?\d+,\d+$/.test(s)) return parseFloat(s.replace(',', '.'));
  if(/^-?\d+\.\d+$/.test(s)) return parseFloat(s);
  return NaN;
}
function isNumericID(raw){ return !isNaN(toNumberID(raw)); }
function isZeroID(raw){ return toNumberID(raw) === 0; }

function parseDatePositional(s){
  if(!s || s.length !== 10) return null;
  const day = parseInt(s.substr(0,2), 10);
  const month = parseInt(s.substr(3,2), 10);
  const year = parseInt(s.substr(6,4), 10);
  if(isNaN(day) || isNaN(month) || isNaN(year)) return null;
  return year * 10000 + month * 100 + day;
}

/* =====================================================================
   4. VALIDATION ENGINE -- porting 1:1 dari Module1.bas (CMIIWmodule)
   ===================================================================== */
function runValidation(data, lastRow){
  const logs = [];
  const add = (kolom, type, msg, line) => logs.push({ kolom, line, type, msg });
  const cell = (row, col) => cellStr(data, row, col);
  const trim = (s) => s.trim();

  /* ---- VALIDASI GLOBAL ---- */
  // Point.1 - Validate_Sequence B & F
  for(let i = 2; i <= lastRow; i++){
    if(toNumberID(cell(i,'B')) !== i - 1) add('B','Error','Isian kolom B harus berurutan (1, 2, 3, dst)', i);
  }
  for(let i = 2; i <= lastRow; i++){
    if(toNumberID(cell(i,'F')) !== i - 1) add('F','Error','Isian kolom F harus berurutan (1, 2, 3, dst)', i);
  }

  // Point.23a - Validate_AI_Material
  {
    let isAllMaterial = true, isAllAJEmpty = true;
    for(let i = 2; i <= lastRow; i++){
      if(cell(i,'C') !== 'Material') isAllMaterial = false;
      if(trim(cell(i,'AJ')) !== '') isAllAJEmpty = false;
    }
    if(isAllMaterial && isAllAJEmpty){
      for(let i = 2; i <= lastRow; i++){
        if(toNumberID(cell(i,'AI')) !== i - 1) add('AI','Error','Isian pada kolom AI harus berurutan (1, 2, 3, dst)', i);
      }
    }
  }

  // Point.23b - Validate_AI_Service
  {
    let isAllService = true, isAllAJEmpty = true;
    for(let i = 2; i <= lastRow; i++){
      if(!cell(i,'C').includes('Service')) isAllService = false;
      if(trim(cell(i,'AJ')) !== '') isAllAJEmpty = false;
    }
    if(isAllService && isAllAJEmpty){
      let expected = 100010001;
      for(let i = 2; i <= lastRow; i++){
        if(toNumberID(cell(i,'AI')) !== expected) add('AI','Error','Isian pada kolom AI harus berurutan (100010001, 100020001, 100030001, dst)', i);
        expected += 10000;
      }
    }
  }

  // Point 3b - Validate_Service_E_Warning
  {
    let isAllService = true, isAllEEmpty = true, isAllAJFilled = true;
    for(let i = 2; i <= lastRow; i++){
      const valC = cell(i,'C').toLowerCase().trim();
      const valE = trim(cell(i,'E'));
      const valAJ = trim(cell(i,'AJ'));
      if(!valC.includes('service')) isAllService = false;
      if(valE !== '') isAllEEmpty = false;
      if(valAJ === '') isAllAJFilled = false;
    }
    if(isAllService && isAllEEmpty && isAllAJFilled){
      for(let i = 2; i <= lastRow; i++){
        add('E & AI','Warning','Pastikan Kolom E dan AI mengikuti PR SAP(Jika menggunakan Service Master atau Service Number, maka kolom E Tidak boleh Kosong)', i);
      }
    }
  }

  // Point.12 - Validate_AJ_Consistency
  {
    let hasEmpty = false, hasValue = false;
    for(let i = 2; i <= lastRow; i++){
      if(trim(cell(i,'AJ')) === '') hasEmpty = true; else hasValue = true;
    }
    if(hasEmpty && hasValue){
      for(let i = 2; i <= lastRow; i++){
        add('AJ','Error','Isian pada kolom AJ tidak boleh campur (ada PR dan tidak ada PR, harus ada PR semua atau harus tidak ada PR semua)', i);
      }
    }
  }

  /* ---- VALIDASI PER BARIS ---- */
  for(let i = 2; i <= lastRow; i++){
    const valC = trim(cell(i,'C'));

    // Point.13
    const valH = cell(i,'H');
    if(valH.length >= 1000 || valH.slice(-2) === '||'){
      add('H','Error','Isian kolom H untuk Item Text PO dan OA tidak boleh lebih dari 1000 karakter atau terdapat Double Piping/|| pada karakter terakhir', i);
    }

    // Point NEW - G max 40 karakter
    if(cell(i,'G').length >= 41){
      add('G','Error','Isian kolom G untuk Short Name tidak boleh lebih dari 40 karakter', i);
    }

    // Point.9a - AH tidak boleh ada tanda baca titik
    /* ---- if(cell(i,'AH').includes('.')){
      add('AH','Error','Isian pada kolom AH tidak boleh ada tanda baca titik', i);
    } ---- */

    // Point NEW - Jika A = "Create", maka I harus dikosongkan
    if(trim(cell(i,'A')) === 'Create' && trim(cell(i,'I')) !== ''){
      add('I','Error','Jika kolom A dipilih Create, maka kolom I harus dikosongkan', i);
    }

    // Point.8d
    if(!isNumericID(cell(i,'O')) || isZeroID(cell(i,'O'))){
      add('O','Error','Kolom O tidak boleh kosong atau 0', i);
    }
    // Point.8a
    if(isNumericID(cell(i,'O')) && toNumberID(cell(i,'O')) > 99999999999){
      add('O','Error','Kolom O tidak boleh lebih besar 99.999.999.999', i);
    }

    // Point.14 - kolom yang harus dikosongkan
    ['Q','R','S','T','U','V','W','X','Y','Z','AA','AE','AF','AG'].forEach(col => {
      if(trim(cell(i,col)) !== ''){
        add(col,'Error','Untuk kolom ' + col + ' tidak perlu diisi (dikosongkan saja)', i);
      }
    });

    // Point NEW - Mandatory checks
    if(trim(cell(i,'D')) === '') add('D','Error','Untuk kolom D Mandatory (harus diisi 100 / 160 / 180)', i);
    if(trim(cell(i,'B')) === '') add('B','Error','Untuk kolom B wajib diisi (Mandatory)', i);
    if(!['Fixed Service','Variable Service','Material'].includes(cell(i,'C'))){
      add('C','Error','Untuk kolom C Mandatory (biasanya terisi Fixed Service / Variable Service / Material)', i);
    }
    if(trim(cell(i,'F')) === '') add('F','Error','Untuk kolom F wajib diisi (Mandatory)', i);
    if(trim(cell(i,'G')) === '') add('G','Error','Untuk kolom G wajib diisi (Mandatory)', i);
    if(trim(cell(i,'H')) === '') add('H','Error','Untuk kolom H wajib diisi (Mandatory)', i);
    if(trim(cell(i,'K')) === '') add('K','Error','Untuk kolom K wajib diisi (Mandatory)', i);
    if(trim(cell(i,'N')) === '') add('N','Error','Untuk kolom N wajib diisi (Mandatory)', i);
    if(trim(cell(i,'P')) === '') add('P','Error','Untuk kolom P wajib diisi (Mandatory)', i);
    if(trim(cell(i,'AC')) === '') add('AC','Error','Untuk kolom AC wajib diisi (Mandatory)', i);
    if(trim(cell(i,'AD')) === '') add('AD','Error','Untuk kolom AD wajib diisi (Mandatory)', i);
    if(trim(cell(i,'AI')) === '') add('AI','Error','Untuk kolom AI wajib diisi (Mandatory)', i);

    // Point.10
    const valAI = cell(i,'AI');
    if(valAI.length > 0 && valAI.charAt(0) === '0'){
      add('AI','Error','Isian pada kolom AI tidak boleh ada angka 0 di depannya', i);
    }

    // Point.11
    if(cell(i,'AJ').includes('-')){
      add('AJ','Error','Isian pada kolom AJ tidak boleh ada 100- / 160- / 180-', i);
    }

    // Point NEW - spasi di kolom M
    const valM = cell(i,'M');
    if(trim(valM) !== '' && valM.includes(' ')){
      add('M','Error','Isian kolom M tidak boleh ada Spasi', i);
    }

    // ===== MATERIAL =====
    if(valC === 'Material'){
      const valE = cell(i,'E');
      const lenE = valE.length;
      const valD = cell(i,'D');

      // Point.5d
      if((lenE === 12 || lenE === 14) && trim(cell(i,'J')) === ''){
        add('J','Error','Pastikan Kolom J mengikuti Material Group yang ada di PR SAP (dapat berdiskusi dengan Tim Logistic Cataloguer SHU atau Regional terkait)', i);
      }
      // Point.5a
      if((valD === '100' || valD === '160') && lenE === 10 && trim(cell(i,'J')) === ''){
        add('J','Error','Isian kolom J  harus mengikuti Material Group di PR SAP (Rumusnya Digit Pertama dari Kolom E)', i);
      }
      // Point.5b
      if(valD === '180' && lenE === 10 && trim(cell(i,'J')) === ''){
        add('J','Error','Isian kolom J harus mengikuti Material Group di PR SAP (Rumusnya K0 + dua Digit Pertama dari Kolom E)', i);
      }
      // Point.3a
      if(trim(valE) === '' || isZeroID(valE)){
        add('E','Error','Isian kolom E tidak boleh kosong atau blank (harus mengikuti Kimap pada PR SAP)', i);
      }
      // Point.4a
      if(trim(cell(i,'M')) === '' || isZeroID(cell(i,'M'))){
        add('M','Error','Isian kolom M tidak boleh 0 atau blank (biasanya diisi angka 30)', i);
      }
      // Point.9c
      if(trim(cell(i,'AH')) === ''){
        add('AH','Error','Isian pada kolom AH tidak boleh kosong', i);
      }
    }

    // ===== SERVICE =====
    if(valC === 'Fixed Service' || valC === 'Variable Service'){
      // Point.5c
      if(trim(cell(i,'J')) === ''){
        add('J','Error','Isian kolom J harus mengikuti Material Group yang ada di PR SAP (Biasanya diisi dengan S99)', i);
      }
      if(trim(cell(i,'J')) !== 'S99' && trim(cell(i,'J')) !== ''){
        add('J','Warning','Pastikan kolom J mengikuti Material Group yang ada di PR SAP (Biasanya diisi dengan S99)', i);
      }
      // Point.4b
      if(trim(cell(i,'M')) === ''){
        add('M','Error','Isian pada kolom M tidak boleh kosong atau blank (biasanya diisi angka 0)', i);
      }
      // Point.9b
      if(trim(cell(i,'AH')) === '' || isZeroID(cell(i,'AH'))){
        add('AH','Error','Isian pada kolom AH tidak boleh 0 atau kosong', i);
      }
      // Point.2b
      if(cell(i,'AI').length !== 9){
        add('AI','Error','Isian pada kolom AI harus 9 Digit', i);
      }
    }

    // ===== ERROR/WARNING L =====
    const valD2 = cell(i,'D');
    // Point.6a
    if(valD2 === '100' || valD2 === '160'){
      if(cell(i,'L') === ''){
        add('L','Error','Kolom L tidak boleh kosong. Untuk SAP Client 100 atau 160, isian hanya mencakup V0 / SA / YA / YC', i);
      }
    }
    // Point.6b
    if(valD2 === '180'){
      if(cell(i,'L') === ''){
        add('L','Error','Kolom L tidak boleh kosong. Untuk SAP Client 180, isian hanya mencakup V0 / TB / TI / TH / YA', i);
      }
    }
    // Point.6a warning
    if(valD2 === '100' || valD2 === '160'){
      if(!['V0','SA','YA','YC'].includes(cell(i,'L')) && cell(i,'L') !== ''){
        add('L','Warning','Isian kolom L, untuk SAP Client 100 atau 160 hanya mencakup V0 / SA / YA / YC', i);
      }
    }
    // Point.6b warning
    if(valD2 === '180'){
      if(!['V0','TB','TI','TH','YA'].includes(cell(i,'L')) && cell(i,'L') !== ''){
        add('L','Warning','Isian kolom L, Untuk SAP Client 180 hanya mencakup V0 / TB / TI / TH / YA', i);
      }
    }

    // ===== CURRENCY =====
    if(isNumericID(cell(i,'O'))){
      const valO = toNumberID(cell(i,'O'));
      // Point.7a
      if(cell(i,'N') === 'IDR'){
        if(Math.abs(valO - Math.round(valO)) > 1e-9){
          add('O','Error','Isian pada kolom O tidak boleh Desimal', i);
        }
      }
      // Point.7b
      if(cell(i,'N') === 'USD'){
        const rounded = Math.round(valO * 100) / 100;
        if(Math.abs(valO - rounded) > 1e-9){
          add('O','Error','Jumlah digit desimal pada kolom O tidak boleh lebih dari 2 digit', i);
        }
      }
    }

    // Point.8b
    if(isNumericID(cell(i,'O')) && isNumericID(cell(i,'AH'))){
      if(toNumberID(cell(i,'O')) * toNumberID(cell(i,'AH')) > 99999999999){
        add('O dan AH','Error','Hasil perkalian antara Kolom O dengan AH tidak boleh lebih dari 99.999.999.999', i);
      }
    }

    // Point NEW - AI vs AJ tertukar
    if(trim(cell(i,'AJ')) !== ''){
      if(isNumericID(cell(i,'AI')) && isNumericID(cell(i,'AJ'))){
        if(toNumberID(cell(i,'AI')) > toNumberID(cell(i,'AJ'))){
          add('AI dan AJ','Error','Value kolom AI dan AJ tertukar', i);
        }
      }
    }

    // Point NEW - AC vs AD tertukar
    if(trim(cell(i,'AC')) !== '' && trim(cell(i,'AD')) !== ''){
      const dAC = parseDatePositional(cell(i,'AC'));
      const dAD = parseDatePositional(cell(i,'AD'));
      if(dAC !== null && dAD !== null && dAC > dAD){
        add('AC dan AD','Error','Value kolom AC dan AD tertukar', i);
      }
    }
  }

  // Point.25 - Validate_Column_C_Service_Order
  {
    let hasMaterial = false, hasService = false;
    for(let i = 2; i <= lastRow; i++){
      const v = cell(i,'C').toLowerCase().trim();
      if(v === 'material') hasMaterial = true;
      if(v === 'fixed service' || v === 'variable service') hasService = true;
    }
    if(hasMaterial && hasService){
      const v2 = cell(2,'C').toLowerCase().trim();
      if(!(v2 === 'fixed service' || v2 === 'variable service')){
        add('C','Error','Untuk OA ZKC3 (Material & Service), Line Pertama Kolom C harus diisi dengan isian Service', 2);
      }
    }
  }

  // Point NEW - Validate_Column_D
  {
    const distinct = new Set();
    for(let i = 2; i <= lastRow; i++){
      const v = trim(cell(i,'D'));
      if(v !== '') distinct.add(v);
    }
    if(distinct.size > 1){
      for(let i = 2; i <= lastRow; i++){
        if(trim(cell(i,'D')) !== ''){
          add('D','Error','Isian pada kolom D tidak boleh campur (harus 100 semua atau 160 semua atau 180 semua)', i);
        }
      }
    } else if(distinct.size === 1){
      const only = [...distinct][0];
      if(!['100','160','180'].includes(only)){
        for(let i = 2; i <= lastRow; i++){
          if(trim(cell(i,'D')) !== ''){
            add('D','Error','Isian pada kolom D tidak boleh campur (harus 100 semua atau 160 semua atau 180 semua)', i);
          }
        }
      }
    }
  }

  // Point 16 - Validate_B_to_J_Error (scan log yang sudah terkumpul)
  {
    const watched = new Set(['B','C','D','E','F','G','H','I','J']);
    const found = logs.some(l => l.type === 'Error' && watched.has(l.kolom));
    if(found){
      add('','Error','Untuk perubahan/fixing pada Kolom B sampai J, maka Isian Kolom A harus dipilih Delete terlebih dahulu > Upload sampai Success > Kemudian Kolom A dipilih Create kembali', '');
    }
  }

  // Sort ascending by Kolom (mengikuti Range.Sort Key1:=A2 pada macro asli)
  logs.sort((a, b) => {
    if(a.kolom === '' && b.kolom === '') return 0;
    if(a.kolom === '') return 1;
    if(b.kolom === '') return -1;
    return a.kolom < b.kolom ? -1 : (a.kolom > b.kolom ? 1 : 0);
  });

  return logs;
}

/* =====================================================================
   5. UI WIRING
   ===================================================================== */
const fileInput = document.getElementById('fileInput');
const chooseFileBtn = document.getElementById('chooseFileBtn');
const fileNameLabel = document.getElementById('fileNameLabel');
const validateBtn = document.getElementById('validateBtn');
const dropZone = document.getElementById('dropZone');
const statusBanner = document.getElementById('statusBanner');
const summaryCard = document.getElementById('summaryCard');
const clearFilterBtn = document.getElementById('clearFilterBtn');
clearFilterBtn.addEventListener('click', clearAllFilters);
const tableCard = document.getElementById('tableCard');
const resultBody = document.getElementById('resultBody');
const badgeTotal = document.getElementById('badgeTotal');
const badgeError = document.getElementById('badgeError');
const badgeWarning = document.getElementById('badgeWarning');

let currentFile = null;

function setFile(file){
  currentFile = file;
  fileNameLabel.textContent = file ? file.name : 'Belum ada file dipilih';
  validateBtn.disabled = !file;
  statusBanner.innerHTML = '';
  tableCard.hidden = true;
  closeFilterPanel();
  activeFilters = { kolom: null, line: null, type: null, msg: null };
  clearFilterBtn.disabled = true;
  if(file){
    badgeTotal.textContent = 'Total Checking Line : 0';
    badgeError.textContent = 'Error : 0';
    badgeWarning.textContent = 'Warning : 0';
    summaryCard.hidden = false;
  } else {
    summaryCard.hidden = true;
  }
}

fileInput.addEventListener('change', () => {
  setFile(fileInput.files[0] || null);
});

chooseFileBtn.addEventListener('click', () => {
  fileInput.click();
});

['dragenter','dragover'].forEach(evt => {
  dropZone.addEventListener(evt, e => {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
});
['dragleave','drop'].forEach(evt => {
  dropZone.addEventListener(evt, e => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
  });
});
dropZone.addEventListener('drop', e => {
  const file = e.dataTransfer.files[0];
  if(file){
    fileInput.files = e.dataTransfer.files;
    setFile(file);
  }
});

function showBanner(type, text){
  statusBanner.innerHTML = '<div class="status-banner ' + type + '">' + text + '</div>';
}

let currentLogs = [];
let activeFilters = { kolom: null, line: null, type: null, msg: null };
let activePanel = null;
let activeAnchorTh = null;

function closeFilterPanel(){
  if(activePanel){ activePanel.remove(); activePanel = null; activeAnchorTh = null; }
}

function repositionFilterPanel(){
  if(!activePanel || !activeAnchorTh) return;
  const rect = activeAnchorTh.getBoundingClientRect();
  activePanel.style.top = (rect.bottom + 4) + 'px';
  let left = rect.left;
  const maxLeft = document.documentElement.clientWidth - 270;
  if(left > maxLeft) left = Math.max(8, maxLeft);
  activePanel.style.left = left + 'px';
}
window.addEventListener('scroll', repositionFilterPanel, true);
window.addEventListener('resize', repositionFilterPanel);

function passesFilters(l, excludeKey){
  for(const key of Object.keys(activeFilters)){
    if(key === excludeKey) continue;
    const f = activeFilters[key];
    if(f && !f.has(String(l[key]))) return false;
  }
  return true;
}

function getUniqueValuesExcluding(colKey){
  return [...new Set(currentLogs.filter(l => passesFilters(l, colKey)).map(l => String(l[colKey])))]
    .sort((a,b) => a.localeCompare(b, undefined, { numeric:true }));
}

function getFilteredLogs(){
  return currentLogs.filter(l => passesFilters(l, null));
}

function updateCaretStates(){
  document.querySelectorAll('.caret-btn').forEach(btn => {
    btn.classList.toggle('filtered', !!activeFilters[btn.dataset.col]);
  });
  const anyActive = Object.values(activeFilters).some(f => !!f);
  clearFilterBtn.disabled = !anyActive;
}

function clearAllFilters(){
  activeFilters = { kolom: null, line: null, type: null, msg: null };
  updateCaretStates();
  renderTable();
}

function openFilterPanel(colKey, anchorTh){
  if(activePanel && activePanel.dataset.col === colKey){ closeFilterPanel(); return; }
  closeFilterPanel();

  const values = getUniqueValuesExcluding(colKey);
  const activeSet = activeFilters[colKey];

  const panel = document.createElement('div');
  panel.className = 'filter-panel';
  panel.dataset.col = colKey;

  let html = '<div class="filter-search"><input type="text" id="fp-search" placeholder="Cari..." autocomplete="off">' +
    '<span class="search-icon">&#128269;</span></div>' +
    '<label class="filter-row filter-all"><input type="checkbox" id="fp-all"><span>(Pilih Semua)</span></label>' +
    '<div class="filter-list">';
  values.forEach((v, idx) => {
    const checked = !activeSet || activeSet.has(v);
    const label = v === '' ? '(Kosong)' : v;
    html += '<label class="filter-row" data-label="' + escapeHtml(label.toLowerCase()) + '">' +
      '<input type="checkbox" class="fp-item" data-idx="' + idx + '"' + (checked ? ' checked' : '') + '>' +
      '<span>' + escapeHtml(label) + '</span></label>';
  });
  html += '</div><div class="filter-actions"><button class="btn btn-sm" id="fp-cancel" type="button">Batal</button>' +
    '<button class="btn btn-sm primary" id="fp-ok" type="button">OK</button></div>';
  panel.innerHTML = html;
  document.body.appendChild(panel);

  activePanel = panel;
  activeAnchorTh = anchorTh;
  repositionFilterPanel();

  const allCb = panel.querySelector('#fp-all');
  const itemCbs = [...panel.querySelectorAll('.fp-item')];
  const searchInput = panel.querySelector('#fp-search');

  function visibleCbs(){
    return itemCbs.filter(cb => cb.closest('.filter-row').style.display !== 'none');
  }
  function updateSelectAllState(){
    const vis = visibleCbs();
    const checkedCount = vis.filter(cb => cb.checked).length;
    allCb.checked = vis.length > 0 && checkedCount === vis.length;
    allCb.indeterminate = checkedCount > 0 && checkedCount < vis.length;
  }

  searchInput.addEventListener('input', () => {
    const term = searchInput.value.trim().toLowerCase();
    itemCbs.forEach(cb => {
      const row = cb.closest('.filter-row');
      row.style.display = row.dataset.label.includes(term) ? '' : 'none';
    });
    updateSelectAllState();
  });

  allCb.addEventListener('change', () => {
    visibleCbs().forEach(cb => cb.checked = allCb.checked);
    allCb.indeterminate = false;
  });
  itemCbs.forEach(cb => cb.addEventListener('change', updateSelectAllState));
  updateSelectAllState();
  searchInput.focus();

  panel.querySelector('#fp-cancel').addEventListener('click', () => closeFilterPanel());
  panel.querySelector('#fp-ok').addEventListener('click', () => {
    const checkedVals = itemCbs.filter(cb => cb.checked).map(cb => values[parseInt(cb.dataset.idx, 10)]);
    activeFilters[colKey] = (checkedVals.length === values.length) ? null : new Set(checkedVals);
    closeFilterPanel();
    updateCaretStates();
    renderTable();
  });
}

document.querySelectorAll('.caret-btn').forEach(btn => {
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    openFilterPanel(btn.dataset.col, btn.closest('th'));
  });
});

function renderTable(){
  const rows = getFilteredLogs();
  resultBody.innerHTML = '';
  if(rows.length === 0){
    resultBody.innerHTML = '<tr><td colspan="4" class="empty-state">Tidak ada baris yang cocok dengan filter saat ini.</td></tr>';
    return;
  }
  for(const l of rows){
    const tr = document.createElement('tr');
    tr.className = l.type === 'Error' ? 'row-error' : 'row-warning';
    tr.innerHTML =
      '<td class="col-kolom">' + escapeHtml(l.kolom) + '</td>' +
      '<td class="col-line">' + escapeHtml(String(l.line)) + '</td>' +
      '<td class="col-type">' + escapeHtml(l.type) + '</td>' +
      '<td>' + escapeHtml(l.msg) + '</td>';
    resultBody.appendChild(tr);
  }
}

/* =====================================================================
   6. MESSAGE BOX (mirip MsgBox pada macro asli, muncul setelah validasi)
   ===================================================================== */
const modalOverlay = document.getElementById('modalOverlay');
const modalIcon = document.getElementById('modalIcon');
const modalMessage = document.getElementById('modalMessage');
const modalOkBtn = document.getElementById('modalOkBtn');

const MODAL_ICONS = {
  error: '<svg width="56" height="56" viewBox="0 0 24 24"><circle cx="12" cy="12" r="11" fill="#e54848"/>' +
    '<path d="M8 8L16 16M16 8L8 16" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/></svg>',
  warning: '<svg width="56" height="56" viewBox="0 0 24 24"><path d="M12 2.3L22.8 21H1.2L12 2.3Z" fill="#f5b400"/>' +
    '<rect x="11" y="9" width="2" height="6.2" rx="1" fill="#3a2c00"/>' +
    '<rect x="11" y="16.6" width="2" height="2" rx="1" fill="#3a2c00"/></svg>',
  success: '<svg width="56" height="56" viewBox="0 0 24 24"><circle cx="12" cy="12" r="11" fill="#4caf50"/>' +
    '<path d="M7 12.5L10.5 16L17 8.5" stroke="#fff" stroke-width="2.3" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>'
};

function showMessageBox(type, message){
  modalIcon.innerHTML = MODAL_ICONS[type];
  modalMessage.textContent = message;
  modalOverlay.hidden = false;
  modalOkBtn.focus();
}
function closeMessageBox(){ modalOverlay.hidden = true; }
modalOkBtn.addEventListener('click', closeMessageBox);
modalOverlay.addEventListener('click', (e) => { if(e.target === modalOverlay) closeMessageBox(); });
document.addEventListener('keydown', (e) => { if(e.key === 'Escape' && !modalOverlay.hidden) closeMessageBox(); });

function renderResults(logs){
  currentLogs = logs;
  activeFilters = { kolom: null, line: null, type: null, msg: null };
  closeFilterPanel();

  const errorCount = logs.filter(l => l.type === 'Error').length;
  const warningCount = logs.filter(l => l.type === 'Warning').length;

  badgeTotal.textContent = 'Total Checking Line : ' + logs.length;
  badgeError.textContent = 'Error : ' + errorCount;
  badgeWarning.textContent = 'Warning : ' + warningCount;
  summaryCard.hidden = false;

  if(logs.length === 0){
    tableCard.hidden = true;
    updateCaretStates();
    showBanner('ok', 'Checking Contract Line selesai tanpa issue.');
    showMessageBox('success', 'Proses Checking telah selesai. Silahkan coba upload Data anda ke Smart by GEP');
    return;
  }
  tableCard.hidden = false;
  updateCaretStates();
  renderTable();

  if(errorCount > 0){
    showBanner('error', 'Terdapat Issue pada data Contract Line anda. Silahkan check Issue Logs di bawah !!!');
    showMessageBox('error', 'Proses Checking telah selesai. dan terdapat Error yang harus di Fixing !!!');
  } else {
    showBanner('warn', 'Terdapat Catatan pada data Contract Line anda. Mohon pastikan kembali isian Contract Line anda sebelum upload ke Smart by GEP !!!');
    showMessageBox('warning', 'Proses Checking telah selesai. Mohon pastikan kembali jika Data anda sudah benar !');
  }
}

function escapeHtml(s){
  const div = document.createElement('div');
  div.textContent = s;
  return div.innerHTML;
}

validateBtn.addEventListener('click', async () => {
  if(!currentFile) return;
  closeFilterPanel();
  validateBtn.disabled = true;
  validateBtn.textContent = 'Memproses...';
  statusBanner.innerHTML = '';
  summaryCard.hidden = true;
  tableCard.hidden = true;
  try{
    const arrayBuffer = await currentFile.arrayBuffer();
    const { data, lastRow } = await extractContractLines(arrayBuffer);
    if(lastRow < 2){
      showBanner('error', 'Sheet "Contract Lines" tidak memiliki data untuk dicek.');
    } else {
      const logs = runValidation(data, lastRow);
      renderResults(logs);
    }
  } catch(err){
    showBanner('error', 'Gagal memproses file: ' + err.message);
    console.error(err);
  } finally {
    validateBtn.disabled = false;
    validateBtn.textContent = 'Validate';
  }
});