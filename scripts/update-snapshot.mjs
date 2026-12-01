import fs from 'node:fs';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import XLSX from 'xlsx';

const TX_FIELDS = ['vendor','voucher','dateStr','invoice','desc','currency','amtNative','amtEgp'];
const KDF_ITER = 600000;
const DRIVE_FILE_ID = process.env.DRIVE_FILE_ID || '1lelsMfa8Ne39NP1-dhXkT_wTYQnfhXX0';
const SNAPSHOT_FILE_ID = process.env.SNAPSHOT_FILE_ID || '';
const SNAPSHOT_PASSWORD = process.env.SNAPSHOT_PASSWORD || '';
const ACCESS_TOKEN = process.env.GOOGLE_ACCESS_TOKEN || '';
const FORCE = process.env.FORCE_UPDATE === 'true';

function normHeader(h){ return (h===null||h===undefined) ? '' : String(h).trim().toLowerCase(); }
function findHeaderIndex(headers, exactCandidates, containsCandidates, excludeCandidates){
  excludeCandidates = excludeCandidates || [];
  for(let i=0;i<headers.length;i++){
    const h = normHeader(headers[i]);
    if(exactCandidates.some(c=>h===c)) return i;
  }
  for(let i=0;i<headers.length;i++){
    const h = normHeader(headers[i]);
    if(!h) continue;
    if(excludeCandidates.some(x=>h.includes(x))) continue;
    if(containsCandidates.some(c=>h.includes(c))) return i;
  }
  return -1;
}
function excelSerialToDate(v){
  if(v instanceof Date) return v;
  if(typeof v === 'number'){
    const utc = Math.round((v - 25569) * 86400 * 1000);
    return new Date(utc);
  }
  if(typeof v === 'string' && v.trim()){
    const d = new Date(v);
    if(!isNaN(d.getTime())) return d;
  }
  return null;
}
function isoDate(d){
  if(!d) return null;
  const y=d.getUTCFullYear(), m=String(d.getUTCMonth()+1).padStart(2,'0'), day=String(d.getUTCDate()).padStart(2,'0');
  return `${y}-${m}-${day}`;
}
function parseSheet1(workbook){
  let sheetName = workbook.SheetNames.find(n=>normHeader(n)==='sheet1' || n.trim()==='حركات الموردين');
  if(!sheetName) sheetName = workbook.SheetNames.find(n=>{
    const a = XLSX.utils.sheet_to_json(workbook.Sheets[n], {header:1, raw:true, defval:null}).slice(0,10);
    return a.some(r=>(r||[]).some(c=>normHeader(c).includes('vendor account')));
  });
  if(!sheetName) sheetName = workbook.SheetNames[0];
  const ws = workbook.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, {header:1, raw:true, defval:null});
  if(!aoa.length) throw new Error('Sheet is empty');
  let headerRowIdx = -1;
  for(let i=0;i<Math.min(aoa.length,10);i++){
    const row = aoa[i].map(normHeader);
    if(row.some(c=>c.includes('vendor'))){ headerRowIdx = i; break; }
  }
  if(headerRowIdx===-1) headerRowIdx = 0;
  const headers = aoa[headerRowIdx];
  const colVendor = findHeaderIndex(headers, ['vendor account','vendor code'], ['vendor']);
  const colVoucher = findHeaderIndex(headers, ['voucher'], ['voucher']);
  const colDate = findHeaderIndex(headers, ['date'], ['date']);
  const colInvoice = findHeaderIndex(headers, ['invoice'], ['invoice']);
  const colDesc = findHeaderIndex(headers, ['description'], ['description']);
  const colAmtNative = findHeaderIndex(headers, ['amount in transaction currency'], ['transaction currency']);
  const colCurrency = findHeaderIndex(headers, ['currency'], ['currency'], ['transaction currency','reporting currency']);
  const colAmtEgp = findHeaderIndex(headers, ['amount'], ['amount'], ['transaction currency','reporting currency','balance']);
  const colVName = findHeaderIndex(headers, ['اسم المورد','vendor name'], ['اسم المورد']);
  if(colVendor===-1) throw new Error('Vendor account column not found');
  if(colAmtNative===-1) throw new Error('Amount in transaction currency column not found');
  if(colAmtEgp===-1) throw new Error('Amount column not found');
  if(colCurrency===-1) throw new Error('Currency column not found');
  const rows = [];
  for(let i=headerRowIdx+1;i<aoa.length;i++){
    const r = aoa[i];
    if(!r || r.every(v=>v===null||v==='')) continue;
    const vendor = r[colVendor];
    if(!vendor) continue;
    const dateRaw = colDate>=0 ? r[colDate] : null;
    const dateObj = excelSerialToDate(dateRaw);
    const amtNative = Number(colAmtNative>=0 ? r[colAmtNative] : 0) || 0;
    const amtEgp = Number(colAmtEgp>=0 ? r[colAmtEgp] : 0) || 0;
    rows.push({
      vendor: String(vendor).trim(),
      voucher: colVoucher>=0 ? (r[colVoucher]!==null? String(r[colVoucher]).trim():'') : '',
      dateStr: isoDate(dateObj),
      invoice: colInvoice>=0 && r[colInvoice]!==null ? String(r[colInvoice]).trim() : '',
      desc: colDesc>=0 && r[colDesc]!==null ? String(r[colDesc]).trim() : '',
      currency: colCurrency>=0 && r[colCurrency]!==null ? String(r[colCurrency]).trim().toUpperCase() : '',
      amtNative, amtEgp,
      vname: colVName>=0 && r[colVName]!=null ? String(r[colVName]).trim() : ''
    });
  }
  return rows;
}
function parseVendorList(workbook){
  const hasCodeHeader = n=>{
    const h = (XLSX.utils.sheet_to_json(workbook.Sheets[n], {header:1, raw:true, defval:null})[0]||[]).map(normHeader);
    return h.some(c=>c==='رقم المورد' || c==='كود المورد' || c==='vendor code');
  };
  const sheetName = workbook.SheetNames.find(n=>n.trim()==='أرقام وأسماء الموردين')
    || workbook.SheetNames.find(n=>normHeader(n)==='sheet2')
    || workbook.SheetNames.find(hasCodeHeader);
  if(!sheetName) return {};
  const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {header:1, raw:true, defval:null});
  if(!aoa.length) return {};
  const headers = aoa[0].map(normHeader);
  const find = (...keys)=>headers.findIndex(h=>keys.some(k=>h===k || h.includes(k)));
  let colCode = find('رقم المورد','كود المورد','code','vendor account');
  let colName = find('اسم المورد','name');
  const colGroup = find('مجموعة المورد','group');
  const colStop = find('حالة الإيقاف','on hold','blocked');
  if(colCode===-1) colCode = 0;
  if(colName===-1) colName = 1;
  const out = {};
  for(let i=1;i<aoa.length;i++){
    const r = aoa[i];
    if(!r || !r[colCode]) continue;
    const stop = colStop>=0 && r[colStop]!=null ? String(r[colStop]).trim() : '';
    out[String(r[colCode]).trim()] = {
      name: r[colName] ? String(r[colName]).trim() : '',
      group: colGroup>=0 && r[colGroup] ? String(r[colGroup]).trim() : '',
      suspended: !!stop && !/^(no|لا|false|0)$/i.test(stop),
    };
  }
  return out;
}
function parseSourceUpdated(workbook){
  const n = workbook.SheetNames.find(x=>x.trim()==='آخر تحديث');
  if(!n) return null;
  const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[n], {header:1, raw:false, defval:null});
  for(const r of aoa){ for(const c of (r||[])){ if(c && String(c).trim()!=='آخر تحديث') return String(c).trim(); } }
  return null;
}
function buildPayload(buffer, preserved, meta){
  const wb = XLSX.read(buffer, {type:'buffer', cellDates:true});
  const rows = parseSheet1(wb);
  if(!rows.length) throw new Error('No valid transaction rows found');
  const list = parseVendorList(wb);
  const rowNames = {};
  rows.forEach(r=>{ if(r.vname && !rowNames[r.vendor]) rowNames[r.vendor] = r.vname; delete r.vname; });
  const vendorMeta = JSON.parse(JSON.stringify((preserved && preserved.vendorMeta) || {}));
  const codes = Array.from(new Set(rows.map(r=>r.vendor)));
  Array.from(new Set(codes.concat(Object.keys(list)))).forEach(code=>{
    const m = vendorMeta[code] = vendorMeta[code] || {name:'', currencyOverride:''};
    const nm = (list[code] && list[code].name) || rowNames[code] || '';
    if(nm && !m.nameManual && m.name!==nm){ m.name = nm; }
    if(list[code]){ m.group = list[code].group || ''; m.suspended = !!list[code].suspended; }
  });
  const lastImport = { at: new Date().toISOString(), fileName: meta.fileName, rowCount: rows.length, vendorCount: codes.length,
    sourceUpdated: parseSourceUpdated(wb), source: 'drive', driveFileId: meta.driveFileId, driveStamp: meta.driveStamp };
  return { tx: rows.map(r=>TX_FIELDS.map(f=>r[f]===undefined?null:r[f])), vendorMeta,
    simulatedEntries: (preserved && preserved.simulatedEntries) || {}, lastImport };
}
function deriveKey(password, salt, iter){
  return crypto.pbkdf2Sync(password, salt, iter, 32, 'sha256');
}
function encryptPayload(payload, key, saltB64){
  const salt = saltB64 ? Buffer.from(saltB64, 'base64') : crypto.randomBytes(16);
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const plain = Buffer.from(JSON.stringify(payload), 'utf8');
  const gz = zlib.gzipSync(plain, {level:9});
  const compressed = gz.length < plain.length;
  const ct = Buffer.concat([cipher.update(compressed ? gz : plain), cipher.final(), cipher.getAuthTag()]);
  return { version:2, emergencyWiped:false, updatedAt:new Date().toISOString(), updatedBy:'github-actions',
    enc:{alg:'AES-GCM-256', kdf:'PBKDF2-SHA256', iter:KDF_ITER, salt:salt.toString('base64'), iv:iv.toString('base64'), ...(compressed ? {compression:'gzip'} : {})},
    ct: ct.toString('base64') };
}
function decryptWrapper(wrapper, key){
  if(!wrapper || !wrapper.ct) return null;
  const iv = Buffer.from(wrapper.enc.iv, 'base64');
  const data = Buffer.from(wrapper.ct, 'base64');
  const tag = data.subarray(data.length-16);
  const ct = data.subarray(0, data.length-16);
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv);
  decipher.setAuthTag(tag);
  const plain = Buffer.concat([decipher.update(ct), decipher.final()]);
  const gz = (wrapper.enc && wrapper.enc.compression === 'gzip') || (plain.length > 2 && plain[0] === 0x1f && plain[1] === 0x8b);
  return JSON.parse((gz ? zlib.gunzipSync(plain) : plain).toString('utf8'));
}
async function driveFetch(path, opts={}){
  const res = await fetch('https://www.googleapis.com'+path, {...opts, headers:{...(opts.headers||{}), Authorization:'Bearer '+ACCESS_TOKEN}});
  if(!res.ok){ let msg='HTTP '+res.status; try{ const j=await res.json(); msg=(j.error&&j.error.message)||msg; }catch(_){} throw new Error(msg); }
  return res;
}
async function main(){
  if(process.env.LOCAL_XLSX){
    const buffer = fs.readFileSync(process.env.LOCAL_XLSX);
    const payload = buildPayload(buffer, {}, {fileName:'local-test.xlsx', driveFileId:DRIVE_FILE_ID, driveStamp:'local'});
    const testKey = deriveKey(SNAPSHOT_PASSWORD || 'local-test-password', crypto.randomBytes(16), KDF_ITER);
    const wrapper = encryptPayload(payload, testKey, null);
    const roundTrip = decryptWrapper(wrapper, testKey);
    console.log(JSON.stringify({rows: payload.lastImport.rowCount, vendors: payload.lastImport.vendorCount, roundTripRows: roundTrip.tx.length}));
    return;
  }
  if(!ACCESS_TOKEN) throw new Error('GOOGLE_ACCESS_TOKEN is missing');
  if(!SNAPSHOT_FILE_ID) throw new Error('SNAPSHOT_FILE_ID is missing');
  const snapRes = await driveFetch('/drive/v3/files/'+encodeURIComponent(SNAPSHOT_FILE_ID)+'?alt=media');
  const current = await snapRes.json();
  if(current.emergencyWiped && !FORCE){ console.log('Emergency wipe is active; skipping automatic update.'); return; }
  let key, saltB64;
  if(SNAPSHOT_PASSWORD){
    saltB64 = (current.enc && current.enc.salt) || crypto.randomBytes(16).toString('base64');
    key = deriveKey(SNAPSHOT_PASSWORD, Buffer.from(saltB64, 'base64'), (current.enc && current.enc.iter) || KDF_ITER);
  } else {
    const q = encodeURIComponent("name='vendor-statements-updater-key.json' and trashed=false");
    const listRes = await driveFetch('/drive/v3/files?q='+q+'&fields=files(id,name,modifiedTime)&orderBy=modifiedTime desc&pageSize=5&spaces=drive');
    const list = await listRes.json();
    if(!list.files || !list.files.length) throw new Error('Updater key file is missing; publish the encrypted snapshot once from the dashboard');
    const keyRes = await driveFetch('/drive/v3/files/'+encodeURIComponent(list.files[0].id)+'?alt=media');
    const keyFile = await keyRes.json();
    key = Buffer.from(keyFile.key || '', 'base64');
    saltB64 = keyFile.salt || (current.enc && current.enc.salt);
    if(key.length !== 32 || !saltB64) throw new Error('Updater key file is invalid');
  }
  let preserved = null;
  if(current.ct){ preserved = decryptWrapper(current, key); }
  else if(current.simulatedEntries || current.vendorMeta){ preserved = { vendorMeta: current.vendorMeta || {}, simulatedEntries: current.simulatedEntries || {}, lastImport: current.lastImport || null }; }
  const metaRes = await driveFetch('/drive/v3/files/'+encodeURIComponent(DRIVE_FILE_ID)+'?fields=id,name,mimeType,modifiedTime,createdTime,trashed');
  const meta = await metaRes.json();
  if(meta.trashed) throw new Error('Source sheet is trashed');
  const stamp = meta.id+'|'+(meta.modifiedTime||'');
  const sourceChanged = !(preserved && preserved.lastImport && preserved.lastImport.driveStamp===stamp);
  if(!sourceChanged) console.log('Source sheet unchanged; refreshing actual update date.');
  const native = /google-apps\.spreadsheet/.test(meta.mimeType||'');
  const dlRes = await driveFetch(native ? '/drive/v3/files/'+encodeURIComponent(meta.id)+'/export?mimeType='+encodeURIComponent('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') : '/drive/v3/files/'+encodeURIComponent(meta.id)+'?alt=media');
  const buffer = Buffer.from(await dlRes.arrayBuffer());
  const payload = buildPayload(buffer, preserved, {fileName: meta.name || 'حركات الموردين', driveFileId: meta.id, driveStamp: stamp});
  const wrapper = encryptPayload(payload, key, saltB64);
  await driveFetch('/upload/drive/v3/files/'+encodeURIComponent(SNAPSHOT_FILE_ID)+'?uploadType=media', {method:'PATCH', headers:{'Content-Type':'application/json'}, body: JSON.stringify(wrapper)});
  console.log(JSON.stringify({updated:true, sourceChanged, rows: payload.lastImport.rowCount, vendors: payload.lastImport.vendorCount, sourceUpdated: payload.lastImport.sourceUpdated, simVendors: Object.keys(payload.simulatedEntries||{}).length}));
}
main().catch(err=>{ console.error(err.message || err); process.exit(1); });
