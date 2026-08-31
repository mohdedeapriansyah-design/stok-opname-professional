/* Reconcile Stock Pro V11.3
   FIX: match SO productOdooCode (e.g. 04726) against template KODE ITEM (4726),
   then patch ONLY the existing HASIL SO cell in the original XLSX XML.
*/
importScripts("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js","https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js");

const norm=v=>String(v??"").trim().toLowerCase().replace(/[\s_\-./()]+/g,"");
const key=v=>{if(v===null||v===undefined||v==="")return"";let s=String(v).trim().replace(/,/g,"").replace(/\s/g,"");if(/^\d+(?:\.0+)?$/.test(s)){s=s.replace(/\.0+$/,'');return s.replace(/^0+/,'')||'0';}return s.toLowerCase();};
const num=v=>{if(v===null||v===undefined||v==='')return null;const n=Number(String(v).replace(/,/g,'').trim());return Number.isFinite(n)?n:null;};
const qtyHeaders=["qtyFix","qty","quantity","qtySO","qtyOpname","hasilSO","stockQty","countQty"];
const odooHeaders=["productOdooCode","productodooCode","odooCode"];
const sapHeaders=["productSapCode","productsapcode","sapCode"];
const itemHeaders=["KODE ITEM","kodeItem","kodeBarang","itemCode","sku","productCode"];
const nameHeaders=["productName","namaProduk","description","namaBarang"];
const hasilHeaders=["HASIL SO","HASIL_STOK_OPNAME","HASILSO"];
function find(rows,headers){const w=new Set(headers.map(norm));for(let r=0;r<Math.min(rows.length,40);r++){for(let c=0;c<(rows[r]||[]).length;c++){if(w.has(norm(rows[r][c])))return{r,c};}}return null;}
function actualRange(ws){const ref=ws["!ref"]||"A1";const base=XLSX.utils.decode_range(ref);let er=base.e.r,ec=base.e.c;for(const k of Object.keys(ws)){if(k[0]==='!')continue;const m=/^([A-Z]+)(\d+)$/.exec(k);if(!m)continue;const cell=ws[k];if(cell&&(cell.v!==undefined||cell.f!==undefined)){er=Math.max(er,+m[2]-1);ec=Math.max(ec,XLSX.utils.decode_col(m[1]));}}return{ s:base.s,e:{r:er,c:ec} };}
function rows(ws){return XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:true,range:actualRange(ws)});}
function indexTemplate(wb){
  const out=[];
  for(const sn of wb.SheetNames){
    const rs=rows(wb.Sheets[sn]); if(!rs.length)continue;
    const item=find(rs,itemHeaders), hasil=find(rs,hasilHeaders); if(!item||!hasil||item.r!==hasil.r)continue;
    const odoo=find(rs,odooHeaders),sap=find(rs,sapHeaders),name=find(rs,nameHeaders);
    const idx={sheetName:sn,headerRow:item.r,itemCol:item.c,odooCol:odoo?.c??-1,sapCol:sap?.c??-1,nameCol:name?.c??-1,targetCol:hasil.c,map:new Map(),rows:rs};
    for(let r=item.r+1;r<rs.length;r++){
      const row=rs[r]||[];
      const k=key(row[item.c]); if(k&&!idx.map.has(k))idx.map.set(k,r);
      if(odoo){const ko=key(row[odoo.c]);if(ko&&!idx.map.has(ko))idx.map.set(ko,r);}
      if(sap){const ks=key(row[sap.c]);if(ks&&!idx.map.has(ks))idx.map.set(ks,r);}
    }
    out.push(idx);
  }
  return out;
}
function parseSO(wb){
  const out=[];
  for(const sn of wb.SheetNames){const rs=rows(wb.Sheets[sn]);if(!rs.length)continue;const q=find(rs,qtyHeaders),o=find(rs,odooHeaders),s=find(rs,sapHeaders),i=find(rs,itemHeaders),n=find(rs,nameHeaders);if(!q)continue;const hr=Math.max(q.r,o?.r??0,s?.r??0,i?.r??0);for(let r=hr+1;r<rs.length;r++){const row=rs[r]||[],qty=num(row[q.c]);if(qty===null)continue;const x={odoo:o?row[o.c]:"",sap:s?row[s.c]:"",item:i?row[i.c]:"",name:n?row[n.c]:"",qty,source:sn};if(key(x.odoo)||key(x.sap)||key(x.item))out.push(x);}}
  return out;
}
function candidate(x,indexes){
  // PRIMARY: Odoo code -> template KODE ITEM. This is the format used by the supplied files.
  const keys=[key(x.odoo),key(x.item),key(x.sap)];
  for(const k of keys){if(!k)continue;for(const idx of indexes){if(idx.map.has(k))return{idx,row:idx.map.get(k),match:k};}}
  // SAP 4000004726 -> 4726 fallback
  const s=key(x.sap);if(/^\d{5,}$/.test(s)){const suffix=key(s.slice(-6));for(const idx of indexes)if(idx.map.has(suffix))return{idx,row:idx.map.get(suffix),match:suffix};}
  // Last fallback: normalized product name within the same likely brand sheet.
  const nn=norm(x.name);if(nn){for(const idx of indexes){const c=idx.nameCol; if(c<0)continue;for(let r=idx.headerRow+1;r<idx.rows.length;r++){if(norm(idx.rows[r]?.[c])===nn)return{idx,row:r,match:"name"};}}}
  return null;
}
function xmlEscape(v){return String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');}
function xmlUnescape(v){return String(v||'').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&amp;/g,'&');}
function sheetPaths(wbXml,relXml){const rels={};for(const m of relXml.matchAll(/<Relationship\b([^>]+?)\/?>(?:<\/Relationship>)?/g)){const a=m[1],id=(a.match(/\bId="([^"]+)"/)||[])[1],t=(a.match(/\bTarget="([^"]+)"/)||[])[1];if(id&&t)rels[id]=t;}const map={};for(const m of wbXml.matchAll(/<sheet\b([^>]+)>/g)){const a=m[1],name=xmlUnescape((a.match(/\bname="([^"]*)"/)||[])[1]||''),rid=(a.match(/\br:id="([^"]*)"/)||[])[1];if(name&&rid&&rels[rid]){let t=rels[rid].replace(/^\//,'');if(t.startsWith('../'))t='xl/'+t.slice(3);else if(!t.startsWith('xl/'))t='xl/'+t;map[name]=t;}}return map;}
function patchCell(xml,ref,value){
  const rn=Number(ref.match(/\d+$/)[0]);
  const rowRe=new RegExp(`(<row\\b[^>]*\\br=[\"']${rn}[\"'][^>]*>)([\\s\\S]*?)(</row>)`);
  const rm=xml.match(rowRe);if(!rm)throw Error('Baris '+rn+' tidak ditemukan saat menulis '+ref+'.');
  let body=rm[2];
  const cellRe=new RegExp(`<c\\b([^>]*\\br=[\"']${ref}[\"'][^>]*)>([\\s\\S]*?)</c>`);
  const selfRe=new RegExp(`<c\\b([^>]*\\br=[\"']${ref}[\"'][^>]*)\\s*/>`);
  const make=(attrs)=>'<c'+attrs.replace(/\s+t=["\'][^"\']*["\']/gi,'')+' t="n"><v>'+value+'</v></c>';
  if(cellRe.test(body))body=body.replace(cellRe,(m,a)=>make(a));
  else if(selfRe.test(body))body=body.replace(selfRe,(m,a)=>make(a));
  else body+='<c r="'+ref+'" t="n"><v>'+value+'</v></c>';
  return xml.replace(rowRe,rm[1]+body+rm[3]);
}
async function patchTemplate(buf, writes){
  const zip=await JSZip.loadAsync(buf);const wb=await zip.file('xl/workbook.xml').async('string');const rel=await zip.file('xl/_rels/workbook.xml.rels').async('string');const paths=sheetPaths(wb,rel);const grouped=new Map();for(const w of writes){if(!grouped.has(w.idx.sheetName))grouped.set(w.idx.sheetName,[]);grouped.get(w.idx.sheetName).push(w);}
  let patched=0;
  for(const [sn,arr] of grouped){const path=paths[sn];if(!path||!zip.file(path))throw Error('Sheet '+sn+' tidak ditemukan dalam template.');let xml=await zip.file(path).async('string');for(const w of arr){const ref=XLSX.utils.encode_cell({c:w.idx.targetCol,r:w.row});xml=patchCell(xml,ref,w.qty);patched++;}zip.file(path,xml);}
  if(patched!==writes.length)throw Error('Validasi penulisan gagal: '+patched+' dari '+writes.length+' sel.');
  // Verify every intended value is physically present in XML before returning the file.
  for(const w of writes){const path=paths[w.idx.sheetName],xml=await zip.file(path).async('string'),ref=XLSX.utils.encode_cell({c:w.idx.targetCol,r:w.row});const re=new RegExp(`<c\\b[^>]*\\br=[\"']${ref}[\"'][^>]*>[\\s\\S]*?<v>${String(w.qty).replace('.', '\\.')}</v>[\\s\\S]*?</c>`);if(!re.test(xml))throw Error('Validasi gagal: nilai '+w.qty+' tidak ditemukan pada '+w.idx.sheetName+'!'+ref+'.');}
  return await zip.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}});
}
function postProgress(value,text){postMessage({type:'progress',value,text});}
onmessage=async e=>{try{if(e.data.type!=='process')return;postProgress(3,'Membaca Template Komper...');const twb=XLSX.read(e.data.templateBuffer,{type:'array',cellFormula:true,cellStyles:false,cellNF:true});const indexes=indexTemplate(twb);if(!indexes.length)throw Error('Template tidak memiliki pasangan header KODE ITEM + HASIL SO.');postProgress(18,'Template terkunci · '+indexes.length+' sheet produk.');const all=[];for(let j=0;j<e.data.soBuffers.length;j++){postProgress(18+Math.round(j/e.data.soBuffers.length*32),'Membaca file SO '+(j+1)+'/'+e.data.soBuffers.length+'...');const wb=XLSX.read(e.data.soBuffers[j],{type:'array',cellFormula:false,cellStyles:false,cellNF:false});all.push(...parseSO(wb));}if(!all.length)throw Error('Tidak menemukan baris SO dengan qtyFix/Qty.');const agg=new Map(),missing=[];for(const x of all){const c=candidate(x,indexes);if(!c){missing.push(x);continue;}const k=c.idx.sheetName+'!'+c.row;const old=agg.get(k);if(old)old.qty+=x.qty;else agg.set(k,{idx:c.idx,row:c.row,qty:x.qty,first:x});}postProgress(64,'Memvalidasi '+agg.size.toLocaleString('id-ID')+' item yang cocok...');const writes=[...agg.values()];if(!writes.length)throw Error('0 SKU cocok. Proses dibatalkan agar template tidak menghasilkan file kosong.');const resultRows=writes.map(w=>({sheet:w.idx.sheetName,item:w.idx.rows[w.row]?.[w.idx.itemCol]??'',name:w.first.name||w.idx.rows[w.row]?.[w.idx.nameCol]||'',odoo:w.first.odoo,sap:w.first.sap,qty:w.qty,status:'Cocok'}));postProgress(78,'Menulis HASIL SO langsung ke salinan template...');const resultBytes=await patchTemplate(e.data.templateBuffer,writes);const summary={total:all.length,matched:all.length-missing.length,missing:missing.length,matchedCells:writes.length,qtyWritten:writes.reduce((a,x)=>a+x.qty,0),sheets:indexes.length,templateCellsPatched:writes.length};postProgress(100,'Selesai · '+writes.length.toLocaleString('id-ID')+' sel HASIL SO benar-benar ditulis.');const rb=resultBytes instanceof Uint8Array?resultBytes:new Uint8Array(resultBytes);const mb=XLSX.write(XLSX.utils.book_append_sheet(XLSX.utils.book_new(),XLSX.utils.aoa_to_sheet([['Odoo','SAP','Kode Item','Product Name','Qty SO','Source'],...missing.map(x=>[x.odoo,x.sap,x.item,x.name,x.qty,x.source])]),'SKU Tidak Ditemukan'),{bookType:'xlsx',type:'array',compression:true});const mbytes=mb instanceof Uint8Array?mb:new Uint8Array(mb);postMessage({type:'done',resultBytes:rb,missingBytes:missing.length?mbytes:null,missingRows:missing,resultRows,summary},[rb.buffer,mbytes.buffer]);}catch(err){postMessage({type:'error',message:err?.message||String(err)});}};
