// Generator Word (.docx) di browser/node, meniru layout draft Lampiran. Butuh library `docx` (global di browser, require di node).
(function(root){
const D=typeof require!=='undefined'&&typeof module!=='undefined'?require('docx'):root.docx;
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle,PageBreak,VerticalAlign,ShadingType}=D;
let FONT='Times New Roman',WSCALE=1,LINE=240,CSZ;const SZ=24; // 12pt
const LETTER={width:12240,height:15840}; // 21.59 x 27.94 cm
const MARG={top:1440,bottom:1440,left:1440,right:1440}; // 2.54 cm
const CW=12240-2880; // lebar konten (DXA)
const PGM={top:1418,bottom:1418,left:1701,right:1418,header:709,footer:567}; // A4: atas/bawah 2,5 cm, kiri 3 cm, kanan 2,5 cm
// footer standar: judul dokumen di kiri, "Halaman X dari Y" di kanan, garis tipis di atasnya
function stdFooter(left,width,font){const f=font||FONT,g={font:f,size:16,color:'595959'};
  return new D.Footer({children:[new Paragraph({tabStops:[{type:'right',position:width}],spacing:{before:0,after:0},border:{top:{style:BorderStyle.SINGLE,size:4,color:'7F7F7F',space:4}},
    children:[new TextRun(Object.assign({text:String(left||'')},g)),new TextRun(Object.assign({text:'\tHalaman '},g)),new TextRun(Object.assign({children:[D.PageNumber.CURRENT]},g)),new TextRun(Object.assign({text:' dari '},g)),new TextRun(Object.assign({children:[D.PageNumber.TOTAL_PAGES]},g))]})]})}
const B={style:BorderStyle.SINGLE,size:4,color:'000000'}, BR={top:B,bottom:B,left:B,right:B};
const NB={style:BorderStyle.NONE,size:0,color:'FFFFFF'}, NBR={top:NB,bottom:NB,left:NB,right:NB};
function run(t,o){return new TextRun(Object.assign({text:String(t==null?'':t),font:FONT,size:SZ},o||{}))}
function para(t,o){o=o||{};const lines=String(t==null?'':t).split('\n');
  return new Paragraph({alignment:o.al||AlignmentType.LEFT,spacing:{after:o.after==null?60:o.after,before:o.before||0,line:o.line||LINE},keepNext:o.keepNext,
    children:lines.flatMap((l,i)=>[run(l,{bold:o.b,italics:o.i,size:o.size}),...(i<lines.length-1?[new TextRun({break:1})]:[])])})}
function cell(content,w,o){o=o||{};const kids=(Array.isArray(content)?content:[content]).map(c=>typeof c==='string'||typeof c==='number'?para(c,{b:o.b,al:o.al||(CSZ&&String(c).length>70?AlignmentType.BOTH:undefined),size:CSZ,line:CSZ?252:undefined,after:CSZ?20:undefined}):c);
  return new TableCell({children:kids,width:{size:Math.round(w*WSCALE),type:WidthType.DXA},borders:o.nb?NBR:BR,columnSpan:o.span,verticalAlign:o.va||VerticalAlign.TOP,margins:CSZ?{top:70,bottom:70,left:w<=800?45:110,right:w<=800?45:110}:{top:50,bottom:50,left:90,right:90},
    shading:o.fill?{type:ShadingType.CLEAR,fill:o.fill,color:'auto'}:undefined})}
function table(rows,widths){widths=widths.map(x=>Math.round(x*WSCALE));return new Table({width:{size:widths.reduce((a,b)=>a+b,0),type:WidthType.DXA},columnWidths:widths,rows:rows.map((r,i)=>new TableRow({children:r,cantSplit:true,tableHeader:!!(CSZ&&i===0)}))})}
function head(txt){return para(txt,{b:true,al:AlignmentType.CENTER,after:200})}
function kv(k,v){return new Paragraph({spacing:{after:40},tabStops:[{type:'left',position:2700}],children:[run(k,{bold:true}),run('\t: '+(v||''))]})}
function checkRow(kat){const m={KRITIKAL:'Kritikal',MAYOR:'Major',MINOR:'Minor'};
  return ['Kritikal','Major','Minor'].map(x=>new Paragraph({spacing:{after:40},children:[new TextRun({text:m[kat]===x?'\u2612':'\u2610',font:{ascii:'MS Gothic',hAnsi:'MS Gothic',eastAsia:'MS Gothic',cs:'MS Gothic'},size:SZ}),run('  '+x)]}))}
function bullets(a){return (a||[]).length?a.map(x=>para('- '+x,{after:30})):[para('')]}
function fmtTgl(s){if(!s)return '';const m=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];const d=new Date(s);return isNaN(d)?s:d.getDate()+' '+m[d.getMonth()]+' '+d.getFullYear()}
function ttd(label,nama,tgl,w){const c=[Math.round(w*.2),Math.round(w*.3),Math.round(w*.25),w-Math.round(w*.2)-Math.round(w*.3)-Math.round(w*.25)];
  return table([[cell(label,c[0],{b:true}),cell(nama||'',c[1]),cell('Tanda Tangan',c[2]),cell('Tanggal\n'+fmtTgl(tgl),c[3])]],c)}

// ---- Lampiran 6: satu halaman per ketidaksesuaian ----
function ncPage(d,nc,last){
  const w=[2400,4500,2460];
  const out=[head('FORMULIR KETIDAKSESUAIAN DAN TINDAK LANJUT KETIDAKSESUAIAN AUDIT PENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN'),
   kv('Nama Perusahaan',d.company),kv('Tanggal Audit',d.tglAudit),kv('Nomor Ketidaksesuaian',nc.no),para('Uraian Ketidaksesuaian',{b:true,before:80}),
   table([
    [cell([para('Uraian Masalah',{b:true}),para('(Problem)')],w[0]),cell(nc.masalah||'',w[1]),cell([para('Kategori',{b:true}),...checkRow(nc.kat)],w[2])],
    [cell([para('Area / Lokasi / Departemen',{b:true}),para('(Location)')],w[0]),cell(nc.lokasi||'',w[1]+w[2],{span:2})],
    [cell([para('Bukti',{b:true}),para('(Objective Evidence)')],w[0]),cell(bullets(nc.bukti),w[1]+w[2],{span:2})],
    [cell([para('Referensi (Reference)',{b:true}),para('Elemen'),para('Sub Elemen')],w[0]),cell(bullets(nc.ref),w[1]+w[2],{span:2})],
    [cell([para('Deskripsi',{b:true}),para(nc.uraian||'',{al:AlignmentType.BOTH})],CW,{span:3})]
   ],w),
   para('Batas Waktu Perbaikan : '+fmtTgl(nc.batas),{b:true,before:100}),
   ttd('Nama Auditor',nc.auditor,nc.tglAudit||d.tglAudit,CW),ttd('Nama Auditi',nc.auditi,'',CW),
   para('Tindak Lanjut Audit',{b:true,before:160,keepNext:true}),
   table([[cell([para('Akar Permasalahan',{b:true}),para(nc.akar||'')],CW)],
    [cell([para('Tindakan Perbaikan',{b:true}),para('Korektif:',{b:true}),para(nc.korektif||''),para('Preventif:',{b:true}),para(nc.preventif||'')],CW)],
    [cell([para('Bukti',{b:true}),para(nc.buktiTL||'')],CW)],
    [cell([para('Tanggal Perbaikan : '+fmtTgl(nc.tglPerbaikan),{b:true})],CW)]],[CW]),
   ttd('Nama Auditi',nc.auditi,'',CW),
   para('Ulasan Tim Auditor',{b:true,before:160,keepNext:true}),para('Nomor Tindak Lanjut : '+(nc.noTL||nc.no)),
   table([[cell([para('Verifikasi',{b:true}),para(nc.verifikasi||'')],CW)]],[CW]),
   ttd('Nama Auditor',nc.auditor,'',CW)];
  if(!last) out.push(new Paragraph({children:[new PageBreak()]}));
  return out}
function lampiran6(d){return new Document({styles:{default:{document:{run:{font:FONT,size:SZ}}}},sections:[{properties:{page:{size:LETTER,margin:MARG}},footers:{default:stdFooter('Lampiran 6 – Formulir Ketidaksesuaian dan Tindak Lanjut – '+(d.company||''),CW)},children:d.ncs.flatMap((n,i)=>ncPage(d,n,i===d.ncs.length-1))}]})}

// ---- Lampiran 5: rekapitulasi ----
function lampiran5(d){const w=[600,1900,4400,1260,1200],hd=['No','NOMOR KETIDAKSESUAIAN','DESKRIPSI KETIDAKSESUAIAN','KATEGORI','BATAS WAKTU PERBAIKAN'];
  const rows=[hd.map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(d.ncs.map((n,i)=>[cell(i+1,w[0],{al:AlignmentType.CENTER}),cell(n.no,w[1]),cell(n.uraian||'',w[2]),cell(n.kat,w[3],{al:AlignmentType.CENTER}),cell(fmtTgl(n.batas),w[4])]));
  return new Document({styles:{default:{document:{run:{font:FONT,size:22}}}},sections:[{properties:{page:{size:LETTER,margin:MARG}},footers:{default:stdFooter('Lampiran 5 – Rekapitulasi Ketidaksesuaian – '+(d.company||''),CW)},children:[head('FORMULIR REKAPITULASI KETIDAKSESUAIAN'),kv('Nama Perusahaan',d.company),kv('Tanggal Audit',d.tglAudit),para(''),table(rows,w)]}]})}


// ---- Lampiran 2: RTL (landscape) ----
const LAND={width:12240,height:15840,orientation:D.PageOrientation.LANDSCAPE};
function lampiran2(d){const CWL=15840-2880,w=[450,1350,3000,2600,3100,1250,1210];const hd=['No','Nomor Ketidaksesuaian','Deskripsi Ketidaksesuaian','Akar Permasalahan','Tindakan Koreksi','Penanggung Jawab','Batas Waktu Perbaikan'];
  const rows=[hd.map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(d.ncs.map((n,i)=>[cell(i+1,w[0],{al:AlignmentType.CENTER}),cell(n.no,w[1]),cell(n.uraian||'',w[2]),cell(n.akar||'',w[3]),cell([para('Korektif:',{b:true}),para(n.korektif||''),para('Preventif:',{b:true}),para(n.preventif||'')],w[4]),cell(n.pj||'',w[5]),cell(fmtTgl(n.batas),w[6])]));
  return new Document({styles:{default:{document:{run:{font:FONT,size:20}}}},sections:[{properties:{page:{size:LAND,margin:MARG}},footers:{default:stdFooter('Lampiran 2 – Rencana Tindak Lanjut Ketidaksesuaian – '+(d.company||''),15840-2880)},children:[head('FORMULIR RENCANA TINDAK LANJUT KETIDAKSESUAIAN AUDIT\nPENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN'),kv('Nama Perusahaan',d.company),kv('Tanggal Audit',d.tglAudit),para(''),table(rows,w)]}]})}
// ---- Lampiran 3: Kesesuaian ----
function lampiran3(d){const w=[2200,7160],rows=[];
  d.kes.forEach(k=>{rows.push([cell('Elemen',w[0],{b:true,fill:'F2F2F2'}),cell(k.elemen,w[1],{fill:'F2F2F2'})],[cell('Sub Elemen',w[0],{b:true}),cell(k.sub,w[1])],[cell('Keterangan',w[0],{b:true}),cell(k.ket||'',w[1],{})])});
  return new Document({styles:{default:{document:{run:{font:FONT,size:SZ}}}},sections:[{properties:{page:{size:LETTER,margin:MARG}},footers:{default:stdFooter('Lampiran 3 – Kesesuaian Audit – '+(d.company||''),CW)},children:[head('FORMULIR KESESUAIAN AUDIT\nPENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN'),kv('Nama Perusahaan',d.company),kv('Tanggal Audit',d.tglAudit),para('Uraian Kesesuaian',{b:true,before:80}),table(rows,w)]}]})}
// ---- Lampiran 4: Rekomendasi & OFI ----
function lampiran4(d){const w=[3000,6360],rows=[];
  d.ofi.forEach(k=>{rows.push([cell('Elemen',w[0],{b:true,fill:'F2F2F2'}),cell(k.elemen,w[1],{fill:'F2F2F2'})],[cell('Sub Elemen',w[0],{b:true}),cell(k.sub,w[1])],[cell('Rekomendasi dan Peluang untuk Perbaikan',w[0],{b:true}),cell(k.ket||'',w[1])])});
  return new Document({styles:{default:{document:{run:{font:FONT,size:SZ}}}},sections:[{properties:{page:{size:LETTER,margin:MARG}},footers:{default:stdFooter('Lampiran 4 – Rekomendasi dan Peluang Perbaikan – '+(d.company||''),CW)},children:[head('FORMULIR REKOMENDASI DAN PELUANG UNTUK PERBAIKAN\nPENERAPAN SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN *)'),kv('Nama Perusahaan Auditi',d.company),kv('Tanggal Audit',d.tglAudit),para('Uraian Rekomendasi dan Peluang untuk Perbaikan',{b:true,before:80}),table(rows,w)]}]})}
// ---- Lampiran 1: Excel minimal via JSZip ----
function xe(v){return String(v==null?'':v).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]))}
function colL(n){let s='';n++;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
async function lampiran1Basic(d,JS){ // d.rows: [{kind:'el'|'sub',kode,nama,max,nilai,kat,ket,no,w}] d.weights
  const Z=JS||(typeof JSZip!=='undefined'?JSZip:require('jszip')),z=new Z();
  const hdr=['Kriteria','Kode','Sub Elemen','Nilai Maks','Nilai Audit','Kategori','Keterangan','No Temuan'];
  let rows=[[{s:d.company}],[{s:'FORMULIR KRITERIA AUDIT SMKP MINERBA'}],[{s:d.tglAudit}],[],hdr.map(h=>({s:h,b:1}))];
  const start=rows.length+1;let r=start,elRows={};
  for(const x of d.rows){
    if(x.kind==='el'){elRows[x.kode]={row:r,sub:[]};rows.push([{s:x.kode,b:1},{s:x.nama,b:1},{},{},{},{},{},{}]);}
    else{const e=elRows[x.el];e.sub.push(r);rows.push([{},{s:x.kode},{s:x.nama},{n:x.max},x.nilai===''||x.nilai==null?{}:(x.nilai==='NA'?{s:'N/A'}:{n:x.nilai}),{s:x.kat||''},{s:x.ket||''},{s:x.no||''}])}
    r++}
  // ringkasan
  rows.push([]);r++;rows.push([{s:'PERHITUNGAN NILAI AUDIT',b:1}]);r++;rows.push([{s:'Elemen',b:1},{s:'Bobot %',b:1},{s:'Nilai',b:1},{s:'Maks',b:1},{s:'Capaian elemen',b:1},{s:'Nilai audit %',b:1}]);r++;
  const sumRows=[];
  Object.keys(elRows).forEach(k=>{const e=elRows[k],a=e.sub[0],b=e.sub[e.sub.length-1];
    rows.push([{s:k},{n:d.weights[k]},{f:`SUM(E${a}:E${b})`},{f:`SUMIF(E${a}:E${b},"<>N/A",D${a}:D${b})`},{f:`IF(D${r}=0,0,C${r}/D${r})`},{f:`E${r}*B${r}`}]);sumRows.push(r);r++});
  rows.push([{s:'Total',b:1},{},{},{},{},{f:'SUM(F'+sumRows[0]+':F'+sumRows[sumRows.length-1]+')'}]);
  // maks: hitung hanya item yang bukan N/A -> gunakan nilai statis hasil hitung agar aman
  const sheetRows=rows.map((row,i)=>`<row r="${i+1}">${row.map((c,j)=>{const ref=colL(j)+(i+1);
    if(c.f)return `<c r="${ref}"><f>${xe(c.f)}</f></c>`;if(c.n!=null)return `<c r="${ref}"><v>${c.n}</v></c>`;if(c.s!=null)return `<c r="${ref}" t="inlineStr" ${c.b?'s="1"':''}><is><t xml:space="preserve">${xe(c.s)}</t></is></c>`;return ''}).join('')}</row>`).join('');
  z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Form Penilaian" sheetId="1" r:id="rId1"/></sheets><calcPr fullCalcOnLoad="1"/></workbook>');
  z.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('xl/styles.xml','<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>');
  z.file('xl/worksheets/sheet1.xml','<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="10"/><col min="2" max="2" width="10"/><col min="3" max="3" width="45"/><col min="4" max="5" width="12"/><col min="6" max="6" width="12"/><col min="7" max="7" width="60"/><col min="8" max="8" width="14"/></cols><sheetData>'+sheetRows+'</sheetData></worksheet>');
  return z.generateAsync({type:typeof Blob!=='undefined'?'blob':'nodebuffer'})}



// Lampiran 1 mengikuti format "Form Penilaian Kriteria Audit" (templat form1_tpl.js)
async function lampiran1(d,JS){
  const G=typeof window!=='undefined'?window:globalThis,T=G.FORM1_TPL;if(!T)return lampiran1Basic(d,JS);
  const Z=JS||(typeof JSZip!=='undefined'?JSZip:require('jszip')),z=await Z.loadAsync(T.b64,{base64:true});
  let xml=await z.file('xl/worksheets/sheet1.xml').async('string');
  const set=(ref,val)=>{const re=new RegExp('<c r="'+ref+'"(?: s="(\\d+)")?(?: t="\\w+")?(?:\\s*/>|>[\\s\\S]*?</c>)');
    xml=xml.replace(re,(m,st)=>{const a=st?' s="'+st+'"':'';if(val==null||val==='')return '<c r="'+ref+'"'+a+'/>';
      return typeof val==='number'?'<c r="'+ref+'"'+a+'><v>'+val+'</v></c>':'<c r="'+ref+'"'+a+' t="inlineStr"><is><t xml:space="preserve">'+xe(val)+'</t></is></c>'})};
  const hgt=(r,n)=>{const re=new RegExp('<row r="'+r+'"([^>]*)>');xml=xml.replace(re,(m,at)=>{const cur=/ ht="([\d.]+)"/.exec(at);const h=n;return '<row r="'+r+'"'+at.replace(/ ht="[\d.]+"/,'').replace(/ customHeight="\d"/,'')+' ht="'+h+'" customHeight="1">'})};
  const byId={};d.rows.forEach(x=>{if(x.kind==='sub')byId[x.kode]=x});
  const mp=T.map;
  mp.rows.forEach(m=>{const x=byId[m.id];if(!x)return;const na=x.nilai==='NA',vc=m.k==='ss'?'J':'I',mc=m.k==='ss'?'H':'G';
    set(vc+m.r,na?'N/A':(x.nilai===''||x.nilai==null?null:Number(x.nilai)));if(na)set(mc+m.r,'N/A');
    let lab=x.kat||'';if(m.k==='ss'&&x.agg)lab='NC-MY';
    set('M'+m.r,lab);set('N'+m.r,x.ket||'');set('O'+m.r,x.no||'');
    const n=String(x.ket||'').split('\n').reduce((a,l)=>a+Math.max(1,Math.ceil(l.length/88)),0);hgt(m.r,Math.min(409,Math.max(m.k==='ss'?34:46.5,n*15.5+8)))});
  mp.parents.forEach(p=>{const kids=mp.rows.filter(m=>m.p===p.code).map(m=>byId[m.id]).filter(Boolean),my=kids.find(x=>x.agg);
    set('O'+p.r,my?my.no:'')});
  xml=xml.replace('@@CO@@',xe(String(d.company||'').toUpperCase()));
  z.file('xl/worksheets/sheet1.xml',xml);
  return z.generateAsync({type:typeof Blob!=='undefined'?'blob':'nodebuffer',compression:'DEFLATE'})}

// ---- Laporan Audit Internal ----
function tbl(n){const s=['nol','satu','dua','tiga','empat','lima','enam','tujuh','delapan','sembilan','sepuluh','sebelas'];n=Math.floor(n);
  if(n<12)return s[n];if(n<20)return s[n-10]+' belas';if(n<100)return s[Math.floor(n/10)]+' puluh'+(n%10?' '+s[n%10]:'');if(n<200)return 'seratus'+(n%100?' '+tbl(n%100):'');return tbl(Math.floor(n/100))+' ratus'+(n%100?' '+tbl(n%100):'')}
function persenKata(x){const f=Number(x).toFixed(2),[i,d]=f.split('.');return f.replace('.',',')+'% ('+tbl(Number(i))+' koma '+d.split('').map(c=>tbl(Number(c))).join(' ')+' persen)'}
function H1(t,pb){return new Paragraph({heading:D.HeadingLevel.HEADING_1,pageBreakBefore:!!pb,spacing:{before:pb?0:(CSZ?360:240),after:CSZ?160:120,line:LINE},keepNext:true,children:[run(t,{bold:true})]})}
function H3(t){return new Paragraph({heading:D.HeadingLevel.HEADING_3,spacing:{before:CSZ?200:140,after:CSZ?100:60,line:LINE},keepNext:true,children:[run(t,{bold:true})]})}
function H2(t){return new Paragraph({heading:D.HeadingLevel.HEADING_2,spacing:{before:CSZ?240:160,after:CSZ?120:80,line:LINE},keepNext:true,children:[run(t,{bold:true})]})}
function J(t,o){return para(t,Object.assign({al:AlignmentType.BOTH,after:CSZ?140:100},o||{}))}
function bl(t){return new Paragraph({bullet:{level:0},spacing:{after:CSZ?90:50,line:LINE},alignment:AlignmentType.BOTH,children:[run(t)]})}
function imgRun(im){try{const b64=im.dataUrl.split(',')[1],bin=typeof atob!=='undefined'?Uint8Array.from(atob(b64),c=>c.charCodeAt(0)):Buffer.from(b64,'base64');
  const type=/png/i.test(im.dataUrl.slice(0,20))?'png':'jpg';return new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:80},children:[new D.ImageRun({type,data:bin,transformation:{width:im.w||420,height:im.h||280}})]})}catch(e){return para('[gambar gagal dimuat]')}}
function ncTable(list,startNo){const w=[700,1750,5110,1800];
  const rows=[['No','NOMOR KETIDAKSESUAIAN','DESKRIPSI KETIDAKSESUAIAN','KATEGORI'].map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(list.map((n,i)=>[cell(startNo+i,w[0],{al:AlignmentType.CENTER}),cell(n.no,w[1]),cell(n.uraian||'',w[2],{}),cell(n.kat,w[3],{al:AlignmentType.CENTER})]));
  return table(rows,w)}
const A4={width:11906,height:16838};
function laporan(d){const f0=FONT,w0=WSCALE,l0=LINE,c0=CSZ;try{FONT='Arial';LINE=300;CSZ=20;const sempit=(d.lap||{}).margin==='sempit',LM=sempit?{top:1440,bottom:1440,left:1440,right:1440}:{top:1701,bottom:1701,left:2268,right:1701};WSCALE=(A4.width-LM.left-LM.right)/9360;return laporanIn(d,LM)}finally{FONT=f0;WSCALE=w0;LINE=l0;CSZ=c0}}
function laporanIn(d,LM){
  const kids=[];const L=d.lap||{};
  // sampul (menurut pedoman pelaporan DJMB: judul, logo, nama perusahaan, alamat, jadwal audit)
  const AB=L.abbr||'';
  const logos=(d.logos||[]).filter(x=>x&&x.dataUrl);
  const logoRow=logos.length?[new Table({width:{size:Math.round(9360*WSCALE),type:WidthType.DXA},columnWidths:logos.map(()=>Math.round(9360*WSCALE/logos.length)),alignment:AlignmentType.CENTER,rows:[new TableRow({children:logos.map(g=>new TableCell({borders:NBR,verticalAlign:VerticalAlign.CENTER,width:{size:Math.round(9360*WSCALE/logos.length),type:WidthType.DXA},children:[imgRun(Object.assign({},g,{w:g.w,h:g.h}))]}))})]})]:[];
  const CP=(t,o)=>para(t,Object.assign({b:true,al:AlignmentType.CENTER,after:0,line:300},o||{}));
  const nl=Math.min(logos.length,3),LB=nl===1?[400,170]:nl===2?[250,120]:[170,90];
  const logoCover=logos.slice(0,3).map(g=>{const k=Math.min(LB[0]/g.w,LB[1]/g.h);return Object.assign({},g,{w:Math.round(g.w*k),h:Math.round(g.h*k)})});
  const logoP=nl?(nl===1?[imgRun(logoCover[0])]:[new Table({width:{size:Math.round(9360*WSCALE),type:WidthType.DXA},columnWidths:logoCover.map(()=>Math.round(9360*WSCALE/nl)),alignment:AlignmentType.CENTER,rows:[new TableRow({children:logoCover.map(g=>new TableCell({borders:NBR,width:{size:Math.round(9360*WSCALE/nl),type:WidthType.DXA},verticalAlign:D.VerticalAlign.CENTER,children:[imgRun(g)]}))})]})]):[CP(String(d.company||'').toUpperCase(),{size:34,before:600})];
  const lw=1900,cw=300,aw=Math.round(9360*WSCALE)-lw-cw,NB={top:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},bottom:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},left:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},right:{style:BorderStyle.NONE,size:0,color:'FFFFFF'}};
  const ar=(lab,v)=>new TableRow({children:[[lab,lw,AlignmentType.LEFT,true],[':',cw,AlignmentType.CENTER,true],[String(v||'-').toUpperCase(),aw,AlignmentType.BOTH,false]].map(([t,w,al,b])=>new TableCell({borders:NB,width:{size:w,type:WidthType.DXA},margins:{top:0,bottom:0,left:0,right:0},children:[para(t,{b:al!==AlignmentType.BOTH,al,after:0,line:340})]}))});
  const cov=[para('',{after:200,line:240}),
    new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:360,line:300},children:[run('LAPORAN ',{bold:true}),run('INTERNAL AUDIT',{bold:true,italics:true})]}),
    CP('PENERAPAN SISTEM MANAJEMEN'),CP('KESELAMATAN PERTAMBANGAN (SMKP)'),
    para('',{after:nl?2000:1800,line:240}),...logoP,para('',{after:nl?2200:2000,line:240}),
    CP('ALAMAT KANTOR',{after:360}),
    new Table({width:{size:lw+cw+aw,type:WidthType.DXA},columnWidths:[lw,cw,aw],alignment:AlignmentType.CENTER,rows:[ar('HEAD OFFICE',L.kantorPusat)]}),para('',{after:240,line:240}),
    new Table({width:{size:lw+cw+aw,type:WidthType.DXA},columnWidths:[lw,cw,aw],alignment:AlignmentType.CENTER,rows:[ar('SITE OFFICE',L.alamat)]}),
    para('',{after:1500,line:240}),CP('TANGGAL PELAKSANAAN AUDIT: '+(d.tglAudit||''),{line:320})];
  kids.push(para('DAFTAR ISI',{b:true,al:AlignmentType.CENTER,after:160}),new D.TableOfContents('Daftar Isi',{hyperlink:true,headingStyleRange:'1-3'}),new Paragraph({children:[new PageBreak()]}));
  // 1
  kids.push(H1('1. LATAR BELAKANG'),J(L.latar1||'Audit SMKP Minerba ini merupakan bagian dari penerapan Elemen SMKP Minerba sesuai dengan ketentuan dalam Peraturan Menteri Energi dan Sumber Daya Mineral Nomor 26 Tahun 2018, Keputusan Menteri Energi dan Sumber Daya Mineral Nomor 1827 K/30/MEM/2018 Lampiran IV, serta Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019 tentang Petunjuk Teknis Pelaksanaan Keselamatan Pertambangan dan Pelaksanaan, Penilaian, dan Pelaporan Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara.'),
    J(L.latar2||('Audit SMKP Minerba ini bertujuan untuk mendapatkan gambaran tingkat penerapan SMKP Minerba di '+d.company+(AB?', yang selanjutnya disingkat '+AB+',':'')+' sejak periode '+(L.periodeLaporan||'')+'.')));
  // 2
  kids.push(H1('2. GAMBARAN UMUM PERUSAHAAN'),H2('2.1 Data Profil Perusahaan'));
  const pf=[['Nama Perusahaan',d.company],['Alamat Kantor Pusat',L.kantorPusat],['Alamat Domisili Perusahaan',L.alamat],['Jenis Perizinan',L.izin],['Nomor Izin',L.nomorIzin],['Jenis Komoditas Tambang',L.komoditas],['Direktur',L.direktur],['KTT',L.ktt],['Kode WIUP / WIUPK',L.kodeWiup],['Status dan Jangka Waktu Izin',L.jangkaIzin],['Persetujuan Studi Kelayakan',L.studiKelayakan],['Luas Area Konsesi',L.luas],['Jumlah Pekerja',L.pekerja]].filter(r=>r[1]||['Nama Perusahaan','Alamat Kantor Pusat','Alamat Domisili Perusahaan','Jenis Perizinan','Nomor Izin','Jenis Komoditas Tambang','Direktur','KTT','Luas Area Konsesi','Jumlah Pekerja'].includes(r[0]));
  kids.push(table(pf.map(r=>[cell(r[0],3000,{b:true}),cell(r[1]||'',6360)]),[3000,6360]));
  if(L.profilNarasi)kids.push(J(L.profilNarasi,{before:80}));
  kids.push(H2('2.2 Kegiatan Operasional Tambang'));
  (L.operasional||[]).forEach((o,i)=>{kids.push(H3('2.2.'+(i+1)+' '+(o.judul||'')),J(o.teks||''))});
  if((L.produksi||[]).length){kids.push(para('Tabel 1 Target dan pencapaian produksi '+d.company,{b:true,before:80,keepNext:true}),table([['No','Target Produksi','Pencapaian'].map((h,i)=>cell(h,[600,4380,4380][i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(L.produksi.map((r,i)=>[cell(i+1,600),cell(r.u+' : '+r.t,4380),cell(r.p,4380)])),[600,4380,4380]))}
  if((L.peralatan||[]).length){kids.push(para('Tabel '+((L.produksi||[]).length?2:1)+' Daftar sarana, prasarana, instalasi, dan peralatan '+d.company,{b:true,before:100,keepNext:true}),table([['No','Jenis','Informasi / PT','Kontraktor','Jumlah'].map((h,i)=>cell(h,[600,3600,1900,1900,1360][i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(L.peralatan.map((r,i)=>[cell(i+1,600),cell(r.jenis,3600),cell(r.pt,1900),cell(r.kontraktor,1900),cell((Number(r.pt)||0)+(Number(r.kontraktor)||0),1360)])),[600,3600,1900,1900,1360]))}
  {const gs=[],gm={};(L.sarana||[]).filter(r=>r.jenis||r.jumlah!==''&&r.jumlah!=null).forEach(r=>{const k=(r.kel||'Sarana').trim()||'Sarana';if(!gm[k]){gm[k]=[];gs.push(k)}gm[k].push(r)});
    if(gs.length){kids.push(para('Berikut rincian sarana, prasarana, instalasi, dan peralatan '+d.company+':',{before:100,keepNext:true}));
      gs.forEach(k=>{kids.push(para(k,{b:true,before:80,keepNext:true}));const hd=/prasarana/i.test(k)?'Prasarana':'Jenis Sarana',w=[600,6760,2000];
        kids.push(table([['No',hd,'Jumlah'].map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(gm[k].map((r,i)=>[cell(i+1,w[0],{al:AlignmentType.CENTER}),cell(r.jenis||'',w[1]),cell(r.jumlah,w[2],{al:AlignmentType.CENTER})])),w))})}}
  {const jk=(L.jamKerja||[]).filter(r=>r.info);if(jk.length){const w=[3360,2000,2000,2000],dp=L.abbr||'Perusahaan',nm=v=>{const t=String(v==null?'':v).trim();if(!t)return 0;const n=Number(t.replace(/\./g,'').replace(',','.'));return isNaN(n)?NaN:n},sm=r=>{const a=nm(r.dp),b=nm(r.kon);if(isNaN(a)||isNaN(b)||(a===0&&b===0&&!String(r.dp||'').trim()&&!String(r.kon||'').trim()))return '';const t=a+b;return String(t).replace(/\B(?=(\d{3})+(?!\d))/g,'.')};
    kids.push(para('Informasi untuk jumlah ketenagakerjaan dan jumlah jam kerja kumulatif di Area Operasional Site '+d.company+(L.jamKerjaPer?' per '+L.jamKerjaPer:'')+' adalah sebagai berikut:',{before:100,keepNext:true}),
      table([['Informasi',dp,'Kontraktor','Total'].map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(jk.map(r=>[cell(r.info,w[0]),cell(r.dp,w[1],{al:AlignmentType.CENTER}),cell(r.kon,w[2],{al:AlignmentType.CENTER}),cell(sm(r),w[3],{al:AlignmentType.CENTER})])),w))}}
  {const kp=(L.karyawanPT||[]).filter(r=>r.pt);if(kp.length){const w=[600,6160,2600],tot=kp.reduce((a,r)=>a+(Number(r.jumlah)||0),0);
    kids.push(para('Jumlah karyawan per perusahaan di Area Operasional Site '+d.company+':',{before:100,keepNext:true}),
      table([['No','Perusahaan','Jumlah Karyawan'].map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(kp.map((r,i)=>[cell(i+1,w[0],{al:AlignmentType.CENTER}),cell(r.pt,w[1]),cell(r.jumlah,w[2],{al:AlignmentType.CENTER})])).concat([[cell('Total',w[0]+w[1],{b:true,span:2}),cell(tot,w[2],{b:true,al:AlignmentType.CENTER})]]),w))}}
  const struct=(d.images||[]).filter(i=>i.grup==='struktur');let secA=null,ls=null;
  if(struct.length){secA=kids.splice(0);ls=[H2('2.3 Struktur Organisasi '+d.company)];struct.forEach(i=>{const k=Math.min(930/i.w,500/i.h);ls.push(imgRun(Object.assign({},i,{w:Math.round(i.w*k),h:Math.round(i.h*k)})))});kids.push(para('',{after:0}))}else kids.push(H2('2.3 Struktur Organisasi '+d.company));
  kids.push(H2('2.4 Penerapan SMKP Minerba'));
  kids.push(J(d.company+' telah menerapkan SMKP Minerba (Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara) berdasarkan Keputusan Menteri ESDM Nomor 1827 K/30/MEM/2018 tentang Pedoman Pelaksanaan Kaidah Teknik Pertambangan yang Baik, khususnya Lampiran IV tentang Pedoman Penerapan SMKP Minerba, yang dirinci dalam Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019 tentang Petunjuk Teknis Pelaksanaan Keselamatan Pertambangan dan Pelaksanaan, Penilaian, dan Pelaporan SMKP Minerba.'),J('Penerapan SMKP Minerba di '+(AB||d.company)+' meliputi 7 (tujuh) elemen sesuai peraturan perundang-undangan, dengan gambaran penerapan sebagai berikut:'));
  let ne=0;const EL=d.elNames;Object.keys(EL).forEach(e=>{kids.push(H3('2.4.'+(++ne)+' Elemen '+e+' '+EL[e]));(L.narasi&&L.narasi[e]?String(L.narasi[e]).split('\n').filter(Boolean):['(belum diisi)']).forEach(t=>kids.push(bl(t)))});
  // 3
  kids.push(H1('3. LINGKUP AUDIT'),J('Audit internal SMKP ini merupakan audit berkala yang dilaksanakan secara internal, yang bertujuan untuk mendapatkan gambaran tingkat penerapan SMKP Minerba yang dilaksanakan oleh '+d.company+'.'),
    J('Audit SMKP Minerba ini dilaksanakan dengan mengambil sampel berdasarkan judgement auditor dan risiko tertinggi dari setiap area kegiatan, yang terdiri atas:'));
  const grp={};(d.areas||[]).forEach(a=>{(grp[a.grup||'Area Lainnya']=grp[a.grup||'Area Lainnya']||[]).push(a)});
  let n3=0;Object.keys(grp).forEach((g,i)=>{n3=i+1;kids.push(H2('3.'+(i+1)+' '+g));grp[g].forEach(a=>kids.push(bl(a.nama+(a.pelaksana&&a.pelaksana!=='IUP'?' '+a.pelaksana:''))))});
  if((d.pengecualian||[]).length){kids.push(H2('3.'+(n3+1)+' Pengecualian (N/A)'));d.pengecualian.forEach(x=>kids.push(bl(x)))}
  // 4
  kids.push(H1('4. PELAKSANAAN AUDIT & TIM AUDITOR'),H2('4.1 Pelaksanaan Audit'),J('Audit Internal SMKP dilakukan oleh Internal Auditor dari '+d.company+' yang dilaksanakan sejak tanggal '+(d.tglAudit||'')+'.'),H2('4.2 Tim Auditor'),J('Tim auditor terdiri atas:'));
  (d.tim||[]).forEach(t=>kids.push(new Paragraph({spacing:{after:60,line:LINE},tabStops:[{type:'left',position:2700}],indent:{left:2700,hanging:2700},children:[run(t.jabatan||'Auditor'),run('\t: '+(t.nama||'')+(t.reg?' (No. Reg : '+t.reg+')':''))]})));
  // 5
  kids.push(H1('5. RINGKASAN LAPORAN & PENILAIAN AUDIT',true),H2('5.1 Hasil Audit'),J('Hasil audit SMKP Minerba yang dilaksanakan terhadap '+d.company+' adalah audit internal sejak '+(d.tglAudit||'')+', dengan memperoleh informasi sebagai berikut.'),
    H3('5.1.1 Informasi Praktik Terbaik Penerapan SMKP Minerba (Temuan Positif)'));
  const kr=[];let lastEl='';(d.kes||[]).forEach(k=>{if(k.elemen!==lastEl){kr.push([cell('Elemen',2000,{b:true,fill:'F2F2F2'}),cell(k.elemen,7360,{fill:'F2F2F2'})]);lastEl=k.elemen}kr.push([cell('Sub Elemen',2000,{b:true}),cell(k.sub,7360)],[cell('Keterangan',2000,{b:true}),cell(k.ket||'',7360)])});
  kids.push(kr.length?table(kr,[2000,7360]):para('(belum ada temuan positif)'));
  kids.push(H3('5.1.2 Ringkasan Temuan Audit Ketidaksesuaian'),J('Selama pelaksanaan audit internal SMKP di '+d.company+', tim auditor telah menemukan ketidaksesuaian terhadap persyaratan elemen SMKP sebagai berikut:'));
  let no=1,n5=2;[['KRITIKAL','Kritikal'],['MAYOR','Mayor'],['MINOR','Minor']].forEach(([k,lbl])=>{const l=(d.ncs||[]).filter(n=>n.kat===k);kids.push(H3('5.1.'+(++n5)+' Kategori '+lbl),para('Jumlah : Terdapat '+l.length+' temuan ketidaksesuaian dengan kategori '+lbl),para('Uraian :'));if(l.length){kids.push(ncTable(l,no));no+=l.length}});
  kids.push(H2('5.2 Tingkat Pencapaian Penerapan SMKP Minerba'),J('Selanjutnya, berdasarkan pedoman Penilaian Penerapan SMKP Minerba sebagaimana dijelaskan dalam Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019 tentang Petunjuk Teknis Pelaksanaan Keselamatan Pertambangan dan Pelaksanaan, Penilaian, dan Pelaporan Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara, telah dilakukan penilaian tingkat pencapaian penerapan SMKP Minerba di '+d.company+' dengan hasil pencapaian '+persenKata(d.total)+', dengan perincian masing-masing elemen SMKP sebagai berikut:'));
  const w=[600,3760,1600,1700,1700];kids.push(table([['No','ELEMEN','NILAI MAKSIMUM ELEMEN','NILAI PENCAPAIAN','% KEPATUHAN'].map((h,i)=>cell(h,w[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat((d.elSum||[]).map((r,i)=>[cell(i+1,w[0],{al:AlignmentType.CENTER}),cell(r.nama,w[1]),cell(r.bobot+'%',w[2],{al:AlignmentType.CENTER}),cell(r.kontribusi.toFixed(2)+'%',w[3],{al:AlignmentType.CENTER}),cell(r.capaian.toFixed(2)+'%',w[4],{al:AlignmentType.CENTER})])).concat([[cell('TOTAL',w[0]+w[1],{b:true,span:2}),cell('100%',w[2],{b:true,al:AlignmentType.CENTER}),cell(d.total.toFixed(2)+'%',w[3],{b:true,al:AlignmentType.CENTER}),cell(d.total.toFixed(2)+'%',w[4],{b:true,al:AlignmentType.CENTER})]]),w));
  if(d.tpkkp){const T=d.tpkkp,wt=[600,4260,1100,1700,1700];kids.push(H2('5.3 Hasil Penilaian Tingkat Pencapaian Kinerja Keselamatan Pertambangan (TPKKP)'),J('Penilaian TPKKP '+(T.perusahaan||d.company)+(T.periode?' periode '+T.periode:'')+(T.cakupan?' (cakupan: '+T.cakupan+')':'')+' menghasilkan nilai total '+T.total.toFixed(4).replace('.',',')+' dengan kategori '+T.kategori+'.'));
    kids.push(table([['No','INDIKATOR','BOBOT','NILAI CAPAIAN','TINGKAT'].map((h,i)=>cell(h,wt[i],{b:true,al:AlignmentType.CENTER,fill:'D9D9D9'}))].concat(T.indikator.map(r=>[cell(r.no,wt[0],{al:AlignmentType.CENTER}),cell(r.nama,wt[1]),cell(Number(r.bobot).toFixed(2).replace('.',','),wt[2],{al:AlignmentType.CENTER}),cell(Number(r.nilai).toFixed(4).replace('.',','),wt[3],{al:AlignmentType.CENTER}),cell(r.kategori,wt[4],{al:AlignmentType.CENTER})])).concat([[cell('',wt[0]),cell('Nilai total',wt[1],{b:true}),cell('1,00',wt[2],{al:AlignmentType.CENTER,b:true}),cell(T.total.toFixed(4).replace('.',','),wt[3],{al:AlignmentType.CENTER,b:true}),cell(T.kategori,wt[4],{al:AlignmentType.CENTER,b:true})]]),wt));
    if(T.tindak)kids.push(J('Karena hasil penilaian berada pada kategori '+T.kategori+', penilaian ulang akan dilaksanakan pada tahun berikutnya tanpa menunggu batas waktu 3 (tiga) tahun.'))}
  // 6
  kids.push(H1('6. LAMPIRAN-LAMPIRAN'));(d.lampiran||[]).forEach((x,i)=>kids.push(new Paragraph({spacing:{after:70,line:LINE},indent:{left:680,hanging:680},alignment:AlignmentType.BOTH,children:[run('6.'+(i+1)+'\t'+x)],tabStops:[{type:'left',position:680}]})));
  // 7
  kids.push(H1('7. HALAMAN PENUTUP'),para((L.kota||'')+',  '+fmtTgl(L.tglLaporan),{before:60,after:120,keepNext:true}),para('Dibuat oleh:',{after:120,keepNext:true}));
  (d.tim||[]).forEach((t,i)=>{kids.push(new Paragraph({keepNext:true,spacing:{after:0,line:LINE},tabStops:[{type:'left',position:454},{type:'left',position:2000}],indent:{left:2000,hanging:2000},children:[run((i+1)+'.\t'+(t.jabatan||'Auditor')+'\t: '+(t.nama||'')+(t.reg?' (No. Reg : '+t.reg+')':''))]}),para('',{after:640,keepNext:true}),new Paragraph({keepNext:true,spacing:{after:160},indent:{left:454},children:[run('-------------------------------')]}))});
  kids.push(para('Diketahui oleh,',{before:80,after:0,keepNext:true}),para('',{after:900,keepNext:true}),new Paragraph({keepNext:true,spacing:{after:0},children:[run(L.ktt||'',{bold:true,underline:{type:D.UnderlineType.SINGLE}})]}),para('Kepala Teknik Tambang',{b:true}));
  const dok=(d.images||[]).filter(i=>i.grup==='dok');if(dok.length){kids.push(new Paragraph({children:[new PageBreak()]}));dok.forEach(i=>{kids.push(para(i.judul||'',{b:true,al:AlignmentType.CENTER}),imgRun(i))})}
  {const nm=d.company,ab=AB||d.company;
  kids.push(new Paragraph({children:[new PageBreak()]}),para('RESPON MANAJEMEN TERHADAP PELAKSANAAN AUDIT',{b:true,al:AlignmentType.CENTER,after:240,keepNext:true}),
    new Paragraph({alignment:AlignmentType.BOTH,spacing:{after:160,line:LINE},children:[run('Sehubungan dengan selesainya kegiatan audit internal Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara yang dilaksanakan terhadap '),run(nm,{bold:true}),run(' pada tanggal '+(d.tglAudit||'')+' dengan ini kami menanggapi beberapa hal sebagai berikut:')]}),
    new Paragraph({bullet:{level:0},alignment:AlignmentType.LEFT,spacing:{after:100,line:LINE},children:[run('Kami menerima hasil audit internal Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara di '+nm+' dengan nilai'),new TextRun({break:1,text:'',font:FONT,size:SZ}),run(d.total.toFixed(2)+'%',{bold:true})]}),
    new Paragraph({bullet:{level:0},alignment:AlignmentType.BOTH,spacing:{after:100,line:LINE},children:[run(L.respon1||(nm+' berkomitmen meningkatkan penerapan Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara sesuai ketentuan Peraturan Menteri ESDM Nomor 26 Tahun 2018, Keputusan Menteri ESDM Nomor 1827 K/30/MEM/2018, dan Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019.'))]}),
    new Paragraph({bullet:{level:0},alignment:AlignmentType.BOTH,spacing:{after:160,line:LINE},children:[run(L.respon2||('Implementasi SMKP ini harus melibatkan semua karyawan, baik '+ab+' maupun mitra kerja, dan semua karyawan harus memahami perannya dalam implementasi SMKP.'))]}),
    J(L.respon3||('Saya selaku manajemen di '+nm+' akan mendukung sepenuhnya proses tindak lanjut dan perbaikan berdasarkan hasil audit internal SMKP ini, sebagai bentuk komitmen '+nm+' terhadap peraturan perundang-undangan di bidang Keselamatan Pertambangan.'),{before:60}),
    para((L.kota||'')+', '+fmtTgl(L.tglRespon||L.tglLaporan),{before:200,keepNext:true}),para('',{after:900,keepNext:true}),new Paragraph({keepNext:true,spacing:{after:0},children:[run(L.ktt||'',{bold:true,underline:{type:D.UnderlineType.SINGLE}})]}),para('Kepala Teknik Tambang',{b:true}))}
  const heads={heading1:{run:{font:FONT,size:SZ,bold:true,color:'000000'}},heading2:{run:{font:FONT,size:SZ,bold:true,color:'000000'}},heading3:{run:{font:FONT,size:SZ,bold:true,color:'000000'}}};
  const ft=new D.Footer({children:[new Paragraph({alignment:AlignmentType.RIGHT,border:{top:{style:BorderStyle.SINGLE,size:6,color:'000000',space:4}},children:[run('Halaman ',{size:20}),new TextRun({children:[D.PageNumber.CURRENT],font:FONT,size:20}),run(' | ',{size:20}),new TextRun({children:[D.PageNumber.TOTAL_PAGES],font:FONT,size:20})]})]});
  const pg={size:A4,margin:LM,};
  return new Document({features:{updateFields:true},styles:{default:{document:{run:{font:FONT,size:SZ}},heading1:heads.heading1,heading2:heads.heading2,heading3:heads.heading3}},sections:[{properties:{page:pg},children:cov}].concat(secA?[{properties:{page:pg},footers:{default:ft},children:secA},{properties:{page:{size:{width:A4.width,height:A4.height,orientation:D.PageOrientation.LANDSCAPE},margin:{top:1134,bottom:1134,left:1134,right:1134}}},footers:{default:ft},children:ls}]:[]).concat([{properties:{page:pg},footers:{default:ft},children:kids}])})}

async function toBlob(doc){return Packer.toBlob(doc)}
async function toBuffer(doc){return Packer.toBuffer(doc)}
// ---- Berita Acara Hasil Pelaksanaan Tahapan Awal Audit Internal ----
function beritaAcara(d){
  const A4={width:11906,height:16838},M=PGM,W=9638,SC=(11906-M.left-M.right)/9638,F='Arial',Z=21;
  const r=(t,o)=>new TextRun(Object.assign({text:String(t==null?'':t),font:F,size:Z},o||{}));
  const p=(t,o)=>{o=o||{};const ls=String(t==null?'':t).split('\n');return new Paragraph({alignment:o.al||AlignmentType.LEFT,keepNext:o.keepNext,indent:o.ind?{left:o.ind}:undefined,spacing:{before:o.before||0,after:o.after==null?100:o.after,line:o.line||276},
    children:ls.flatMap((l,i)=>[r(l,{bold:o.b,italics:o.i,size:o.size}),...(i<ls.length-1?[new TextRun({break:1})]:[])])})};
  const h1=t=>p(t,{b:true,size:24,before:260,after:120,keepNext:true});
  const h2=t=>p(t,{b:true,before:160,after:80,keepNext:true});
  const c=(t,w,o)=>{o=o||{};return new TableCell({width:{size:Math.round(w*SC),type:WidthType.DXA},borders:BR,verticalAlign:VerticalAlign.CENTER,margins:{top:50,bottom:50,left:90,right:90},
    shading:o.fill?{type:ShadingType.CLEAR,fill:o.fill,color:'auto'}:undefined,children:[p(t,{b:o.b,al:o.al,after:0})]})};
  const hdr=(cols,w)=>new TableRow({tableHeader:true,cantSplit:true,children:cols.map((x,i)=>c(x,w[i],{b:true,fill:'D9D9D9',al:AlignmentType.CENTER}))});
  const tbl=(rows,w)=>{w=w.map(x=>Math.round(x*SC));return new Table({width:{size:w.reduce((a,b)=>a+b,0),type:WidthType.DXA},columnWidths:w,rows})};
  const row=(cells,w,o)=>new TableRow({cantSplit:true,children:cells.map((x,i)=>c(x,w[i],Object.assign({},o&&o[i])))});
  const CT=AlignmentType.CENTER;
  const kvT=(rows)=>{const w=[3600,W-3600];return tbl(rows.map(x=>row([x[0],x[1]],w)),w)};
  const listT=(head,items,key)=>{const w=[700,W-700];return [tbl([hdr(['No',head],w),...(items.length?items:[{}]).map((x,i)=>row([i+1,x[key]||''],w,[{al:CT}]))],w),p('',{after:60})]};
  const timT=a=>{const w=[700,3400,2400,W-6500];return tbl([hdr(['No','Nama','Jabatan','No Registrasi Auditor'],w),...a.map((x,i)=>row([i+1,x.nama,x.jabatan,x.reg],w,[{al:CT}]))],w)};
  const b=d.ba,co=d.co,out=[];
  out.push(p('FORMULIR BERITA ACARA HASIL PELAKSANAAN TAHAPAN AWAL AUDIT INTERNAL',{b:true,al:CT,size:26,after:40}),p('SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN',{b:true,al:CT,size:26,after:200}));
  out.push(h1('I. INFORMASI PELAKSANAAN AUDIT SMKP'),h2('Data Perusahaan Auditi'));
  out.push(kvT([['Nama perusahaan auditi',co],['Jenis perizinan',d.izin],['Jenis komoditas',b.komoditas||''],['Alamat perusahaan',b.alamat||''],['Periode audit',b.periode||'']]),p('',{after:60}));
  out.push(h2('Data Kinerja Keselamatan Pertambangan pada Periode Audit'));
  {const w=[W-1800,1800];out.push(tbl(d.kinerja.map(x=>row([x[0],x[1]],w,[{},{al:CT}])),w),p('',{after:60}))}
  out.push(h2('Dasar Faktor Penyesuaian'));
  {const w=[600,W-600-900-900,900,900];out.push(tbl([hdr(['No','Kondisi','Ya','Tidak'],w),...d.faktor.map((f,i)=>row([i+1,f[0],f[1]?'√':'',f[1]?'':'√'],w,[{al:CT},{},{al:CT},{al:CT}]))],w),p('',{after:60}))}
  out.push(h2('Perhitungan Hari Kerja Audit dan Jumlah Auditor'));
  out.push(kvT(d.hari),p('',{after:60}));
  out.push(h1('II. HASIL PERMULAAN AUDIT DAN PENINJAUAN DOKUMEN'),h2('Penetapan Tim Audit Tahap I'));
  out.push(p(`Kepala Teknik Tambang ${co} melalui Surat Pengangkatan Tim Audit ${b.skTim||'nomor …………'} telah menugaskan Tim Audit untuk Tahap Pertama Audit Internal Sistem Manajemen Keselamatan Pertambangan (Permulaan Audit, Peninjauan Dokumen, Persiapan Audit Lapangan), sebagai berikut:`,{al:AlignmentType.JUSTIFIED}),timT(d.tim1),p('',{after:60}));
  out.push(h2('Pelaksanaan Kontak Awal dengan Auditi'),p('Kontak awal dengan auditi telah dilakukan secara formal/informal dengan rincian sebagai berikut:'));
  out.push(kvT([['Hari / Tanggal',d.kontakTgl],['Media',b.kontak.media||''],['Perwakilan Auditi',b.kontak.wakil||''],['Jabatan Perwakilan Auditi',b.kontak.jabatan||'']]),p('',{after:60}));
  out.push(h2('Penentuan Kelayakan Audit'),p(`Penentuan Kelayakan Audit Internal Sistem Manajemen Keselamatan Pertambangan dilakukan pada ${d.kelayakanTgl?'hari '+d.kelayakanTgl:'hari ………………'}, dengan hasil sebagai berikut:`,{al:AlignmentType.JUSTIFIED}));
  {const w=[700,W-700-1800,1800];out.push(tbl([hdr(['No','Indikator Kelayakan Audit','Hasil Evaluasi'],w),...d.kelayakan.map((x,i)=>row([i+1,x[0],x[1]],w,[{al:CT},{},{al:CT}]))],w),p('',{after:60}))}
  out.push(p(d.layak?`Dengan mempertimbangkan ketersediaan faktor-faktor tersebut di atas, maka pelaksanaan Audit Internal Sistem Manajemen Keselamatan Pertambangan di ${co} layak untuk dilaksanakan.`:`Dengan mempertimbangkan ketersediaan faktor-faktor tersebut di atas, maka pelaksanaan Audit Internal Sistem Manajemen Keselamatan Pertambangan di ${co} belum layak untuk dilaksanakan.`,{al:AlignmentType.JUSTIFIED}));
  out.push(h2('Penentuan Kecukupan Dokumentasi'),p(`Peninjauan dokumentasi Sistem Manajemen Keselamatan Pertambangan mencakup dokumen dan rekaman milik ${co} pada periode audit, dengan memperhatikan ukuran, sifat dan kompleksitas organisasi, serta tujuan, dan ruang lingkup audit terhadap 7 (tujuh) elemen Sistem Manajemen Keselamatan Pertambangan sesuai Lampiran II Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019.`,{al:AlignmentType.JUSTIFIED}),p(`Hasil peninjauan dokumen Sistem Manajemen Keselamatan Pertambangan ${co} sebagai berikut:`));
  {const w=[700,W-700-1800,1800];out.push(tbl([hdr(['No','Peninjauan Dokumentasi','Hasil / Evaluasi'],w),...d.kecukupan.map((x,i)=>row([i+1,x[0],x[1]],w,[{al:CT},{},{al:CT}]))],w),p('',{after:60}))}
  out.push(p(d.cukup?`Berdasarkan hasil evaluasi tersebut di atas, maka pelaksanaan Audit Internal Sistem Manajemen Keselamatan Pertambangan di ${co} dapat dilanjutkan ke tahap berikutnya.`:`Berdasarkan hasil evaluasi tersebut di atas, terdapat dokumentasi yang belum cukup sehingga pelaksanaan audit di ${co} perlu menunggu kelengkapan dokumentasi.`,{al:AlignmentType.JUSTIFIED}));
  out.push(h1('III. PERSIAPAN AUDIT LAPANGAN'),h2('Penetapan Tim Audit Tahap II'));
  out.push(p(`Kepala Teknik Tambang ${co} melalui Surat Pengangkatan Tim Audit ${b.skTim||'nomor …………'} telah menugaskan Tim Audit untuk Tahap Kedua Audit Internal Sistem Manajemen Keselamatan Pertambangan (Pelaksanaan Rapat Pembukaan, Pengumpulan dan Verifikasi Informasi, Perumusan Temuan Audit, Penyiapan Kesimpulan Audit, Pelaksanaan Rapat Penutupan), sebagai berikut:`,{al:AlignmentType.JUSTIFIED}),timT(d.tim2),p('',{after:60}));
  out.push(p('Penugasan tersebut telah mempertimbangkan tujuan, ruang lingkup, kriteria dan perkiraan waktu audit, kompetensi tim audit secara keseluruhan yang diperlukan untuk mencapai tujuan audit, peraturan perundang-undangan yang berlaku, kebutuhan untuk menjamin keindependenan tim audit dari kegiatan yang diaudit dan untuk menghindarkan konflik kepentingan, kemampuan anggota tim audit untuk berinteraksi secara efektif dengan auditi dan untuk bekerja bersama dalam tim, bahasa yang digunakan dalam audit, dan pemahaman terhadap karakteristik sosial dan budaya tertentu dari auditi. Seluruh auditor internal yang diangkat memiliki komitmen untuk menjaga integritas dan perilaku yang profesional, independen, jujur, dan objektif dalam pelaksanaan tugas, yang dibuktikan dengan surat penunjukan dan sertifikasi auditor.',{al:AlignmentType.JUSTIFIED}));
  out.push(p('Auditor yang ditugaskan juga telah memperhatikan persyaratan yang ditetapkan pada Lampiran II Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019 tentang Petunjuk Teknis Pelaksanaan Keselamatan Pertambangan dan Pelaksanaan, Penilaian, dan Pelaporan Sistem Manajemen Keselamatan Pertambangan dan Surat Edaran Direktur Teknik dan Lingkungan Mineral dan Batubara/Kepala Inspektur Tambang nomor B-7/MB.07/DBT.KP/2023 tanggal 3 Januari 2023 perihal Auditor Internal Sistem Manajemen Keselamatan Pertambangan.',{al:AlignmentType.JUSTIFIED}));
  out.push(p(`Penetapan tanggung jawab auditor ditetapkan sesuai Prosedur Audit Internal Sistem Manajemen Keselamatan Pertambangan ${co} dan Surat Pengangkatan Tim Audit ${b.skTim||'nomor …………'}.`,{al:AlignmentType.JUSTIFIED}));
  out.push(h2('Penyiapan Rencana Audit'),p(`Rencana Audit Internal Sistem Manajemen Keselamatan Pertambangan menjadi dasar kesepakatan antara klien audit, tim audit dan auditi terkait dengan pelaksanaan Audit Internal Sistem Manajemen Keselamatan Pertambangan Tahap II di ${co} yang meliputi kegiatan:`,{al:AlignmentType.JUSTIFIED}));
  ['Pelaksanaan Rapat Pembukaan','Pengumpulan dan Verifikasi Informasi','Perumusan Temuan Audit','Penyiapan Kesimpulan Audit','Pelaksanaan Rapat Penutupan'].forEach((x,i)=>out.push(p((i+1)+'. '+x,{ind:400,after:30})));
  out.push(p('Rencana Audit Internal Sistem Manajemen Keselamatan Pertambangan Tahap II mencakup:',{before:100}));
  ['Penetapan Tujuan Audit','Penetapan Kriteria Audit','Penetapan Ruang Lingkup Audit','Penetapan Tanggal Pelaksanaan Audit','Penetapan Susunan Kegiatan Audit','Pembagian Tugas dan Tanggung Jawab Anggota Tim Audit','Penetapan Alokasi Sumberdaya terkait','Penetapan Metode dan Sampel Audit','Pengesahan Rencana Audit dari Kepala Teknik Tambang, Penanggung Jawab Operasional (untuk auditi yang merupakan perusahaan jasa pertambangan) dan Ketua Tim Audit'].forEach((x,i)=>out.push(p((i+1)+'. '+x,{ind:400,after:30})));
  out.push(p(`Rencana audit yang memuat informasi angka nomor 1 (satu) s.d. 9 (sembilan) tersebut di atas ditetapkan secara lengkap pada Formulir Rencana Audit ${co}, mempertimbangkan bahwa program Audit Internal Sistem Manajemen Keselamatan Pertambangan wajib didasarkan pada hasil penilaian risiko pada kegiatan operasional dan hasil penilaian kinerja keselamatan pertambangan dari auditi, dan berikut informasi terkait dari ${co} yang wajib dipertimbangkan auditor dalam penetapan metode dan sampel khususnya sebagai critical point untuk jenis pembuktian primer:`,{before:100,al:AlignmentType.JUSTIFIED}));
  const riskT=()=>{const w=[600,W-600-1500-1300,1500,1300];return tbl([hdr(['No','Kegiatan','Risiko','Nilai Risiko'],w),...(d.topRisk.length?d.topRisk:[{}]).map((x,i)=>row([i+1,x.kegiatan||'',x.kat||'',x.nilai==null?'':x.nilai],w,[{al:CT},{},{al:CT},{al:CT}]))],w)};
  out.push(p(`Data Top Risks Aspek Keselamatan Pertambangan: Periode Audit ${d.thn} (Risk of Present)`,{b:true,before:120,keepNext:true}),riskT(),p('',{after:60}));
  out.push(p(`Data Top Risks Aspek Keselamatan Pertambangan: Rencana Kegiatan ${d.thn} (Risk of Future)`,{b:true,before:120,keepNext:true}),riskT(),p('',{after:60}));
  [['faktor','Faktor Penyebab Dominan',`Data Tren Faktor Penyebab Near Miss, Property Damage, Kejadian Berbahaya, dan/atau Kecelakaan di ${co} pada Periode Audit ${d.thn}`],
   ['lokasi','Lokasi',`Data Tren Lokasi Terjadinya Near Miss, Property Damage, Kejadian Berbahaya, dan/atau Kecelakaan di ${co} pada Periode Audit ${d.thn}`],
   ['kegiatan','Jenis Kegiatan',`Data Tren Jenis Kegiatan terkait Kejadian Near Miss, Property Damage, Kejadian Berbahaya, dan/atau Kecelakaan di ${co} pada Periode Audit ${d.thn}`],
   ['jabatan','Jenis Jabatan',`Data Tren Jenis Jabatan terkait Kejadian Near Miss, Property Damage, Kejadian Berbahaya, dan/atau Kecelakaan di ${co} pada Periode Audit ${d.thn}`],
   ['deviasi','Deviasi Penerapan Keselamatan Pertambangan Hasil Inspeksi',`Data Tren Deviasi Keselamatan Pertambangan berdasarkan Hasil Temuan Inspeksi di ${co} pada Periode Audit ${d.thn}`],
   ['pak','Faktor Penyebab Dominan',`Data Tren Faktor Penyebab Kejadian Akibat Penyakit Tenaga Kerja dan/atau Penyakit Akibat Kerja di ${co} pada Periode Audit ${d.thn}`]
  ].forEach(([k,hd,tt])=>{out.push(p(tt,{b:true,before:120,keepNext:true}),...listT(hd,b.trend[k]||[],'t'))});
  out.push(p(`Data Unjuk Kerja Peralatan Pertambangan ${co} pada Periode Audit ${d.thn}`,{b:true,before:120,keepNext:true}));
  {const w=[600,W-600-1400-1400-1400,1400,1400,1400],pc=v=>v==null||v===''?'':v+'%';out.push(tbl([hdr(['No','Model','Jumlah','PA','MA'],w),...(b.alat.length?b.alat:[{}]).map((x,i)=>row([i+1,x.model||'',x.n==null?'':x.n,pc(x.pa),pc(x.ma)],w,[{al:CT},{},{al:CT},{al:CT},{al:CT}]))],w),p('',{after:60}))}
  out.push(p(`Data Capaian Key Leading Indicator ${co} pada Periode Audit ${d.thn}`,{b:true,before:120,keepNext:true}));
  {const w=[600,W-600-2600,2600];out.push(tbl([hdr(['No','Key Leading Indicator','Status Pencapaian hingga Tanggal Pelaksanaan Audit'],w),...(b.kli.length?b.kli:[{}]).map((x,i)=>row([i+1,x.k||'',x.v==null||x.v===''?'':x.v+'%'],w,[{al:CT},{},{al:CT}]))],w),p('',{after:60}))}
  out.push(p(`Data Audit Internal SMKP ${co} Tahun ${d.thn}`,{b:true,before:120,keepNext:true}));
  {const a=b.auditLalu,w=[600,W-600-3600,3600],pc=v=>v===''||v==null?'':v+'%';out.push(tbl([hdr(['No','Data Audit Internal','Keterangan'],w),
    ...[['Capaian nilai audit',pc(a.nilai)],['Status penyelesaian tindak lanjut audit untuk ketidaksesuaian kategori kritikal',pc(a.kritikal)],['Status penyelesaian tindak lanjut audit untuk ketidaksesuaian kategori mayor',pc(a.mayor)],['Status penyelesaian tindak lanjut audit untuk ketidaksesuaian kategori minor',pc(a.minor)],['Catatan hasil evaluasi dari instansi pembina sektor',a.catatan||'']].map((x,i)=>row([i+1,x[0],x[1]],w,[{al:CT}]))],w),p('',{after:60}))}
  {const jb=(runs,last)=>new Paragraph({alignment:AlignmentType.BOTH,indent:{left:720,hanging:360},spacing:{after:last?120:60,line:276},children:[r('•\t'),...runs]});
   out.push(new Paragraph({alignment:AlignmentType.BOTH,spacing:{before:120,after:80,line:276},keepNext:true,children:[r('Masukan dari Pemangku Kepentingan yang perlu diperhatikan, antara lain namun tidak terbatas kepada:')]}),
    jb([r('Perintah, Larangan, Petunjuk dari Inspektur Tambang yang dituliskan di Buku Tambang')]),
    jb([r('Masukan dari Kegiatan Pembinaan dari Direktorat Teknik dan Lingkungan Mineral dan Batubara, seperti Verifikasi Audit Internal SMKP '+d.thn+', Verifikasi Penilaian Prestasi Pengelolaan Keselamatan Pertambangan '+d.thn+', dan lainnya')]),
    jb([r('Masukan dari Komite Keselamatan Pertambangan')]),
    jb([r('Masukan dari top management '+co)]),
    jb([r('Evaluasi terhadap '),r('Trend',{italics:true}),r(' Pengaduan dari Masyarakat')],true))}
  out.push(p(`Daftar Masukan Pemangku Kepentingan terkait Audit Internal SMKP berdasarkan Komunikasi dan Konsultasi Risiko yang dilakukan ${co} Tahun ${d.thn}`,{b:true,before:120,keepNext:true}),...listT('Masukan dari Pemangku Kepentingan',b.masukan||[],'t'));
  out.push(h2('Penyiapan Dokumen Kerja'),p('Tim Audit Internal Sistem Manajemen Keselamatan Pertambangan menyiapkan dokumen kerja yang diperlukan untuk rujukan dan untuk merekam pelaksanaan audit internal. Dokumen kerja tersebut mencakup hal-hal sebagai berikut:',{al:AlignmentType.JUSTIFIED}));
  [`Rencana sampling yang dimuat pada Formulir Rencana Audit ${co}`,'Kriteria audit yaitu Lampiran II Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019','Perangkat penunjang pengambilan data sesuai kebutuhan audit seperti: daftar pertanyaan wawancara terstruktur, daftar periksa observasi objek audit, kuesioner audit','Formulir pendokumentasian hasil audit, antara lain:'].forEach((x,i)=>out.push(p((i+1)+'. '+x,{ind:400,after:30})));
  ['Formulir kesesuaian audit','Formulir ketidaksesuaian dan tindak lanjut ketidaksesuaian audit','Formulir rekapitulasi ketidaksesuaian','Formulir rencana tindak lanjut audit','Formulir rekomendasi dan peluang untuk perbaikan','Formulir rekaman rapat'].forEach((x,i)=>out.push(p(String.fromCharCode(97+i)+'. '+x,{ind:800,after:30})));
  out.push(h1('PENUTUP'),p(`Berita Acara Hasil Pelaksanaan Tahapan Awal Audit Internal Sistem Manajemen Keselamatan Pertambangan ini dibuat pada tanggal ${d.tglBA||'………………'}, dan diketahui oleh klien audit, tim audit, serta auditor.`,{al:AlignmentType.JUSTIFIED}));
  {const w=[1900,2900,2900,W-7700];const sg=(jab,nama)=>new TableRow({cantSplit:true,height:{value:1500,rule:'atLeast'},children:[c(jab,w[0],{b:true}),c('\n\n'+(nama||'')+'\n(Nama)',w[1],{al:CT}),c('\n\n…………………………\n(Tanda Tangan)',w[2],{al:CT}),c('\n\n'+(d.tglBA||'')+'\n(Tanggal)',w[3],{al:CT})]});
   out.push(tbl([sg('Ketua Tim Audit',d.ketua),sg('Kepala Teknik Tambang',b.ktt)],w))}
  return new Document({styles:{default:{document:{run:{font:F,size:Z}}}},sections:[{properties:{page:{size:A4,margin:M}},footers:{default:stdFooter('Berita Acara Tahap Awal Audit Internal SMKP – '+(d.co||''),A4.width-M.left-M.right,F)},children:out}]})}


// ---- Rencana Audit ----
function rencanaAudit(d){
  const A4={width:11906,height:16838},M=PGM,W=9638,SC=(11906-M.left-M.right)/9638,F='Arial',Z=20,CT=AlignmentType.CENTER;
  const r=(t,o)=>new TextRun(Object.assign({text:String(t==null?'':t),font:F,size:Z},o||{}));
  const p=(t,o)=>{o=o||{};const ls=String(t==null?'':t).split('\n');return new Paragraph({alignment:o.al||AlignmentType.LEFT,keepNext:o.keepNext,pageBreakBefore:!!o.pb,spacing:{before:o.before||0,after:o.after==null?40:o.after,line:o.line||264},
    children:ls.flatMap((l,i)=>[r(l,{bold:o.b||(o.b1&&i===0),size:o.size}),...(i<ls.length-1?[new TextRun({break:1})]:[])])})};
  // sel kegiatan jadwal: judul tebal, nama metode tebal, label "Elemen :" tebal, nomor elemen biasa
  const schP=t=>String(t==null?'':t).split('\n').map((l,i)=>{if(i===0)return new Paragraph({keepNext:true,spacing:{before:0,after:20,line:264},children:[r(l,{bold:true})]});
    const el=/^Elemen\s*:\s*(.*)$/.exec(l);if(el)return new Paragraph({alignment:AlignmentType.LEFT,spacing:{before:0,after:40,line:264},children:[r('Elemen : ',{bold:true}),r(el[1])]});
    const meth=l.length<=50&&!/:/.test(l);return new Paragraph({keepNext:meth,spacing:{before:meth?60:0,after:10,line:264},children:[r(l,{bold:meth})]})});
  const c=(t,w,o)=>{o=o||{};const kids=o.sch?schP(t):(Array.isArray(t)?t:[t]).map(x=>x instanceof Paragraph?x:p(x,{b:o.b,al:o.al,b1:o.b1,keepNext:o.kn}));
    return new TableCell({width:{size:Math.round(w*SC),type:WidthType.DXA},columnSpan:o.span,borders:BR,verticalAlign:VerticalAlign.TOP,margins:{top:40,bottom:40,left:80,right:80},shading:o.fill?{type:ShadingType.CLEAR,fill:o.fill,color:'auto'}:undefined,children:kids})};
  const tb=(rows,w)=>{w=w.map(x=>Math.round(x*SC));return new Table({width:{size:w.reduce((a,b)=>a+b,0),type:WidthType.DXA},columnWidths:w,rows})};
  const tr=(cells,h,sp)=>new TableRow({cantSplit:!sp,tableHeader:!!h,children:cells});
  const list=a=>a.length?a.map((x,i)=>p((a.length>1?(i+1)+'. ':'')+x,{after:20})):[p('-')];
  const out=[p('RENCANA AUDIT',{b:true,al:CT,size:26,after:20}),p('SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN',{b:true,al:CT,size:26,after:160})];
  const w1=[2300,W-2300];const kv=(k,v)=>tr([c(k,w1[0],{b:true}),c(v,w1[1])],false,true);
  const lingkup=d.lingkup.flatMap(g=>[p(g.g,{b:true,after:10}),...g.a.map(x=>p('- '+x,{after:10}))]);
  out.push(tb([kv('Jenis Audit','Audit Internal Sistem Manajemen Keselamatan Pertambangan Mineral dan Batubara'),kv('Kriteria Audit','Lampiran II Keputusan Direktur Jenderal Mineral dan Batubara Nomor 185.K/37.04/DJB/2019'),
   kv('Nama Perusahaan',d.co),kv('Alamat',d.b.alamat||''),kv('Tanggal Pelaksanaan Audit',d.periode),kv('Tujuan Audit',list(d.tujuan)),kv('Ruang Lingkup Audit',lingkup.length?lingkup:[p('-')]),
   kv('Pengecualian',list(d.pengecualian)),kv('Tim Audit',d.tim.length?d.tim.map(x=>p(x[0]+'\t: '+x[1],{after:10})):[p('-')]),
   kv('Dokumentasi Relevan',list(['Manual Sistem Manajemen Keselamatan Pertambangan',...['Kebijakan','Perencanaan','Organisasi dan Personel','Implementasi','Pemantauan, Evaluasi, dan Tindak Lanjut','Dokumentasi','Tinjauan Manajemen dan Peningkatan Kinerja'].map(x=>'Dokumen dan Rekaman Elemen '+x)])),
   kv('Fasilitas',list(['Ruangan (fisik & virtual) untuk rapat pembukaan dan rapat penutupan audit, diskusi dengan auditi (jika diperlukan) serta penyusunan laporan.','Peralatan dan perlengkapan penunjang pelaksanaan audit, termasuk audit lapangan.','Pemandu untuk pelaksanaan kontak dan waktu untuk wawancara, pengaturan kunjungan untuk bagian lokasi atau organisasi tertentu, pemastian bahwa aturan yang terkait dengan prosedur keselamatan dan keamanan di lokasi diketahui dan diperhatikan oleh anggota tim audit, penyaksian audit atas nama auditi, dan pemberian penjelasan atau bantuan dalam pengumpulan informasi.','APD (Safety Helmet, Safety Glasses, Mask, dan Safety Shoes).','Sarana transportasi ke lokasi objek audit.'])),
   kv('Distribusi Laporan',list(d.distribusi))],w1));
  out.push(p('SUSUNAN KEGIATAN PELAKSANAAN AUDIT',{b:true,al:CT,size:24,after:20,pb:1}),p('SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN',{b:true,al:CT,size:24,after:140}));
  const w2=[1700,W-1700-2000,2000],H='D9D9D9';
  const rows=[tr([c('Tanggal / Waktu',w2[0],{b:true,al:CT,fill:H}),c('Fungsi / Area / Departemen / Kegiatan yang akan diaudit (termasuk persyaratan terkait)',w2[1],{b:true,al:CT,fill:H}),c('Auditor',w2[2],{b:true,al:CT,fill:H})],true)];
  if(!d.hari.length)rows.push(tr([c('Belum disusun. Isi tanggal mulai Tahap II lalu gunakan Susun otomatis di web.',W,{span:3})]));
  d.hari.forEach(h=>{rows.push(tr([c(h.label,W,{span:3,b:true,fill:'F2F2F2',kn:true})]));
    if(h.first)rows.push(tr([c('08.00 s.d 09.00',w2[0]),c('Pelaksanaan Rapat Pembukaan',w2[1]),c('Seluruh Anggota Tim',w2[2])]));
    const act=a=>a.forEach(x=>rows.push(tr([c(x.w,w2[0]),c(x.k,w2[1],{sch:true}),c(x.a,w2[2])])));
    act(h.pagi);if(h.pagi.length||h.siang.length)rows.push(tr([c('12.00 s.d 13.00',w2[0]),c('ISHOMA',w2[1]),c('',w2[2])]));act(h.siang);
    if(!h.last)rows.push(tr([c('16.00 s.d 17.00',w2[0]),c('Penyelesaian Audit Hari '+h.h,w2[1]),c('',w2[2])]))});
  out.push(tb(rows,w2));
  out.push(p('METODE DAN SAMPEL AUDIT',{b:true,al:CT,size:24,after:20,pb:1}),p('SISTEM MANAJEMEN KESELAMATAN PERTAMBANGAN',{b:true,al:CT,size:24,after:140}));
  const w3=[800,2400,1700,W-4900],mr=[tr([c('NO',w3[0],{b:true,al:CT,fill:H}),c('KRITERIA',w3[1],{b:true,al:CT,fill:H}),c('METODE AUDIT',w3[2],{b:true,al:CT,fill:H}),c('SAMPEL',w3[3],{b:true,al:CT,fill:H})],true)];
  let el='';
  d.items.forEach(it=>{if(it.el!==el){el=it.el;mr.push(tr([c(el+'   '+String(d.ELN[el]||'').toUpperCase(),W,{span:4,b:true,fill:'F2F2F2'})]))}
    if(it.na||!it.m.length){mr.push(tr([c(it.id,w3[0],{b:true}),c(it.name,w3[1]),c('N/A',w3[2],{al:CT}),c('Tidak berlaku / dikecualikan',w3[3])],false,true));return}
    it.m.forEach((m,i)=>mr.push(tr([c(i===0?it.id:'',w3[0],{b:true}),c(i===0?it.name:'',w3[1]),c(m.m,w3[2]),c(m.sampel,w3[3])],false,true)))});
  out.push(tb(mr,w3));
  out.push(p('Pengesahan Rencana Audit',{b:true,before:240,after:80,keepNext:true}));
  const w4=[1900,2900,2900,W-7700],sg=(j,n)=>new TableRow({cantSplit:true,height:{value:1500,rule:'atLeast'},children:[c(j,w4[0],{b:true}),c('\n\n'+(n||'')+'\n(Nama)',w4[1],{al:CT}),c('\n\n…………………………\n(Tanda Tangan)',w4[2],{al:CT}),c('\n\n'+(d.tglBA||'')+'\n(Tanggal)',w4[3],{al:CT})]});
  out.push(tb([sg('Ketua Tim Audit',d.ketua),sg('Kepala Teknik Tambang',d.ktt)],w4));
  return new Document({styles:{default:{document:{run:{font:F,size:Z}}}},sections:[{properties:{page:{size:A4,margin:M}},footers:{default:stdFooter('Rencana Audit SMKP – '+(d.co||''),A4.width-M.left-M.right,F)},children:out}]})}

const api={rencanaAudit,beritaAcara,laporan,lampiran1,lampiran2,lampiran3,lampiran4,lampiran5,lampiran6,toBlob,toBuffer,fmtTgl};
if(typeof module!=='undefined') module.exports=api; else root.DocGen=api;
})(this);
