// Đọc file PTG Excel (.xlsm/.xlsx) ngay trong trình duyệt và dựng mẫu phiếu cho từng phương thức.
// Không cần sửa file này khi đổi PTG: chỉ cần tải file Excel mới vào thư mục ptg/ trên GitHub.
(function(){
const REPO = 'tranvanthang2002bp-svg/Lapura';
const FOLDER = 'ptg';

// Phương thức -> cách nhận ra sheet trong file PTG (theo tên sheet) và cột giá trong giỏ hàng.
const PICK = {
  lusso:[
    {key:'vay', test:n=>/VAY/.test(n), col:'vay'},
    {key:'c18', test:n=>/18 THÁNG/.test(n), col:'vay'},
    {key:'s50', test:n=>/50%/.test(n), col:'vay'},
    {key:'s70', test:n=>/70%/.test(n), col:'vay'},
  ],
  zr:[
    {key:'vp', test:n=>/VAY/.test(n)&&/\bVP\b|VP ?BANK/.test(n), col:'vay'},
    {key:'mb', test:n=>/VAY/.test(n)&&/\bMB\b|MB ?BANK/.test(n), col:'vay'},
    {key:'c18', test:n=>/18 THÁNG/.test(n), col:'chuan'},
    {key:'s70', test:n=>/70%/.test(n), col:'chuan'},
  ],
};
const zoneOfFile = name => { const n=name.normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase();
  if(!/\.xls[xm]$/.test(n)) return null;
  if(/zenia|risa/.test(n)) return 'zr'; if(/lusso/.test(n)) return 'lusso'; return null; };

/* ---------- tìm file PTG mới nhất trong thư mục ptg/ ---------- */
async function findFiles(){
  const api=`https://api.github.com/repos/${REPO}`;
  try{
    const r=await fetch(`${api}/contents/${FOLDER}?ref=main`,{cache:'no-store'});
    if(!r.ok) throw new Error('HTTP '+r.status);
    const list=(await r.json()).filter(f=>f.type==='file'&&zoneOfFile(f.name));
    const out={};
    for(const z of ['lusso','zr']){
      const c=list.filter(f=>zoneOfFile(f.name)===z);
      if(c.length===1) out[z]=c[0];
      else if(c.length>1){ // nhiều file cùng phân khu: lấy file được tải lên gần nhất
        const dated=await Promise.all(c.map(async f=>{
          try{ const x=await (await fetch(`${api}/commits?path=${encodeURIComponent(f.path)}&per_page=1`)).json(); return [Date.parse(x[0].commit.committer.date)||0,f]; }
          catch(e){ return [0,f]; } }));
        dated.sort((a,b)=>b[0]-a[0]); out[z]=dated[0][1];
      }
    }
    try{ localStorage.setItem('ptgFiles',JSON.stringify(out)); }catch(e){}
    return out;
  }catch(e){
    try{ const s=JSON.parse(localStorage.getItem('ptgFiles')||'null'); if(s) return s; }catch(_){}
    throw new Error('không đọc được danh sách file PTG ('+e.message+')');
  }
}

/* ---------- màu ---------- */
function themeColors(wb){
  const xml=wb._themes&&Object.values(wb._themes)[0];
  const out=[];
  if(xml){
    const doc=new DOMParser().parseFromString(xml,'application/xml');
    const cs=doc.getElementsByTagNameNS('*','clrScheme')[0];
    if(cs) for(const el of cs.children){ const c=el.children[0]; out.push(c.getAttribute('lastClr')||c.getAttribute('val')||'000000'); }
  }
  while(out.length<12) out.push('000000');
  [out[0],out[1]]=[out[1],out[0]]; [out[2],out[3]]=[out[3],out[2]];
  return out;
}
function tint(hex,t){
  let [r,g,b]=[0,2,4].map(i=>parseInt(hex.substr(i,2),16)/255);
  const mx=Math.max(r,g,b), mn=Math.min(r,g,b); let h=0,s=0,l=(mx+mn)/2;
  if(mx!==mn){ const d=mx-mn; s=l>.5?d/(2-mx-mn):d/(mx+mn);
    h = mx===r?(g-b)/d+(g<b?6:0) : mx===g?(b-r)/d+2 : (r-g)/d+4; h/=6; }
  l = t<0 ? l*(1+t) : l*(1-t)+t;
  const q=l<.5?l*(1+s):l+s-l*s, p=2*l-q;
  const f=x=>{ x=(x+1)%1; return x<1/6?p+(q-p)*6*x : x<1/2?q : x<2/3?p+(q-p)*(2/3-x)*6 : p; };
  [r,g,b] = s===0 ? [l,l,l] : [f(h+1/3),f(h),f(h-1/3)];
  return [r,g,b].map(x=>Math.round(x*255).toString(16).padStart(2,'0')).join('').toUpperCase();
}
const INDEXED={8:'000000',9:'FFFFFF',10:'FF0000',64:'000000'};
function colorOf(c,theme,def){
  if(!c) return def;
  if(c.argb) return '#'+c.argb.slice(-6);
  if(c.theme!=null){ const b=theme[c.theme]||'000000'; return '#'+(c.tint?tint(b,c.tint):b); }
  if(c.indexed!=null) return '#'+(INDEXED[c.indexed]||'000000');
  return def;
}

/* ---------- dịch công thức Excel sang JS ---------- */
const REF='\\$?[A-Z]{1,2}\\$?\\d+';
const clean=s=>s.replace(/\$/g,'');
function translate(f, data){
  f=f.replace(new RegExp(`VLOOKUP\\((${REF}),Data!([A-Z$0-9:]+),(\\d+),(0|FALSE)\\)`,'g'),(m,k,_r,c)=>`VL(${JSON.stringify(clean(k))},${c})`);
  f=f.replace(new RegExp(`Data!(${REF})`,'g'),(m,a)=>{ const x=data[clean(a)]; return typeof x==='number'?String(x):'0'; });
  f=f.replace(/TEXT\(TODAY\(\),"dd\/mm\/yyyy"\)/g,'TXTTODAY()');
  f=f.replace(new RegExp(`SUM\\((${REF}):(${REF})\\)`,'g'),(m,a,b)=>`SUM(${JSON.stringify(clean(a))},${JSON.stringify(clean(b))})`);
  let out='', i=0;
  const re=new RegExp('^'+REF), reNum=/^\d+(\.\d+)?%/, reFn=/^[A-Za-z_]+\(/;
  while(i<f.length){
    const ch=f[i], rest=f.slice(i);
    if(ch==='"'){ const j=f.indexOf('"',i+1); out+=JSON.stringify(f.slice(i+1,j)); i=j+1; continue; }
    let m=rest.match(re);
    if(m && !/[A-Za-z_]$/.test(out)){ out+=`v("${clean(m[0])}")`; i+=m[0].length; continue; }
    m=rest.match(reNum); if(m){ out+=`(${m[0].slice(0,-1)}/100)`; i+=m[0].length; continue; }
    if(rest.startsWith('<>')){ out+='!='; i+=2; continue; }
    if(rest.startsWith('<=')||rest.startsWith('>=')){ out+=rest.slice(0,2); i+=2; continue; }
    if(ch==='='){ out+='=='; i++; continue; }
    if(ch==='&'){ out+="+''+"; i++; continue; }
    m=rest.match(reFn); if(m){ out+=m[0]; i+=m[0].length; continue; }
    out+=ch; i++;
  }
  return out;
}

/* ---------- ô nhập liệu, tìm theo nhãn ở cột C ---------- */
const LABELS=[
  ['cus',s=>s==='khách hàng'],['dep',s=>s.startsWith('ngày cọc')],['agent',s=>s==='đại lý'],
  ['code',s=>s==='mã căn hộ'],['dt',s=>s.startsWith('diện tích tim tường')],['tt',s=>s.startsWith('diện tích thông thủy')],
  ['base',s=>s.startsWith('tổng giá bán (chưa bao gồm chiết khấu')],['bl',s=>s.includes('không nhận bảo lãnh')],
  ['P',s=>s.startsWith('tổng giá bán chưa bao gồm thuế')],['VAT',s=>s.includes('thuế gtgt (tạm tính)')],
  ['KPBT',s=>s.replace(/^[-\s]+/,'').startsWith('kpbt')],['T',s=>s==='tổng giá bán bao gồm thuế gtgt'],
  ['TT',s=>s==='tổng giá bán bao gồm thuế gtgt và kpbt'],['deposit',s=>s.startsWith('ký thỏa thuận đặt cọc')],
];
const textOf=v=>v&&v.richText?v.richText.map(r=>r.text).join(''):v;
const serial=d=>(Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate())-Date.UTC(1899,11,30))/86400000;
const colNum=s=>{ let n=0; for(const ch of s) n=n*26+ch.charCodeAt(0)-64; return n; };
const colStr=n=>{ let s=''; while(n){ const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=(n-m-1)/26; } return s; };
const range=a=>{ const m=clean(a).match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/); return [colNum(m[1]),+m[2],colNum(m[3]),+m[4]]; };

function fontOf(f,theme){ f=f||{}; return [f.name||'Times New Roman', f.size||11, f.bold?1:0, f.italic?1:0, colorOf(f.color,theme,'#000000'), f.underline?1:0]; }

function buildSheet(ws, data, lookup, theme, col){
  const pa=(ws.pageSetup&&ws.pageSetup.printArea||'').split(/[,&]/)[0].replace(/^.*!/,'');
  const [minc,minr,maxc,maxr] = pa ? range(pa) : [1,1,ws.columnCount,ws.rowCount];
  const cols=[], rows=[];
  for(let c=minc;c<=maxc;c++) if(!ws.getColumn(c).hidden) cols.push(c);
  for(let r=minr;r<=maxr;r++) if(!ws.getRow(r).hidden) rows.push(r);
  const defW=ws.properties.defaultColWidth||8.43, defH=ws.properties.defaultRowHeight||15;
  const widths=cols.map(c=>Math.round((ws.getColumn(c).width||defW)*7+5));
  const heights=rows.map(r=>Math.round((ws.getRow(r).height||defH)*4/3*10)/10);
  const rowSet=new Set(rows), colSet=new Set(cols), merges={}, covered=new Set();
  for(const m of (ws.model.merges||[])){
    const [c1,r1,c2,r2]=range(m);
    if(r1>maxr||c1>maxc) continue;
    const rs=[], cs=[];
    for(let r=r1;r<=r2;r++) if(rowSet.has(r)) rs.push(r);
    for(let c=c1;c<=Math.min(c2,maxc);c++) if(colSet.has(c)) cs.push(c);
    if(!rs.length||!cs.length) continue;
    merges[rs[0]+':'+cs[0]]={rs:rs.length,cs:cs.length,c2:Math.min(c2,maxc),r1,r2,c1};
    for(const r of rs) for(const c of cs) if(r!==rs[0]||c!==cs[0]) covered.add(r+':'+c);
  }
  const formulas={}, texts={};
  ws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},cell=>{
    const v=cell.value, a=cell.address;
    if(v&&typeof v==='object'&&(v.formula||v.sharedFormula)){ const f=cell.formula; if(f) formulas[a]=translate(f,data); }
    else if(typeof v==='number') formulas[a]=String(v);
    else if(v instanceof Date) formulas[a]=String(serial(v));
    else if(v!=null){ const t=textOf(v); if(typeof t==='string') texts[a]=t; }
  }));
  const valcol=colStr(cols[cols.length-1]), inputs={};
  for(let r=minr;r<=maxr;r++){
    const lab=textOf(ws.getCell(r,3).value);
    if(typeof lab!=='string') continue;
    const s=lab.toLowerCase().replace(/\s+/g,' ').trim();
    for(const [k,test] of LABELS) if(!(k in inputs)&&test(s)) inputs[k]=(k==='deposit'?'G':valcol)+r;
  }
  const bdOf=(b,side)=>b&&b[side]&&b[side].style?[b[side].style,colorOf(b[side].color,theme,'#000000')]:null;
  const out=rows.map(r=>{
    const line=[];
    for(const c of cols){
      if(covered.has(r+':'+c)) continue;
      const cell=ws.getCell(r,c), a=cell.address, al=cell.alignment||{}, b=cell.border||{};
      const st={f:fontOf(cell.font,theme), h:al.horizontal||'', v:al.vertical||'bottom', w:al.wrapText?1:0, nf:cell.numFmt||'General', bd:{}};
      if(al.indent) st.ind=al.indent;
      const fl=cell.fill; if(fl&&fl.type==='pattern'&&fl.pattern==='solid'){ const x=colorOf(fl.fgColor,theme); if(x) st.bg=x; }
      for(const [k,side] of [['l','left'],['r','right'],['t','top'],['b','bottom']]){ const x=bdOf(b,side); if(x) st.bd[k]=x; }
      const mg=merges[r+':'+c];
      if(mg){
        const rb=bdOf(ws.getCell(mg.r1,mg.c2).border,'right'); if(rb) st.bd.r=rb;
        const bb=bdOf(ws.getCell(mg.r2,mg.c1).border,'bottom'); if(bb) st.bd.b=bb;
        st.cs=mg.cs; st.rs=mg.rs;
      }
      const v=cell.value, item={a,s:st};
      if(v&&typeof v==='object'&&(v.formula||v.sharedFormula)||typeof v==='number'||v instanceof Date) item.x=1;
      else if(v&&v.richText) item.rt=v.richText.map(x=>({t:x.text,f:fontOf(x.font||cell.font,theme)}));
      else if(v!=null) item.t=String(v);
      line.push(item);
    }
    return line;
  });
  return {sheet:ws.name, col, widths, heights, rows:out, formulas, texts, inputs, valcol, lookup};
}

async function loadZone(zone, file){
  const r=await fetch(`${FOLDER}/${encodeURIComponent(file.name)}?v=${file.sha||Date.now()}`);
  if(!r.ok) throw new Error(`không tải được ${file.name}`);
  const buf=await r.arrayBuffer();
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(buf.slice(0));
  const theme=themeColors(wb);
  const dws=wb.getWorksheet('Data'), data={}, lookup={};
  if(dws){
    dws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},c=>{ const v=c.value; data[c.address]=v&&v.result!==undefined?v.result:v; }));
    for(let r=1;r<=dws.rowCount;r++){ const k=textOf(dws.getCell(r,2).value);
      if(typeof k==='string'){ lookup[k.trim()]=[2,3,4,5,6,7].map(c=>{ const v=dws.getCell(r,c).value; return v&&v.result!==undefined?v.result:v; }); } }
  }
  const sheets=wb.worksheets.filter(w=>w.name!=='Data');
  const tpl={};
  for(const p of PICK[zone]){
    const ws = sheets.find(w=>w.state==='visible'&&p.test(w.name.toUpperCase())) || sheets.find(w=>p.test(w.name.toUpperCase()));
    if(!ws) throw new Error(`file ${file.name} không có sheet cho phương thức "${p.key}"`);
    tpl[p.key]=buildSheet(ws,data,lookup,theme,p.col);
  }
  tpl._file=file.name; tpl._buf=buf;
  return tpl;
}

window.loadPTG = async function(){
  const files=await findFiles();
  const out={};
  for(const z of ['lusso','zr']){
    if(!files[z]) throw new Error(`chưa có file PTG ${z==='lusso'?'Lusso':'Zenia & Risa'} trong thư mục ${FOLDER}/`);
    out[z]=await loadZone(z,files[z]);
  }
  return out;
};
})();
