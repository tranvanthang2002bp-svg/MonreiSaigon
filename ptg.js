// Đọc file PTG Monrei Saigon (.xlsx/.xlsm) ngay trong trình duyệt, tính bằng chính công thức Excel trong file.
// Khi đổi PTG: chỉ cần tải file Excel mới vào thư mục ptg/ trên GitHub, không cần sửa file này.
(function(root){
'use strict';

/* ---------- tiện ích ---------- */
const noAcc = s => String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/đ/gi,'d').toLowerCase().replace(/\s+/g,' ').trim();
const textOf = v => v&&v.richText ? v.richText.map(r=>r.text).join('') : v;
const serialOf = d => (Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate())-Date.UTC(1899,11,30))/86400000;
const dateOf = s => new Date(Date.UTC(1899,11,30)+Math.round(s)*86400000);
const colNum = s => { let n=0; for(const ch of s) n=n*26+ch.charCodeAt(0)-64; return n; };
const colStr = n => { let s=''; while(n){ const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=(n-m-1)/26; } return s; };
const split = a => { const m=String(a).replace(/\$/g,'').match(/^([A-Z]+)(\d+)$/); return [colNum(m[1]),+m[2]]; };
const range = a => { const m=String(a).replace(/\$/g,'').match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/); return [colNum(m[1]),+m[2],colNum(m[3]),+m[4]]; };
const isFormula = v => v&&typeof v==='object'&&(v.formula!=null||v.sharedFormula!=null);

/* ---------- màu theo theme của file ---------- */
function themeColors(wb){
  const xml=wb._themes&&Object.values(wb._themes)[0], out=[];
  if(xml&&typeof DOMParser!=='undefined'){
    const doc=new DOMParser().parseFromString(xml,'application/xml');
    const cs=doc.getElementsByTagNameNS('*','clrScheme')[0];
    if(cs) for(const el of cs.children){ const c=el.children[0]; out.push(c.getAttribute('lastClr')||c.getAttribute('val')||'000000'); }
  }
  if(!out.length) out.push('000000','FFFFFF','44546A','E7E6E6','4472C4','ED7D31','A5A5A5','FFC000','5B9BD5','70AD47','0563C1','954F72');
  while(out.length<12) out.push('000000');
  [out[0],out[1]]=[out[1],out[0]]; [out[2],out[3]]=[out[3],out[2]];
  return out;
}
function tint(hex,t){
  let [r,g,b]=[0,2,4].map(i=>parseInt(hex.substr(i,2),16)/255);
  const mx=Math.max(r,g,b), mn=Math.min(r,g,b); let h=0,s=0,l=(mx+mn)/2;
  if(mx!==mn){ const d=mx-mn; s=l>.5?d/(2-mx-mn):d/(mx+mn); h = mx===r?(g-b)/d+(g<b?6:0) : mx===g?(b-r)/d+2 : (r-g)/d+4; h/=6; }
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
const fontOf = (f,theme) => { f=f||{}; return [f.name||'Times New Roman', f.size||11, f.bold?1:0, f.italic?1:0, colorOf(f.color,theme,'#000000'), f.underline?1:0]; };

/* ---------- nạp workbook vào HyperFormula ---------- */
function cellContent(cell){
  const v=cell.value;
  if(v==null) return null;
  if(v instanceof Date) return serialOf(v);
  if(typeof v==='object'){
    if(v.formula!=null) return '='+v.formula;
    if(v.sharedFormula!=null) return cell.formula ? '='+cell.formula : null;
    if(v.richText) return "'"+v.richText.map(r=>r.text).join('');
    if(v.error) return null;
    if('result' in v){ const r=v.result; return r instanceof Date ? serialOf(r) : (typeof r==='object'?null:(typeof r==='string'?"'"+r:r)); }
    if(v.text!=null) return "'"+String(v.text);
    return null;
  }
  return typeof v==='string' ? "'"+v : v; // giữ nguyên chữ (vd "08"), không cho tự đổi thành số
}
function sheetArray(ws){
  const out=[];
  ws.eachRow({includeEmpty:false},row=>row.eachCell({includeEmpty:false},cell=>{
    const c=cellContent(cell); if(c==null||c==='') return;
    (out[cell.row-1]||(out[cell.row-1]=[]))[cell.col-1]=c;
  }));
  for(let i=0;i<out.length;i++) if(!out[i]) out[i]=[];
  return out;
}

/* ---------- các phiếu dùng trên web: tìm sheet theo tên ---------- */
// price: cột giá trong giỏ hàng (htls | chuan | som). Ký quỹ: người dùng tự chọn cột giá.
const METHODS=[
  {name:'vay',   key:'vaymb', label:'Vay MB Bank (HTLS)',        sheet:n=>/vay/.test(n)&&/\bmb\b/.test(n), price:'htls', tab:'Vay MB Bank'},
  {name:'chuan', key:'chuan', label:'Tiến độ chuẩn 18 tháng',    sheet:n=>/tien do/.test(n)&&/(chuan|18 thang)/.test(n), price:'chuan', tab:'Tien do chuan'},
  {name:'som',   key:'som50', label:'Thanh toán sớm 50%',        sheet:n=>/som/.test(n)&&/50/.test(n), price:'som', tab:'TT som 50%'},
  {name:'kyquy', key:'kyquy', label:'Ký quỹ',                    sheet:n=>/ky quy/.test(n), price:null, tab:'Ky quy'},
];

/* ---------- tìm ô nhập liệu theo nhãn (không phụ thuộc vị trí cố định) ---------- */
function rowLabel(ws, test, from=1){
  for(let r=from;r<=ws.rowCount;r++) for(const c of [3,2]){ const t=textOf(ws.getCell(r,c).value); if(typeof t==='string'&&test(noAcc(t))) return r; }
  return 0;
}
function analyseSheet(ws){
  const pa=(ws.pageSetup&&ws.pageSetup.printArea||'').split(/[,&]/)[0].replace(/^.*!/,'');
  if(!pa) throw new Error(`sheet ${ws.name} chưa đặt vùng in`);
  const print=range(pa), L=colStr(print[2]); // cột giá trị = cột cuối vùng in
  const at=(name,test)=>{ const r=rowLabel(ws,test); if(!r) throw new Error(`không tìm thấy dòng "${name}" trong sheet ${ws.name}`); return L+r; };
  const I={
    customer:at('Khách hàng',s=>s==='khach hang'),
    date:at('Ngày cọc dự kiến',s=>s.startsWith('ngay coc')),
    code:at('Mã căn hộ',s=>s.startsWith('ma can')),
    gfa:at('Diện tích tim tường',s=>s.startsWith('dien tich tim tuong')),
    nfa:at('Diện tích thông thủy',s=>s.startsWith('dien tich thong thuy')),
    price:at('Tổng giá bán (chưa bao gồm chiết khấu…)',s=>/^tong gia ban \(chua bao gom chiet khau/.test(s)),
    ckBL:at('Không nhận bảo lãnh',s=>s.startsWith('khong nhan bao lanh')),
    gold:at('Tặng 5 chỉ vàng',s=>/^tang .*chi vang/.test(s)),
    net:at('Tổng giá bán chưa bao gồm thuế GTGT và KPBT',s=>s.startsWith('tong gia ban chua bao gom thue')),
    vat:at('Thuế GTGT',s=>/^- ?thue gtgt/.test(s)),
    kpbt:at('KPBT',s=>/^- ?kpbt/.test(s)),
    total:at('Tổng giá bán bao gồm thuế GTGT và KPBT',s=>/^tong gia ban bao gom thue gtgt va kpbt/.test(s)),
  };
  // dòng đặt cọc = dòng ngay dưới tiêu đề "Tiến độ thanh toán"; cột ngày = E, tiền khách đóng = G
  const hd=rowLabel(ws,s=>s==='tien do thanh toan'); if(!hd) throw new Error(`không tìm thấy bảng tiến độ trong sheet ${ws.name}`);
  const row=hd+1, find=re=>{ for(let c=print[0];c<=print[2];c++){ const t=textOf(ws.getCell(hd,c).value); if(typeof t==='string'&&re.test(noAcc(t))) return colStr(c); } throw new Error(`thiếu cột trong bảng tiến độ của sheet ${ws.name}`); };
  I.depDate=find(/^ngay thanh toan \(du kien/)+row; I.deposit=find(/^so tien/)+row;
  // chỗ ghi ngày CSBH và số thứ tự đợt bị trùng trong file CĐT ("Đợt 16" ghi 2 lần)
  const fix={}, r3=rowLabel(ws,s=>s.startsWith('ap dung theo csbh')); if(r3) for(const c of [2,3]) if(/csbh/i.test(String(textOf(ws.getCell(r3,c).value)||''))){ I.csbh=colStr(c)+r3; break; }
  let last=0;
  for(let r=row;r<=print[3];r++){ const v=ws.getCell(r,3).value, t=textOf(v); if(typeof t!=='string') continue;
    const m=t.match(/^(\s*Đợt\s+)(\d+)(?=\s*:)/); if(!m) continue;
    let n=+m[2]; if(n===last){ n++; fix['C'+r]=[m[0],m[1]+n]; } last=n; }
  return {ws, I, print, fix};
}
// mức ưu đãi trong sheet Data
function rates(wb, read){
  for(const w of wb.worksheets) if(noAcc(w.name)==='data') for(let r=1;r<=30;r++) for(let c=1;c<=20;c++){
    const t=textOf(w.getCell(r,c).value); if(typeof t!=='string') continue; const n=noAcc(t);
    if(n==='khong nhan bao lanh') rates.bl=read(w.name,r,c+1); if(/^tang .*chi vang$/.test(n)) rates.gold=read(w.name,r,c+1); }
  const o={ckBL:rates.bl, gold:rates.gold}; delete rates.bl; delete rates.gold;
  if(typeof o.ckBL!=='number'||typeof o.gold!=='number') throw new Error('không đọc được mức ưu đãi trong sheet Data');
  return o;
}

/* ---------- bố cục để dựng ảnh ---------- */
function layout(wb, ws, print, theme){
  const [minc,minr,maxc,maxr]=print, cols=[], rows=[];
  for(let c=minc;c<=maxc;c++) if(!ws.getColumn(c).hidden) cols.push(c);
  for(let r=minr;r<=maxr;r++) if(!ws.getRow(r).hidden) rows.push(r);
  const defW=ws.properties.defaultColWidth||8.43, defH=ws.properties.defaultRowHeight||15;
  const widths=cols.map(c=>Math.round((ws.getColumn(c).width||defW)*7+5));
  const heights=rows.map(r=>Math.round((ws.getRow(r).height||defH)*4/3*10)/10);
  const rowSet=new Set(rows), colSet=new Set(cols), merges={}, covered=new Set();
  for(const m of (ws.model.merges||[])){
    const [c1,r1,c2,r2]=range(m);
    if(r1>maxr||c1>maxc||r2<minr||c2<minc) continue;
    const rs=[], cs=[];
    for(let r=r1;r<=r2;r++) if(rowSet.has(r)) rs.push(r);
    for(let c=c1;c<=Math.min(c2,maxc);c++) if(colSet.has(c)) cs.push(c);
    if(!rs.length||!cs.length) continue;
    merges[rs[0]+':'+cs[0]]={rs:rs.length,cs:cs.length,c2:Math.min(c2,maxc),r1,r2,c1};
    for(const r of rs) for(const c of cs) if(r!==rs[0]||c!==cs[0]) covered.add(r+':'+c);
  }
  const bdOf=(b,side)=>b&&b[side]&&b[side].style?[b[side].style,colorOf(b[side].color,theme,'#000000')]:null;
  const out=rows.map(r=>{
    const line=[];
    for(const c of cols){
      if(covered.has(r+':'+c)) continue;
      const cell=ws.getCell(r,c), al=cell.alignment||{}, b=cell.border||{};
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
      // Ô sát mép phiếu: Excel vẫn vẽ viền do ô bên ngoài vùng in kẻ (vd. cạnh phải của ô = cạnh trái của ô bên phải).
      // Chỉ mượn viền khi ô bên cạnh không có trên phiếu, để không vẽ 1 cạnh 2 lần (viền bị dày).
      const rEnd=mg?mg.r2:r, cEnd=mg?mg.c2:c;
      const nb=[['r',r,cEnd+1,'left',!colSet.has(cEnd+1)],['b',rEnd+1,c,'top',!rowSet.has(rEnd+1)],
                ['l',r,c-1,'right',!colSet.has(c-1)],['t',r-1,c,'bottom',!rowSet.has(r-1)]];
      for(const [k,rr,cc,side,out] of nb) if(out&&!st.bd[k]&&rr>=1&&cc>=1){ const x=bdOf(ws.getCell(rr,cc).border,side); if(x) st.bd[k]=x; }
      const v=cell.value, item={a:cell.address,s:st};
      if(v&&v.richText) item.rt=v.richText.map(x=>({t:x.text,f:fontOf(x.font||cell.font,theme)}));
      line.push(item);
    }
    return line;
  });
  // ảnh (logo) đặt trong vùng in
  const xOf=(col,off)=>{ let x=0; for(let i=0;i<cols.length&&cols[i]<col;i++) x+=widths[i]; return x+off; };
  const yOf=(row,off)=>{ let y=0; for(let i=0;i<rows.length&&rows[i]<row;i++) y+=heights[i]; return y+off; };
  const images=[];
  for(const im of ws.getImages()){
    try{
      const R=im.range, media=wb.getImage(+im.imageId); if(!media||!media.buffer) continue;
      const tc=R.tl.nativeCol+1, tr=R.tl.nativeRow+1; if(tc<minc||tc>maxc||tr<minr||tr>maxr) continue;
      const x=xOf(tc,(R.tl.nativeColOff||0)/9525), y=yOf(tr,(R.tl.nativeRowOff||0)/9525);
      let w,h;
      if(R.br){ w=xOf(R.br.nativeCol+1,(R.br.nativeColOff||0)/9525)-x; h=yOf(R.br.nativeRow+1,(R.br.nativeRowOff||0)/9525)-y; }
      else if(R.ext){ w=R.ext.width; h=R.ext.height; } else continue;
      let bin=''; const u8=new Uint8Array(media.buffer); for(let i=0;i<u8.length;i+=8192) bin+=String.fromCharCode.apply(null,u8.subarray(i,i+8192));
      images.push({x,y,w,h,src:`data:image/${media.extension==='jpg'?'jpeg':media.extension};base64,${btoa(bin)}`});
    }catch(e){}
  }
  return {widths, heights, rows:out, images, addrs:[].concat(...out.map(l=>l.map(i=>i.a)))};
}

/* ---------- làm nổi số quan trọng trên phiếu ---------- */
const BLUE='#00328B', PALE='#DCE8FB';
// Đổi màu phiếu sang xanh Monrei và phóng to các số quan trọng (dùng chung cho ảnh, PDF và Excel).
function restyle(S){
  const {ws,I,lay,print}=S, big=(it,k)=>{ it.s={...it.s,f:[...it.s.f]}; it.s.f[1]=Math.round(it.s.f[1]*k*10)/10; it.s.f[2]=1; it.s.f[4]=BLUE;
    if(it.rt) it.rt=it.rt.map(r=>({t:r.t,f:[r.f[0],Math.round(r.f[1]*k*10)/10,1,r.f[3],BLUE,r.f[5]]})); };
  for(const l of lay.rows) for(const it of l){ const g=(it.s.bg||'').toUpperCase();
    if(g==='#FFC000'){ it.s={...it.s,bg:BLUE,f:[...it.s.f]}; it.s.f[4]='#FFFFFF'; if(it.rt) it.rt.forEach(r=>r.f[4]='#FFFFFF'); }
    else if(g==='#FFFF00') it.s={...it.s,bg:PALE}; }
  const rowNo=a=>+a.match(/\d+/)[0], tr=rowNo(I.total), hd=rowNo(I.deposit)-1, mc=I.deposit.match(/[A-Z]+/)[0], rc=colStr(colNum(mc)-1);
  let first=true;
  lay.rows.forEach((l,i)=>{ if(!l.length) return; const r=rowNo(l[0].a);
    if(r===tr){ lay.heights[i]=Math.round(lay.heights[i]*1.6); for(const it of l){ big(it,1.35); it.s.f[3]=0; it.s.bg=PALE; it.s.v='middle'; } }
    for(const it of l){
      if(it.a===I.code) big(it,1.3);
      if(it.a===I.price||it.a===I.net) big(it,1.12);
      if(it.a===I.ckBL||it.a===I.gold) big(it,1.05);
    }
    if(r>hd&&r<print[3]){ const x=ws.getCell(rc+r).value, dot1=first&&typeof x==='number'; if(dot1) first=false;
      if(typeof x==='number'&&(x>=0.0999||dot1)) for(const it of l) if(it.a===mc+r){ big(it,1.18); it.s.bg=PALE; } else if(it.a===rc+r) big(it,1.05); }
    if(r===print[3]) for(const it of l) if(it.a===mc+r||it.a===I.total.match(/[A-Z]+/)[0]+r){ it.s={...it.s,f:[...it.s.f]}; it.s.f[1]*=1.12; }
  });
}

/* ---------- bộ tính: 1 file PTG = 1 tòa ---------- */
function makeEngine(HF, wb, buf, fileName, csbh){
  const theme=themeColors(wb), data={}; for(const w of wb.worksheets) data[w.name]=sheetArray(w);
  const hf=HF.buildFromSheets(data,{licenseKey:'gpl-v3', dateFormats:['DD/MM/YYYY'], smartRounding:true, precisionRounding:15,
    nullDate:{year:1899,month:12,day:30}, leapYear1900:false});
  const readAt=(name,r,c)=>{ const x=hf.getCellValue({sheet:hf.getSheetId(name),row:r-1,col:c-1}); return x&&typeof x==='object'?(x.value||'#ERR'):x; };
  const R=rates(wb,readAt), S={};
  for(const m of METHODS){
    const ws=wb.worksheets.find(w=>w.state==='visible'&&m.sheet(noAcc(w.name)));
    if(!ws) throw new Error(`file ${fileName} không có sheet ${m.label}`);
    const A=analyseSheet(ws), lay=layout(wb,ws,A.print,theme);
    // sửa số đợt trùng ngay trên chữ định dạng (rich text) của phiếu
    for(const line of lay.rows) for(const it of line) if(A.fix[it.a]&&it.rt){ const [a,b]=A.fix[it.a]; let all=it.rt.map(x=>x.t).join('');
      if(it.rt[0].t.startsWith(a)) it.rt[0].t=b+it.rt[0].t.slice(a.length); else it.rt=[{t:all.replace(a,b),f:it.rt[0].f}]; }
    for(const line of lay.rows) for(const it of line) if(it.a===A.I.csbh) delete it.rt;
    S[m.name]={...A, lay, sid:hf.getSheetId(ws.name)};
    restyle(S[m.name]);
  }
  const addr=(q,a)=>{ const [c,r]=split(a); return {sheet:q.sid,col:c-1,row:r-1}; };
  const read=(q,a)=>{ const x=hf.getCellValue(addr(q,a)); return x&&typeof x==='object' ? (x.value||'#ERR') : x; };
  // inp: {code, price, gfa, nfa, useBL, useGold, deposit, date(serial), customer}
  function set(q,inp){
    hf.batch(()=>{ const W=(a,v)=>hf.setCellContents(addr(q,a),[[v==null||v===''?null:v]]), I=q.I;
      W(I.code,"'"+inp.code); W(I.customer,inp.customer?"'"+inp.customer:null); W(I.gfa,inp.gfa); W(I.nfa,inp.nfa); W(I.price,inp.price);
      W(I.ckBL,inp.useBL?R.ckBL:null); W(I.gold,inp.useGold?R.gold:null);
      W(I.date,inp.date); W(I.depDate,inp.date); W(I.deposit,inp.deposit); });
  }
  const keys=['price','net','vat','kpbt','total'];
  return {
    file:fileName, buf, rates:R, sheets:S,
    totals(m,inp){ const q=S[m]; set(q,inp); return {total:read(q,q.I.total)}; },
    snapshot(m,inp){ const q=S[m]; set(q,inp); const v={};
      for(const a of q.lay.addrs) v[a]=read(q,a);
      for(const a in q.fix) v[a]=String(v[a]).replace(q.fix[a][0],q.fix[a][1]);
      if(q.I.csbh) v[q.I.csbh]='Áp dụng theo CSBH ngày '+csbh;
      for(const k of keys) v['@'+k]=read(q,q.I[k]);
      return v; },
  };
}

/* ---------- định dạng số như Excel (kiểu Mỹ, giống phiếu in) ---------- */
const pad=n=>String(n).padStart(2,'0');
function fmtNum(x, nf){
  if(x===''||x==null) return '';
  if(typeof x==='boolean') return x?'TRUE':'FALSE';
  if(typeof x!=='number') return String(x);
  nf=String(nf||'General');
  if(nf==='@') return String(x);
  if(/%/.test(nf)){ const min=(nf.match(/\.(0+)%/)||['',''])[1].length, dec=Math.max(min, Math.round(x*1000)%10?1:0); return (x*100).toLocaleString('en-US',{minimumFractionDigits:dec,maximumFractionDigits:dec})+'%'; }
  if(/y{2}|d\/m|m-d|dd/i.test(nf)){ const d=dateOf(x); return `${pad(d.getUTCDate())}/${pad(d.getUTCMonth()+1)}/${d.getUTCFullYear()}`; }
  if(/#,##0/.test(nf)){ const r=Math.round(x); if(r===0&&/"-"/.test(nf)) return '-'; const s=Math.abs(r).toLocaleString('en-US'); return r<0 ? (/\(#/.test(nf)?`(${s})`:'-'+s) : s; }
  if(/^0\.0+$/.test(nf)){ const dec=nf.split('.')[1].length; return x.toLocaleString('en-US',{minimumFractionDigits:dec,maximumFractionDigits:dec,useGrouping:false}); }
  if(/^0+$/.test(nf)) return String(Math.round(x)).padStart(nf.length,'0');
  return Number.isInteger(x) ? String(x) : String(+x.toPrecision(10));
}
const esc = s => String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const BW={thin:1,medium:2,thick:3,double:3,hair:1,dotted:1,dashed:1,mediumDashed:2,dashDot:1,mediumDashDot:2,dashDotDot:1,mediumDashDotDot:2,slantDashDot:2};
const BS={double:'double',dotted:'dotted',dashed:'dashed',mediumDashed:'dashed',dashDot:'dashed',mediumDashDot:'dashed',dashDotDot:'dotted',mediumDashDotDot:'dotted',slantDashDot:'dashed'};
function sheetHTML(L, v){
  const W=L.widths, tw=W.reduce((a,b)=>a+b,0);
  let h=`<div class="xlwrap"><div style="position:relative;width:${tw}px"><table class="xl" style="width:${tw}px"><colgroup>${W.map(w=>`<col style="width:${w}px">`).join('')}</colgroup>`;
  L.rows.forEach((row,ri)=>{
    h+=`<tr style="height:${L.heights[ri]}px">`;
    for(const c of row){
      const s=c.s, [,fs,b,i,fc,u]=s.f, val=v[c.a];
      const isAcc=/#,##0/.test(s.nf)&&typeof val==='number';
      const text=fmtNum(val,s.nf);
      let ha=s.h; if(!ha||ha==='general') ha = typeof val==='number' ? 'right' : 'left';
      if(ha==='centerContinuous') ha='center';
      if(isAcc) ha='right';
      const st=[`font-size:${fs}pt`,`text-align:${ha==='justify'||ha==='fill'||ha==='distributed'?'left':ha}`,`vertical-align:${s.v==='center'||s.v==='distributed'||s.v==='justify'?'middle':s.v}`];
      if(b) st.push('font-weight:700'); if(i) st.push('font-style:italic'); if(u) st.push('text-decoration:underline');
      if(fc && fc.toUpperCase()!=='#000000') st.push('color:'+fc);
      if(s.bg) st.push('background:'+s.bg);
      for(const [k,side] of [['l','left'],['r','right'],['t','top'],['b','bottom']]) if(s.bd[k]) st.push(`border-${side}:${BW[s.bd[k][0]]||1}px ${BS[s.bd[k][0]]||'solid'} ${s.bd[k][1]}`);
      if(isAcc) st.push(text==='-'?'padding-right:1.6em':'padding-right:.55em');
      if(s.ind) st.push(`padding-left:${3+s.ind*9}px`);
      const span=(s.cs>1?` colspan="${s.cs}"`:'')+(s.rs>1?` rowspan="${s.rs}"`:'');
      // ô chữ bật Wrap Text: tự xuống dòng trong ô như Excel (số thì giữ 1 dòng)
      const wrap = s.w && (c.rt || typeof val!=='number');
      let inner = wrap?esc(text).replace(/\n/g,'<br>'):`<span class="sp">${esc(text)}</span>`;
      if(c.rt) inner=c.rt.map(r=>{ const [,rs,rb,ri,rc,ru]=r.f;
        return `<span style="font-size:${rs}pt;font-weight:${rb?700:400};font-style:${ri?'italic':'normal'}${ru?';text-decoration:underline':''}${rc&&rc.toUpperCase()!=='#000000'?';color:'+rc:''}">${esc(r.t).replace(/\n/g,'<br>')}</span>`; }).join('');
      h+=`<td${span} class="${wrap?'':'nw'}" style="${st.join(';')}">${inner}</td>`;
    }
    h+='</tr>';
  });
  h+='</table>';
  for(const im of L.images) h+=`<img src="${im.src}" style="position:absolute;left:${im.x}px;top:${im.y}px;width:${im.w}px;height:${im.h}px">`;
  return h+'</div></div>';
}

/* ---------- xuất Excel: ghi giá trị đã tính vào chính mẫu PTG ---------- */
async function exportExcel(ExcelJS, P, quotes){
  const wb=new ExcelJS.Workbook(); await wb.xlsx.load(P.buf.slice(0));
  const made=quotes.map(q=>{
    const S=P.sheets[q.m.name], ws=wb.getWorksheet(S.ws.name), v=q.v;
    ws.eachRow({includeEmpty:true},row=>row.eachCell({includeEmpty:true},(cell,c)=>{
      if(cell.master!==cell) return;
      const out=c>S.print[2]||c<S.print[0]; // ghi chú nội bộ ngoài vùng in
      if(out||(!(cell.address in v)&&isFormula(cell.value))) cell.value=null;
      if(out) cell.style={};
    }));
    for(const a in v){ if(a[0]==='@') continue;
      const cell=ws.getCell(a), x=v[a];
      if(cell.value&&cell.value.richText&&textOf(cell.value)===x) continue; // giữ chữ đậm / màu của mẫu
      const isDate=typeof x==='number' && /y{2}|dd|m\/d|d\/m/i.test(cell.numFmt||'');
      cell.value = isDate ? dateOf(x) : (x===''||x==null?null:x);
      if(isDate) cell.style={...cell.style,numFmt:'dd/mm/yyyy'};
    }
    // màu, cỡ chữ, chiều cao dòng theo mẫu phiếu của web
    const font=f=>({name:f[0],size:f[1],bold:!!f[2],italic:!!f[3],underline:!!f[5],color:{argb:'FF'+f[4].slice(1).toUpperCase()}});
    S.lay.rows.forEach((l,i)=>{ if(!l.length) return;
      if(l[0].a.replace(/\D/g,'')===S.I.total.replace(/\D/g,'')) ws.getRow(+l[0].a.replace(/\D/g,'')).height=S.lay.heights[i]*.75;
      for(const it of l){ const cell=ws.getCell(it.a), st={...cell.style, font:font(it.s.f)};
        if(it.s.bg) st.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF'+it.s.bg.slice(1).toUpperCase()}};
        if(it.s.v==='middle') st.alignment={...cell.alignment,vertical:'middle'};
        cell.style=st;
        if(it.rt) cell.value={richText:it.rt.map(r=>({text:r.t,font:font(r.f)}))}; } });
    ws.dataValidations && (ws.dataValidations.model={});
    return [ws,q.m.tab,S.ws.pageSetup.printArea];
  });
  for(const w of [...wb.worksheets]) if(!made.some(([x])=>x===w)) wb.removeWorksheet(w.id);
  made.forEach(([ws,name,pa])=>{ ws.name=name; ws.state='visible'; 
    // ExcelJS tự thêm $ trước cột, còn $ trước dòng phải tự ghi; 1 phiếu nằm gọn 1 trang
    ws.pageSetup={...ws.pageSetup, printArea:pa.replace(/\$/g,'').replace(/([A-Z]+)(\d+)/g,'$1$$$2'), fitToPage:true, fitToWidth:1, fitToHeight:1}; });
  wb.definedNames && wb.definedNames.model && (wb.definedNames.model=[]);
  wb.views=[{activeTab:0,firstSheet:0,visibility:'visible'}];
  return wb.xlsx.writeBuffer();
}

root.PTGCore={METHODS, makeEngine, sheetHTML, exportExcel, fmtNum, noAcc, serialOf, dateOf, colStr};
})(typeof window!=='undefined'?window:globalThis);
