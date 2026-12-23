/* ================================================================
   DSSV DÙNG CHUNG
   Trang chủ là chỗ duy nhất cần tải DSSV. Dữ liệu lưu trong trình duyệt
   (IndexedDB "dssv", kho "kv"), không gửi đi đâu:
     meta      {at, src, n, cols}          bản đang dùng, at là số phiên bản
     db        {at, src, cols, students}   students: [{mssv, x:[giá trị theo cols]}]
     prev      bản liền trước, để hoàn tác
     app:<tên> phiên bản mà app đó đang dùng (app tự ghi)
   SHCD và BCS tự nhận khi mở hoặc quay lại tab; Kỷ luật đọc thẳng từ đây.
   ================================================================ */
(()=>{
/* ---- đọc file bảng tính (giống quan-ly-bcs.html) ---- */
function parseTable(txt){
  txt=txt.replace(/^\ufeff/,"");const f=txt.split(/\r?\n/)[0]||"";
  const d=f.includes("\t")?"\t":f.includes(";")?";":",";
  const rows=[];let row=[],cur="",q=false;
  for(let i=0;i<txt.length;i++){const c=txt[i];
    if(q){if(c=='"'){if(txt[i+1]=='"'){cur+='"';i++}else q=false}else cur+=c}
    else if(c=='"')q=true;
    else if(c==d){row.push(cur);cur=""}
    else if(c=="\n"||c=="\r"){if(c=="\r"&&txt[i+1]=="\n")i++;row.push(cur);rows.push(row);row=[];cur=""}
    else cur+=c}
  if(cur||row.length){row.push(cur);rows.push(row)}
  return rows.map(r=>r.map(x=>x.trim())).filter(r=>r.some(x=>x));
}
const ux=s=>s.replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&#(\d+);/g,(_,c)=>String.fromCharCode(c)).replace(/&amp;/g,"&");
async function unzip(buf){
  const v=new DataView(buf),u=new Uint8Array(buf),F={},td=new TextDecoder();
  let e=buf.byteLength-22;while(e>=0&&v.getUint32(e,true)!==0x06054b50)e--;
  if(e<0)throw new Error("zip");
  let n=v.getUint16(e+10,true),p=v.getUint32(e+16,true);
  for(let i=0;i<n;i++){const nl=v.getUint16(p+28,true);
    F[td.decode(u.subarray(p+46,p+46+nl))]={m:v.getUint16(p+10,true),cs:v.getUint32(p+20,true),lo:v.getUint32(p+42,true)};
    p+=46+nl+v.getUint16(p+30,true)+v.getUint16(p+32,true)}
  const getB=async k=>{const f=F[k];if(!f)return null;
    const st=f.lo+30+v.getUint16(f.lo+26,true)+v.getUint16(f.lo+28,true),d=u.subarray(st,st+f.cs);
    return f.m==0?d.slice():new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer())};
  return{names:Object.keys(F),getB,get:async k=>{const b=await getB(k);return b==null?null:td.decode(b)}};
}
async function xlsxSheets(z){
  const wb=await z.get("xl/workbook.xml"),rl=await z.get("xl/_rels/workbook.xml.rels")||"",out=[];
  for(const m of (wb||"").matchAll(/<(?:\w+:)?sheet\b([^>]*)\/?>/g)){
    const a=m[1],name=ux((a.match(/\bname="([^"]*)"/)||[])[1]||""),id=(a.match(/\s(?:\w+:)id="([^"]+)"/)||[])[1];
    const rel=[...rl.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map(x=>x[0]).find(x=>new RegExp('\\bId="'+id+'"').test(x));
    const tg=rel&&(rel.match(/\bTarget="([^"]+)"/)||[])[1];if(!tg)continue;
    const path=tg.startsWith("/")?tg.slice(1):"xl/"+tg.replace(/^\.\//,"");if(z.names.includes(path))out.push({name,path})}
  return out;
}
async function sharedStr(z){const ss=[],sx=await z.get("xl/sharedStrings.xml");if(sx)for(const m of sx.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g))ss.push(ux([...(m[1]||"").replace(/<rPh[\s\S]*?<\/rPh>/g,"").matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x=>x[1]).join("")));return ss}
const colI=L=>{let c=0;for(const ch of L)c=c*26+ch.charCodeAt(0)-64;return c-1};
function sheetRows(xml,ss){
  const rows=[];
  for(const rm of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)){
    const r=+((rm[1].match(/\br="(\d+)"/)||[])[1]||0),cells=new Map();let nx=0;
    for(const c of (rm[2]||"").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){
      const at=c[1],ref=(at.match(/\br="([A-Z]+)\d*"/)||[])[1],t=(at.match(/\bt="(\w+)"/)||[])[1],b=c[2]||"",col=ref?colI(ref):nx;nx=col+1;
      let val;if(t=="s")val=ss[+((b.match(/<v>(.*?)<\/v>/)||[])[1])]||"";else if(t=="inlineStr")val=ux([...b.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x=>x[1]).join(""));else val=ux((b.match(/<v>([\s\S]*?)<\/v>/)||[])[1]||"");
      val=val.replace(/[\t\r\n]+/g," ").trim();if(val)cells.set(col,val)}
    rows.push({r,cells})}
  return rows;
}
const xe=v=>String(v).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
function readXls(buf){
  const u=new Uint8Array(buf),dv=new DataView(buf),u16=o=>dv.getUint16(o,true),u32=o=>dv.getUint32(o,true),i32=o=>dv.getInt32(o,true);
  const ss=1<<u16(30),mss=1<<u16(32),nFat=u32(44),dir0=u32(48),cut=u32(56),mf0=u32(60),nMf=u32(64);let difat=u32(68),nDif=u32(72);
  const so=s=>512+s*ss,fatSecs=[];for(let i=0;i<109&&fatSecs.length<nFat;i++){const v=u32(76+i*4);if(v<0xFFFFFFFA)fatSecs.push(v)}
  while(nDif-->0&&difat<0xFFFFFFFA&&fatSecs.length<nFat){const o=so(difat);for(let i=0;i<ss/4-1&&fatSecs.length<nFat;i++){const v=u32(o+i*4);if(v<0xFFFFFFFA)fatSecs.push(v)}difat=u32(o+ss-4)}
  const fat=[];fatSecs.forEach(s=>{const o=so(s);for(let i=0;i<ss/4;i++)fat.push(u32(o+i*4))});
  const chain=(s,F)=>{const out=[];let g=0;while(s<0xFFFFFFFA&&g++<1e7){out.push(s);s=F[s]}return out};
  const readBig=(s,size)=>{const c=chain(s,fat),out=new Uint8Array(c.length*ss);c.forEach((x,i)=>out.set(u.subarray(so(x),so(x)+ss),i*ss));return size==null?out:out.subarray(0,size)};
  const dir=readBig(dir0),dd=new DataView(dir.buffer,dir.byteOffset,dir.byteLength),ents=[];
  for(let o=0;o+128<=dir.length;o+=128){const nl=dd.getUint16(o+64,true);if(!nl)continue;let name="";for(let i=0;i<nl/2-1;i++)name+=String.fromCharCode(dd.getUint16(o+i*2,true));ents.push({name,type:dir[o+66],start:dd.getUint32(o+116,true),size:dd.getUint32(o+120,true)})}
  const root=ents.find(e=>e.type==5),wb=ents.find(e=>/^(workbook|book)$/i.test(e.name));if(!wb)throw new Error("File .xls không có dữ liệu bảng tính (Workbook).");
  let data;if(wb.size<cut&&root){const mini=readBig(root.start,root.size),mfat=[];chain(mf0,fat).slice(0,nMf).forEach(s=>{const o=so(s);for(let i=0;i<ss/4;i++)mfat.push(u32(o+i*4))});
    const c=chain(wb.start,mfat);data=new Uint8Array(c.length*mss);c.forEach((x,i)=>data.set(mini.subarray(x*mss,x*mss+mss),i*mss));data=data.subarray(0,wb.size)}else data=readBig(wb.start,wb.size);
  return biff(data);
}
function biff(d){
  const v=new DataView(d.buffer,d.byteOffset,d.byteLength),u16=o=>v.getUint16(o,true),u32=o=>v.getUint32(o,true),dec16=new TextDecoder("utf-16le"),dec8=new TextDecoder("windows-1252");
  const recs=[];for(let o=0;o+4<=d.length;){const t=u16(o),n=u16(o+2);recs.push({t,o:o+4,n});o+=4+n}
  const str=(o,cch,hi)=>hi?dec16.decode(d.subarray(o,o+cch*2)):dec8.decode(d.subarray(o,o+cch));
  if(recs.some(r=>r.t==0x2F))throw new Error("File .xls đang đặt mật khẩu. Mở bằng Excel, bỏ mật khẩu rồi lưu lại.");
  const sheets=[],sst=[];
  recs.forEach((r,i)=>{if(r.t==0x85){const pos=u32(r.o),typ=d[r.o+5],cch=d[r.o+6],fl=d[r.o+7];if(typ==0)sheets.push({name:str(r.o+8,cch,fl&1),pos})}
    else if(r.t==0xFC){const segs=[[r.o,r.o+r.n]];for(let j=i+1;j<recs.length&&recs[j].t==0x3C;j++)segs.push([recs[j].o,recs[j].o+recs[j].n]);
      let si=0,p=segs[0][0]+8;const tot=u32(r.o+4),adv=()=>{if(p>=segs[si][1]&&si<segs.length-1){si++;p=segs[si][0]}};
      const rd16=()=>{adv();const x=u16(p);p+=2;return x},rd32=()=>{adv();const x=u32(p);p+=4;return x},rd8=()=>{adv();return d[p++]};
      const skip=n=>{while(n>0){adv();const k=Math.min(n,segs[si][1]-p);p+=k;n-=k;if(k<=0&&si>=segs.length-1)break}};
      for(let k=0;k<tot;k++){if(si>=segs.length-1&&p>=segs[si][1])break;const cch=rd16();let fl=rd8();const runs=fl&8?rd16():0,ext=fl&4?rd32():0;let s="",left=cch;
        while(left>0){if(p>=segs[si][1]){if(si>=segs.length-1)break;si++;p=segs[si][0];fl=d[p++]}const hi=fl&1,can=Math.min(left,Math.floor((segs[si][1]-p)/(hi?2:1)));s+=str(p,can,hi);p+=can*(hi?2:1);left-=can;if(can==0&&left>0&&p<segs[si][1])break}
        skip(runs*4);skip(ext);sst.push(s)}}});
  const rk=x=>{let n;if(x&2)n=x>>2;else{const b=new DataView(new ArrayBuffer(8));b.setUint32(4,x&0xFFFFFFFC,true);n=b.getFloat64(0,true)}return x&1?n/100:n};
  const fmt=n=>Number.isInteger(n)?String(n):String(Math.round(n*1e10)/1e10);
  return sheets.map(sh=>{
    const rows=[],set=(r,c,val)=>{(rows[r]||(rows[r]=[]))[c]=val};let i=recs.findIndex(r=>r.o-4==sh.pos),pend=null;if(i<0)return{name:sh.name,rows:[]};
    for(i++;i<recs.length&&recs[i].t!=0x0A;i++){const r=recs[i],o=r.o;
      if(r.t==0xFD)set(u16(o),u16(o+2),sst[u32(o+6)]??"");
      else if(r.t==0x203)set(u16(o),u16(o+2),fmt(v.getFloat64(o+6,true)));
      else if(r.t==0x27E)set(u16(o),u16(o+2),fmt(rk(u32(o+6))));
      else if(r.t==0xBD){const row=u16(o),c0=u16(o+2),n=(r.n-6)/6;for(let k=0;k<n;k++)set(row,c0+k,fmt(rk(u32(o+4+k*6+2))))}
      else if(r.t==0x204){const cch=u16(o+6),fl=d[o+8];set(u16(o),u16(o+2),str(o+9,cch,fl&1))}
      else if(r.t==0x06){const row=u16(o),col=u16(o+2);if(u16(o+12)==0xFFFF){const k=d[o+6];if(k==0)pend=[row,col];else if(k==1)set(row,col,d[o+8]?"TRUE":"FALSE")}else set(row,col,fmt(v.getFloat64(o+6,true)))}
      else if(r.t==0x207&&pend){const cch=u16(o),fl=d[o+2];set(pend[0],pend[1],str(o+3,cch,fl&1));pend=null}
      else if(r.t==0x205&&!d[o+7])set(u16(o),u16(o+2),d[o+6]?"TRUE":"FALSE")}
    return{name:sh.name,rows:Array.from(rows,r=>Array.from(r||[],x=>x??""))}});
}
function htmlBook(txt){const doc=new DOMParser().parseFromString(txt,"text/html");return[...doc.querySelectorAll("table")].map((tb,i)=>({name:"Bảng "+(i+1),rows:[...tb.rows].map(tr=>{const a=[];[...tr.cells].forEach(c=>{a.push(c.textContent.replace(/\s+/g," ").trim());for(let k=1;k<(c.colSpan||1);k++)a.push("")});return a})})).filter(b=>b.rows.length)}
function xml03Book(txt){const doc=new DOMParser().parseFromString(txt,"application/xml"),L=x=>x.localName;return[...doc.getElementsByTagNameNS("*","Worksheet")].map(ws=>{const rows=[];[...ws.getElementsByTagNameNS("*","Row")].forEach(r=>{const a=[];let c=0;[...r.children].filter(x=>L(x)=="Cell").forEach(cell=>{const ix=cell.getAttribute("ss:Index")||cell.getAttributeNS("urn:schemas-microsoft-com:office:spreadsheet","Index");if(ix)c=+ix-1;const dta=[...cell.children].find(x=>L(x)=="Data");a[c]=dta?dta.textContent.trim():"";c++});rows.push(Array.from(a,x=>x??""))});return{name:ws.getAttribute("ss:Name")||"Sheet",rows}})}
const colN=i=>{let s="";i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s};
async function openBook(f){
  const buf=await f.arrayBuffer(),u=new Uint8Array(buf);
  if(u[0]==0x50&&u[1]==0x4B){const z=await unzip(buf);return{z,sh:await xlsxSheets(z),ss:await sharedStr(z)}}
  let books;
  if(u[0]==0xD0&&u[1]==0xCF&&u[2]==0x11&&u[3]==0xE0)books=readXls(buf);
  else{const txt=new TextDecoder(u[0]==0xFF&&u[1]==0xFE?"utf-16le":"utf-8").decode(u);
    if(/urn:schemas-microsoft-com:office:spreadsheet/.test(txt.slice(0,3000)))books=xml03Book(txt);
    else if(/<table/i.test(txt))books=htmlBook(txt);else books=[{name:f.name,rows:parseTable(txt)}]}
  if(!books.length)throw new Error("Không đọc được bảng nào trong file.");
  const toXml=rows=>rows.map((r,ri)=>`<row r="${ri+1}">`+r.map((x,ci)=>x===""||x==null?"":`<c r="${colN(ci)}${ri+1}" t="inlineStr"><is><t>${xe(x)}</t></is></c>`).join("")+"</row>").join("");
  const sh=books.map((b,i)=>({name:b.name,path:"s"+i}));
  return{z:{names:sh.map(s=>s.path),get:async p=>{const b=books[+String(p).slice(1)];return b?toXml(b.rows):null}},sh,ss:[]};
}
/* ---- lưu trữ ---- */
const openShared=()=>new Promise((res,rej)=>{const r=indexedDB.open("dssv",1);r.onupgradeneeded=()=>r.result.createObjectStore("kv");r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)});
async function get(...keys){const d=await openShared();try{return await Promise.all(keys.map(k=>new Promise((res,rej)=>{const q=d.transaction("kv").objectStore("kv").get(k);q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error)})))}finally{d.close()}}
async function put(o){const d=await openShared();try{await new Promise((res,rej)=>{const t=d.transaction("kv","readwrite"),s=t.objectStore("kv");for(const k in o)s.put(o[k],k);t.oncomplete=()=>res();t.onabort=t.onerror=()=>rej(t.error||new Error("không lưu được vào trình duyệt"))})}finally{d.close()}}
const hasDb=async n=>!indexedDB.databases||(await indexedDB.databases()).some(x=>x.name==n);
async function readShcd(){
  if(!indexedDB.databases||!await hasDb("shcd"))return null;
  const s=await new Promise(res=>{const r=indexedDB.open("shcd");r.onsuccess=()=>{const d=r.result,end=v=>{d.close();res(v)};try{const q=d.transaction("kv").objectStore("kv").get("db");q.onsuccess=()=>end(q.result||null);q.onerror=()=>end(null)}catch(e){end(null)}};r.onerror=()=>res(null)});
  if(!s||!(s.students||[]).length||!(s.cols||[]).length)return null;
  const cols=s.cols.slice(),noK=!cols.some(c=>["khoa hoc","ma khoa","khoa"].includes(nm(c)))&&s.students.some(x=>x.khoa);
  if(noK)cols.push("Khóa học");
  return{cols,students:s.students.map(x=>{const v=s.cols.map((_,i)=>(x.x||[])[i]||"");if(noK)v.push(x.khoa||"");return{mssv:x.mssv,x:v}}),src:"App SHCD học bù"};
}
/* Bản mới nhất trên máy này: kho chung, hoặc SHCD nếu SHCD vừa nhận bản mới hơn từ file đồng bộ */
async function newest(){
  const[db,a]=await get("db","app:shcd");
  if(db&&!(a&&a.at>db.at))return db;
  return await readShcd()||db||null;
}

/* ---- đọc và ghép ---- */
const nm=s=>String(s??"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/đ/gi,"d").replace(/\s+/g," ").trim().toLowerCase();
const IDS=["masv","mssv","ma sv","ma so sinh vien","ma sinh vien"];
const idIdx=r=>{const h=r.map(nm);for(const k of IDS){const i=h.indexOf(k);if(i>=0)return i}return -1};
const cleanId=v=>{v=String(v??"").trim();if(/^\d+(\.\d+)?E\+?\d+$/i.test(v))v=String(Math.round(Number(v)));return v.replace(/\.0+$/,"").toUpperCase()};
async function readFile(f){
  const{z,sh,ss}=await openBook(f);
  for(const s of sh){
    const rows=sheetRows(await z.get(s.path),ss).map(r=>{const a=[];r.cells.forEach((v,c)=>{a[c]=v});return Array.from(a,x=>x||"")});
    for(let i=0;i<Math.min(rows.length,12);i++){const iM=idIdx(rows[i]);if(iM<0)continue;
      const body=rows.slice(i+1),w=Math.max(rows[i].length,...[0].concat(body.slice(0,50).map(r=>r.length))),seen={};
      const cols=Array.from({length:w},(_,c)=>{let n=rows[i][c]||"(cột)";if(c==iM&&!["masv","mssv"].includes(nm(n)))n="MASV";seen[n]=(seen[n]||0)+1;return seen[n]>1?`${n} (${seen[n]})`:n});
      const M=new Map();body.forEach(r=>{const m=cleanId(r[iM]);if(!/^(?=.*\d)[A-Z0-9]{5,}$/.test(m))return;const x=cols.map((_,c)=>r[c]||"");x[iM]=m;M.set(m,{mssv:m,x})});
      if(M.size)return{cols,students:[...M.values()]}}
  }
  throw new Error('không thấy cột "MASV" hoặc "MSSV" có dữ liệu trong file.');
}
/* File mới quyết định bộ cột; sinh viên cũ không có trong file được giữ lại */
const SAME=[["ma lop sv","lop sv"],["khoa hoc","ma khoa","khoa"],["tinh trang","tinh trang 1"],["ho va ten","ho ten"],["dien thoai di dong","dien thoai","sdt"],["cmnd","cccd"]];
/* Với mỗi cột của file mới: lấy giá trị sinh viên cũ từ đâu, kể cả khi hai file đặt tên cột khác nhau */
function colMap(old,nw){
  const oh=old.cols.map(nm),nh=nw.cols.map(nm),iM=idIdx(nw.cols),used=new Set();
  const at=k=>oh.indexOf(k),mark=i=>{used.add(i);return i};
  const src=nw.cols.map((c,j)=>{
    if(j==iM)return(x,m)=>m;
    let i=old.cols.indexOf(c);
    if(i<0){const g=SAME.find(a=>a.includes(nh[j]));if(g)i=g.map(k=>nh.includes(k)?-1:at(k)).find(k=>k>=0)??-1}
    if(i>=0){mark(i);return x=>x[i]||""}
    const full=Math.max(at("ho va ten"),at("ho ten")),ho=at("ho"),ten=at("ten");
    if(["ho va ten","ho ten"].includes(nh[j])&&ho>=0&&ten>=0){mark(ho);mark(ten);return x=>((x[ho]||"")+" "+(x[ten]||"")).trim()}
    if(full>=0&&nh.includes("ho")&&nh.includes("ten")){
      if(nh[j]=="ho"){mark(full);return x=>(x[full]||"").trim().split(/\s+/).slice(0,-1).join(" ")}
      if(nh[j]=="ten"){mark(full);return x=>(x[full]||"").trim().split(/\s+/).pop()}}
    return()=>""});
  return{src,used};
}
function merge(old,nw){
  const{src}=colMap(old,nw),re=(x,m)=>src.map(f=>f(x,m));
  const O=new Map(old.students.map(s=>[s.mssv,re(s.x||[],s.mssv)])),N=new Map(nw.students.map(s=>[s.mssv,s.x]));let add=0,chg=0;
  N.forEach((x,m)=>{const o=O.get(m);if(!o)add++;else if(o.join("\t")!==x.join("\t"))chg++});
  const students=[];O.forEach((x,m)=>students.push({mssv:m,x:N.get(m)||x}));N.forEach((x,m)=>{if(!O.has(m))students.push({mssv:m,x})});
  return{cols:nw.cols,students,add,chg,same:N.size-add-chg,kept:students.length-N.size};
}
const lostCols=(old,nw)=>{const{used}=colMap(old,nw);return old.cols.filter((c,i)=>!used.has(i)&&!IDS.includes(nm(c))&&!/^\(cột\)/.test(c)&&old.students.some(s=>(s.x||[])[i]))};
const NEED=[["họ tên",["ho va ten","ho ten","ten"]],["lớp",["ma lop sv","lop sv"]],["khóa",["khoa hoc","ma khoa","khoa"]],["tình trạng",["tinh trang","tinh trang 1"]]];
const lacks=cols=>{const h=cols.map(nm);return NEED.filter(([,a])=>!a.some(k=>h.includes(k))).map(x=>x[0])};
async function publish(d,src){
  const[cur]=await get("db"),at=Math.max(Date.now(),(cur?cur.at:0)+1);
  const o={db:{at,src,cols:d.cols,students:d.students},meta:{at,src,n:d.students.length,cols:d.cols.length}};
  if(cur)o.prev=cur;await put(o);
  try{navigator.storage&&navigator.storage.persist&&navigator.storage.persist()}catch(e){}
}

/* ---- giao diện ---- */
const box=document.getElementById("dssv"),$=s=>box.querySelector(s),vn=n=>n.toLocaleString("vi-VN"),E=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
box.innerHTML=`<h2><span id="dsTitle">Dữ liệu sinh viên (DSSV) dùng chung</span><button class="dsx" id="dsX">Đóng ✕</button></h2><div class="ds">
<p id="dsInfo">Đang xem dữ liệu…</p><div class="chips" id="dsApps"></div>
<div class="dsbar"><input type="file" id="dsFile" accept=".xlsx,.xlsm,.xls,.csv,.txt,.tsv" aria-label="Chọn file DSSV">
<select id="dsMode" aria-label="Cách cập nhật"><option value="merge">Ghép theo MSSV (giữ sinh viên cũ)</option><option value="replace">Thay toàn bộ danh sách</option></select>
<button class="btn" id="dsGo">Cập nhật DSSV</button><button class="lk" id="dsShcd" hidden>Dùng bản đang có trong SHCD</button><button class="lk" id="dsUndo" hidden>Hoàn tác lần cập nhật gần nhất</button></div>
<p class="dsmsg" id="dsMsg" role="status"></p>
<p class="dsnote">Tải file xuất từ hệ thống quản lý sinh viên, giữ nguyên các cột. Chỉ cần làm ở đây một lần, SHCD, Quản lý BCS và Kỷ luật tự dùng bản này.</p></div>`;
/* mở từ nút trên thanh đầu trang, hoặc từ link index.html#dssv trong các app */
const opener=document.getElementById("dsOpen"),open=()=>{if(!box.open)box.showModal()},fromHash=()=>{if(location.hash=="#dssv"){history.replaceState(null,"",location.pathname+location.search);open()}};
opener.onclick=open;$("#dsX").onclick=()=>box.close();
box.addEventListener("mousedown",e=>{if(e.target==box)box.close()});
window.addEventListener("hashchange",fromHash);fromHash();
const say=(t,bad)=>{const m=$("#dsMsg");m.textContent=t;m.classList.toggle("bad",!!bad)};
async function refresh(){
  const[m,prev,s,b]=await get("meta","prev","app:shcd","app:bcs");
  const newer=s&&s.at>(m?m.at:0);
  $("#dsInfo").innerHTML=m?`Đang có <b>${vn(m.n)}</b> sinh viên, ${m.cols} cột. Nguồn: ${E(m.src)}, cập nhật lúc <b>${new Date(m.at).toLocaleString("vi-VN")}</b>.`+(newer?" App SHCD đang có bản mới hơn (từ file đồng bộ).":""):"Chưa có DSSV dùng chung trên trình duyệt này.";
  opener.innerHTML="Cập nhật DSSV"+`<small>${m?`${vn(m.n)} SV · ${new Date(m.at).toLocaleDateString("vi-VN")}`:"Chưa có dữ liệu"}</small>`;
  const chip=(n,a)=>{const ok=a&&a.at>=m.at;return `<span class="chip${ok?" ok":""}">${n}: ${ok?"đã nhận bản này":"tự nhận khi mở"}</span>`};
  $("#dsApps").innerHTML=m?chip("SHCD",s)+chip("Quản lý BCS",b)+'<span class="chip ok">Kỷ luật: đọc trực tiếp</span>':"";
  $("#dsShcd").hidden=!(newer||!m&&indexedDB.databases&&await hasDb("shcd"));$("#dsUndo").hidden=!prev;
}
async function run(fn){
  const bs=box.querySelectorAll("button");bs.forEach(b=>b.disabled=true);
  try{await fn();await refresh()}catch(e){say("Chưa cập nhật được: "+(e&&e.message||e),true)}
  finally{bs.forEach(b=>b.disabled=false)}
}
$("#dsGo").onclick=()=>run(async()=>{
  const f=$("#dsFile").files[0];if(!f)return say("Chọn file DSSV trước.",true);
  say("Đang đọc file… (file lớn có thể mất vài chục giây)");await new Promise(r=>setTimeout(r,30));
  const nw=await readFile(f),old=await newest(),rep=$("#dsMode").value=="replace";let out=nw,txt;
  if(old){
    const lost=lostCols(old,nw);
    if(rep&&!confirm(`Thay toàn bộ ${vn(old.students.length)} sinh viên hiện tại bằng ${vn(nw.students.length)} sinh viên trong file này?`))return say("Đã hủy, dữ liệu giữ nguyên.");
    if(!rep&&lost.length&&!confirm(`File này không có ${lost.length} cột đang có dữ liệu: ${lost.slice(0,12).join(", ")}${lost.length>12?"…":""}.\n\nNếu tiếp tục, dữ liệu các cột đó sẽ bị bỏ. Tiếp tục?`))return say("Đã hủy, dữ liệu giữ nguyên.");
  }
  if(old&&!rep){out=merge(old,nw);txt=`Đã cập nhật: thêm ${vn(out.add)}, thay đổi ${vn(out.chg)}, không đổi ${vn(out.same)}`+(out.kept?`, giữ lại ${vn(out.kept)} sinh viên không có trong file`:"")+"."}
  else txt=`Đã nạp ${vn(nw.students.length)} sinh viên.`;
  await publish(out,f.name);$("#dsFile").value="";
  const no=lacks(out.cols);say(txt+(no.length?` Lưu ý: file không có cột ${no.join(", ")}.`:""),no.length>0);
});
$("#dsShcd").onclick=()=>run(async()=>{const s=await readShcd();if(!s)return say("App SHCD trên trình duyệt này chưa có dữ liệu gốc.",true);await publish(s,s.src);say(`Đã lấy ${vn(s.students.length)} sinh viên từ app SHCD.`)});
$("#dsUndo").onclick=()=>run(async()=>{
  const[p]=await get("prev");if(!p||!confirm(`Quay lại bản trước (${vn(p.students.length)} sinh viên, nguồn: ${p.src})?`))return;
  await publish(p,p.src);say("Đã quay lại bản trước. Bấm hoàn tác lần nữa để lấy lại bản vừa bỏ.")});
document.addEventListener("visibilitychange",()=>{if(document.visibilityState=="visible")refresh().catch(()=>{})});
refresh().catch(()=>{$("#dsInfo").textContent="Trình duyệt này không cho lưu dữ liệu (có thể đang ở chế độ ẩn danh)."});
})();
