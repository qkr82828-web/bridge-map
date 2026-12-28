/* 엑셀로 받기: 지도 교량 + 최종결과 엑셀(사용자가 고른 파일, 이 기기 안에서만 읽음) → 최종결과 1번 시트와 같은 모양의 xlsx
   지도에서: 노선·교량명·방향·연장·이정 / 엑셀에서: 본부·지사·형식·지점·형식구분·계수·신축장·관측소 / 조사일자·현장온도는 KRISS가 서버에 남긴 기록(R.mr), 일평균기온·측정유간은 빈칸, 결과는 수식 */
(function(){
const HEAD=['','No','본부','지사','노선','교량명','방향','연장','이정','형식','지점','형식구분','온도팽창계수','신축장(m)','관측소','조사일자','일평균기온\n(관측소)','현장온도[℃]','측정유간[mm]','추가신축량(온도)\n(35℃, mm)','추가신축량(평균기온)\n(35℃, mm)','잔여유간(온도)\n(mm)','잔여유간(평균기온)\n(mm)','협착우려여부','','최초No','변경구분','교량(첫행)'];
const NEED=['No','본부','지사','노선','교량명','방향','연장','이정','형식','지점','형식구분','온도팽창계수','신축장(m)','관측소'];
const S=v=>String(v==null?'':v).trim(),nb=v=>S(v).replace(/\s/g,''),base=v=>nb(v).replace(/\([^()]*\)$/,''),num=v=>{const x=parseFloat(v);return isFinite(x)?x:null};
function readBase(rows){
  const h=(rows[0]||[]).map(x=>nb(x)),ix={};NEED.forEach(n=>{const i=h.indexOf(nb(n));if(i<0)throw new Error('최종결과 엑셀이 아닌 것 같습니다. 첫 시트에 「'+n+'」 열이 없습니다.');ix[n]=i});
  const G=new Map();let n=0;
  rows.slice(1).forEach(r=>{const o={};NEED.forEach(k=>o[k]=r[ix[k]]);if(!S(o['교량명'])||!S(o['지점']))return;n++;
    const k=[S(o['노선']),nb(o['교량명']),S(o['방향']),num(o['이정'])].join('|');if(!G.has(k))G.set(k,{rt:S(o['노선']),nm:nb(o['교량명']),dn:S(o['방향']),km:num(o['이정']),len:num(o['연장']),i:G.size,rows:[]});G.get(k).rows.push(o)});
  if(!n)throw new Error('엑셀에서 교량 줄을 찾지 못했습니다');return {G:[...G.values()],n}}
function match(routes,B){
  const M=[];routes.forEach(R=>R.bridges.forEach((b,i)=>M.push({R,b,i,nm:nb(b.name),bs:base(b.name),km:+b.km,dn:S(R.dn).replace(/방향$/,''),g:[]})));
  const add=(m,k,v)=>{const a=m.get(k);a?a.push(v):m.set(k,[v])},byN=new Map(),byB=new Map(),RM=new Map();
  M.forEach(m=>{add(byN,m.nm,m);add(byB,m.bs,m)});
  // 지도 노선 이름 ↔ 엑셀 노선 이름: 이름·이정이 똑같은 교량으로 짝을 찾음
  const C={};B.G.forEach(g=>(byN.get(g.nm)||[]).forEach(m=>{if(Math.abs(m.km-g.km)<.06){const c=C[m.R.route]=C[m.R.route]||{};c[g.rt]=(c[g.rt]||0)+1}}));
  Object.keys(C).forEach(r=>RM.set(r,new Set(Object.keys(C[r]).filter(k=>C[r][k]>1||Object.keys(C[r]).length===1))));
  const same=(m,g)=>RM.has(m.R.route)?RM.get(m.R.route).has(g.rt):m.R.route.replace(/선$/,'')===g.rt.replace(/선$/,'');
  const near=(a,g)=>a.reduce((x,m)=>!x||Math.abs(m.km-g.km)<Math.abs(x.km-g.km)?m:x,null),left=[];
  B.G.forEach(g=>{let a=(byN.get(g.nm)||[]).filter(m=>same(m,g));
    if(!a.length)a=(byB.get(base(g.nm))||[]).filter(m=>same(m,g)&&m.dn===g.dn);
    const m=near(a,g);m?m.g.push(g):left.push(g)});
  // 이름은 다르지만 노선·방향·이정·연장이 같은 교량
  const out=[];left.forEach(g=>{const m=M.find(m=>!m.g.length&&same(m,g)&&m.dn===g.dn&&Math.abs(m.km-g.km)<.02&&g.len!=null&&Math.abs(m.b.len-g.len)<1);if(m){m.g.push(g);m.ren=g.nm}else out.push(g)});
  return {M,out}}
// KRISS 기록 R.mr={'교량명|이정':{d:'2026-12-24',t:30.4|null,ms}} → 교량. 이정을 고친 교량은 같은 이름 중 0.5 km 안에서 가장 가까운 것
function meas(use){const left=[];const by=new Map();use.forEach(m=>{const a=by.get(m.R);a?a.push(m):by.set(m.R,[m])});
  by.forEach((ms,R)=>{const f0=R.ks&&R.ks.F0,t0=f0&&f0.st==='wait'?+f0.ms||0:0;   // 새 조사 시작 전 기록은 빼고
    const L=Object.keys(R.mr||{}).map(k=>{const i=k.lastIndexOf('|'),v=R.mr[k]||{};return {nm:nb(k.slice(0,i)),km:+k.slice(i+1),v,name:k.slice(0,i)}}).filter(x=>/^\d{4}-\d\d-\d\d$/.test(x.v.d)&&!(x.v.ms<t0)),used=new Set();
    const take=(m,x)=>{used.add(x);if(!m.kr||m.kr.ms<x.v.ms)m.kr=x.v};
    ms.forEach(m=>L.forEach(x=>{if(x.nm===m.nm&&Math.abs(x.km-m.km)<.0006)take(m,x)}));
    L.filter(x=>!used.has(x)).forEach(x=>{const m=ms.filter(m=>m.nm===x.nm&&Math.abs(x.km-m.km)<.5).reduce((a,m)=>!a||Math.abs(m.km-x.km)<Math.abs(a.km-x.km)?m:a,null);if(m)take(m,x);else left.push({R,x})})});
  return left}
const tmp=m=>m.g.length===1&&m.g[0].len==null&&+m.b.len===30;   // 엑셀에 연장이 없고 지도 값이 임시 30 m
function build(routes,B,only){
  const {M,out}=match(routes,B),chk=[],bl=[];
  const use=only?M.filter(m=>m.R.id===only):M,prev=new Map();
  const lost=meas(use);
  use.forEach(m=>{m.g.sort((a,b)=>a.i-b.i);const f=m.R.route+' '+m.R.dn,L=[f,m.b.name,m.b.km];
    if(m.ren)chk.push(['이름 다름',...L,'엑셀 이름은 「'+m.ren+'」. 노선·방향·이정·연장이 같아 같은 교량으로 넣음']);
    if(m.g.length===1&&m.g[0].len!=null&&Math.abs(m.g[0].len-m.b.len)>=1)chk.push(['연장 다름',...L,'지도 '+m.b.len+' m, 엑셀 '+m.g[0].len+' m → 지도 값을 넣음']);
    if(m.g.length===1&&Math.abs(m.g[0].km-m.km)>=.006)chk.push(['이정 다름',...L,'지도 '+m.b.km+' km, 엑셀 '+(+m.g[0].km.toFixed(3))+' km → 지도 값을 넣음']);
    if(tmp(m))chk.push(['연장 빈칸',...L,'엑셀에 연장이 없고 지도의 30 m는 임시값이라 빈칸으로 둠']);
    if(m.kr&&typeof m.kr.t!=='number')chk.push(['온도 없음',...L,m.kr.d+' 측정. 온도계 값이 없어 조사일자만 넣음']);
    if(!m.g.length)chk.push(['엑셀에 없음',...L,'A1·A2 두 줄만 만듦. 본부·지사·형식·신축장 등은 직접 채워야 함'])});
  lost.forEach(({R,x})=>chk.push(['측정 기록 남음',R.route+' '+R.dn,x.name,x.km,x.v.d+(typeof x.v.t==='number'?', '+x.v.t+'℃':'')+' 기록이 있지만 같은 이름의 교량이 지도에 없어 넣지 않음']));
  // 줄 순서 = 최종결과 엑셀 순서. 엑셀에 없는 교량은 같은 노선의 바로 앞 교량 뒤
  use.forEach(m=>{if(m.g.length){m.g.forEach(g=>bl.push({o:g.i,s:0,m,g}));prev.set(m.R.id,m.g[0].i)}else{let o=prev.get(m.R.id);if(o==null){const x=use.find(y=>y.R.id===m.R.id&&y.g.length)||use.find(y=>y.R.route===m.R.route&&y.g.length);o=x?x.g[0].i-.5:1e9}bl.push({o,s:1+m.i,m,g:null})}});
  bl.sort((a,b)=>a.o-b.o||a.s-b.s);
  const rows=[];bl.forEach(({m,g})=>{const one=m.g.length<=1,E=one&&m.g[0],len=tmp(m)?'':E&&E.len!=null&&Math.abs(E.len-m.b.len)<.06?E.len:m.b.len,km=E&&Math.abs(E.km-m.km)<.006?E.km:m.km;   // 지도 값이 반올림 차이뿐이면 엑셀의 자세한 값
    (g?g.rows:[{'지점':'A1'},{'지점':'A2'}]).forEach(o=>rows.push({hq:S(o['본부']),br:S(o['지사']),rt:g?g.rt:m.R.route,nm:m.b.name,dn:g?g.dn:m.dn,len:one?(len||''):(num(o['연장'])??''),km:one?km:g.km,
      jt:S(o['형식']),pt:S(o['지점']),mt:S(o['형식구분']),k:num(o['온도팽창계수'])??'',L:num(o['신축장(m)'])??'',ob:S(o['관측소']),no:num(o['No'])??'',day:m.kr?m.kr.d.slice(2).replace(/-/g,'.'):'',tc:m.kr&&typeof m.kr.t==='number'?m.kr.t:''}))});
  if(!only)out.forEach(g=>chk.push(['지도에 없음',g.rt+' '+g.dn,g.rows[0]['교량명'],g.km,'엑셀에는 있지만 지도에 핀이 없어 넣지 않음 ('+g.rows.length+'줄)']));
  return {rows,chk,nb:use.length,md:use.filter(m=>m.kr).length,mt:use.filter(m=>m.kr&&typeof m.kr.t==='number').length,hit:use.filter(m=>m.g.length).length,out:only?0:out.length}}
/* ---- xlsx 쓰기 ---- */
const X=v=>String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const D='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',NS='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',CN=i=>i<26?String.fromCharCode(65+i):'A'+String.fromCharCode(39+i);
const cell=(c,r,s,v)=>v===''||v==null?'<c r="'+c+r+'" s="'+s+'"/>':typeof v==='number'?'<c r="'+c+r+'" s="'+s+'"><v>'+v+'</v></c>':'<c r="'+c+r+'" s="'+s+'" t="inlineStr"><is><t xml:space="preserve">'+X(v)+'</t></is></c>';
const fml=(c,r,s,f,v)=>'<c r="'+c+r+'" s="'+s+'"'+(typeof v==='number'?'':' t="str"')+'><f>'+X(f)+'</f><v>'+X(v)+'</v></c>';
const bd=(l,r,t,b)=>'<border>'+[['left',l],['right',r],['top',t],['bottom',b]].map(([n,o])=>o?'<'+n+' style="thin"><color auto="1"/></'+n+'>':'<'+n+'/>').join('')+'<diagonal/></border>';
const ft=(b,z)=>'<font>'+(b?'<b/>':'')+'<sz val="'+z+'"/><color rgb="FF000000"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font>';
const xf=(n,f,l,b,a)=>'<xf numFmtId="'+n+'" fontId="'+f+'" fillId="'+l+'" borderId="'+b+'" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment '+a+'/></xf>',CC='horizontal="center" vertical="center"';
// 0 기본 1 제목 2 글자 3 소수2(신축장) 4 소수2(결과) 5 조사일자 6 측정값 7 테두리 없음 8 확인 목록 내용
const STY=D+'<styleSheet '+NS+'><numFmts count="1"><numFmt numFmtId="176" formatCode="0.0"/></numFmts><fonts count="3">'+ft(0,11)+ft(1,12)+ft(0,12)+'</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill></fills><borders count="2">'+bd()+bd(1,1,1,1)+'</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="9">'+
  xf(0,0,0,0,'vertical="center"')+xf(0,1,2,1,CC+' wrapText="1"')+xf(0,2,0,1,CC)+xf(2,2,0,1,CC)+xf(2,2,0,1,CC)+xf(49,0,3,1,CC)+xf(176,0,3,1,CC)+xf(0,0,0,0,CC)+xf(0,2,0,1,'vertical="center"')+
  '</cellXfs><cellStyles count="1"><cellStyle name="표준" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>';
const W=[28,8.625,9.75,9.75,25.875,26.125,8.875,10.75,9.75,24.5,8.875,11.125,13.625,12.5,10.5,10.375,11.75,13.375,14.375,22,26,18,22,16.125,4,10,10,12];
const cols=w=>'<cols>'+w.map((x,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+x+'" customWidth="1"'+(w===W&&!i?' hidden="1"':'')+'/>').join('')+'</cols>';
const view=(sel,tl)=>'<sheetViews><sheetView '+(sel?'tabSelected="1" ':'')+'workbookViewId="0"><pane ySplit="1" topLeftCell="'+tl+'2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="'+tl+'2" sqref="'+tl+'2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="17.25"/>';
function sheet1(R){const n=R.length+1,o=[D+'<worksheet '+NS+'><sheetPr><tabColor rgb="FFFFC000"/></sheetPr><dimension ref="A1:AB'+n+'"/>'+view(1,'B')+cols(W)+'<sheetData><row r="1" ht="42" customHeight="1">'+HEAD.map((h,i)=>h?cell(CN(i),1,1,h):'').join('')+'</row>'];
  R.forEach((x,i)=>{const r=i+2,p=R[i-1],first=p&&p.rt===x.rt&&p.nm===x.nm&&p.dn===x.dn?0:1;
    o.push('<row r="'+r+'" ht="17.25" customHeight="1">'+fml('A',r,0,'F'+r+'&K'+r,x.nm+x.pt)+cell('B',r,2,i+1)+cell('C',r,2,x.hq)+cell('D',r,2,x.br)+cell('E',r,2,x.rt)+cell('F',r,2,x.nm)+cell('G',r,2,x.dn)+cell('H',r,2,x.len)+cell('I',r,2,x.km)+cell('J',r,2,x.jt)+cell('K',r,2,x.pt)+cell('L',r,2,x.mt)+cell('M',r,2,x.k)+cell('N',r,3,x.L)+cell('O',r,2,x.ob)+
      cell('P',r,5,x.day)+cell('Q',r,6,'')+cell('R',r,6,x.tc)+cell('S',r,6,'')+
      fml('T',r,4,'IF(R'+r+'="","",M'+r+'*(35-R'+r+')*N'+r+'*1000)',x.tc===''||x.k===''||x.L===''?'':x.k*(35-x.tc)*x.L*1000)+fml('U',r,4,'IF(Q'+r+'="","",M'+r+'*(35-Q'+r+')*N'+r+'*1000)','')+
      fml('V',r,4,'IF(OR(S'+r+'="",T'+r+'=""),"",S'+r+'-T'+r+')','')+fml('W',r,4,'IF(OR(S'+r+'="",U'+r+'=""),"",S'+r+'-U'+r+')','')+
      fml('X',r,2,'IF(OR(V'+r+'="",W'+r+'=""),"미분석",IF(MIN(V'+r+',W'+r+')<10,"협착우려","미협착"))','미분석')+
      cell('Z',r,7,x.no)+fml('AA',r,7,'IF(Z'+r+'="","추가","유지")',x.no===''?'추가':'유지')+fml('AB',r,7,'IF(AND(E'+r+'=E'+(r-1)+',F'+r+'=F'+(r-1)+',G'+r+'=G'+(r-1)+'),0,1)',first)+'</row>')});
  o.push('</sheetData><autoFilter ref="B1:X'+n+'"/><conditionalFormatting sqref="X2:X'+n+'"><cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"협착우려"</formula></cfRule></conditionalFormatting><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.5" footer="0.5"/></worksheet>');return o.join('')}
function sheet2(C,H=['구분','노선','교량명','이정','내용'],w=[14,30,28,10,80]){const o=[D+'<worksheet '+NS+'>'+view(0,'A')+cols(w)+'<sheetData><row r="1" ht="22" customHeight="1">'+H.map((h,i)=>cell(CN(i),1,1,h)).join('')+'</row>'];
  C.forEach((c,i)=>o.push('<row r="'+(i+2)+'">'+c.map((v,j)=>cell(CN(j),i+2,j===4&&H.length===5?8:2,j===3?num(v)??'':v)).join('')+'</row>'));return o.join('')+'</sheetData></worksheet>'}
const T=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})(),crc=b=>{let c=~0;for(let i=0;i<b.length;i++)c=T[(c^b[i])&255]^(c>>>8);return ~c>>>0};
async function zip(F){const E=new TextEncoder(),P=[],Cd=[];let off=0,sz=0;
  for(const [n,t] of F){const nm=E.encode(n),raw=E.encode(t),c=crc(raw);let z=raw,m=0;
    if(typeof CompressionStream==='function')try{z=new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer());m=8}catch(e){z=raw;m=0}
    const w=(cd)=>{const h=new DataView(new ArrayBuffer(cd?46:30));let p=0;const a=(v,k)=>{k===2?h.setUint16(p,v,true):h.setUint32(p,v,true);p+=k};a(cd?0x02014b50:0x04034b50,4);if(cd)a(20,2);a(20,2);a(0x0800,2);a(m,2);a(0,2);a(0x5021,2);a(c,4);a(z.length,4);a(raw.length,4);a(nm.length,2);a(0,2);if(cd){a(0,2);a(0,2);a(0,2);a(0,4);a(off,4)}return new Uint8Array(h.buffer)};
    P.push(w(0),nm,z);const d=w(1);Cd.push(d,nm);sz+=d.length+nm.length;off+=30+nm.length+z.length}
  const e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,F.length,true);e.setUint16(10,F.length,true);e.setUint32(12,sz,true);e.setUint32(16,off,true);
  return new Blob([...P,...Cd,new Uint8Array(e.buffer)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
async function toBlob(r){const RN='http://schemas.openxmlformats.org/officeDocument/2006/relationships',PK='http://schemas.openxmlformats.org/package/2006/',CT='application/vnd.openxmlformats-officedocument.spreadsheetml.',n=r.rows.length+1;
  return zip([['[Content_Types].xml',D+'<Types xmlns="'+PK+'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+CT+'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+CT+'worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="'+CT+'worksheet+xml"/>'+(r.log?'<Override PartName="/xl/worksheets/sheet3.xml" ContentType="'+CT+'worksheet+xml"/>':'')+'<Override PartName="/xl/styles.xml" ContentType="'+CT+'styles+xml"/></Types>'],
    ['_rels/.rels',D+'<Relationships xmlns="'+PK+'relationships"><Relationship Id="rId1" Type="'+RN+'/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml',D+'<workbook '+NS+' xmlns:r="'+RN+'"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="1.전체 측정결과" sheetId="1" r:id="rId1"/><sheet name="확인 필요" sheetId="2" r:id="rId2"/>'+(r.log?'<sheet name="KRISS 측정 기록" sheetId="3" r:id="rId4"/>':'')+'</sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">\'1.전체 측정결과\'!$B$1:$X$'+n+'</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'],
    ['xl/_rels/workbook.xml.rels',D+'<Relationships xmlns="'+PK+'relationships"><Relationship Id="rId1" Type="'+RN+'/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+RN+'/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="'+RN+'/styles" Target="styles.xml"/>'+(r.log?'<Relationship Id="rId4" Type="'+RN+'/worksheet" Target="worksheets/sheet3.xml"/>':'')+'</Relationships>'],
    ['xl/styles.xml',STY],['xl/worksheets/sheet1.xml',sheet1(r.rows)],['xl/worksheets/sheet2.xml',sheet2(r.chk)],...(r.log?[['xl/worksheets/sheet3.xml',sheet2(r.log,['노선','묶음','교량명','이정','측정 상태','측정 시각','조사명','조사일자','현장온도[℃]'],[24,9,28,10,13,19,44,13,14])]]:[])])}
window.XLOUT={readBase,build,toBlob};
})();