// Laporan bulanan "Monitoring Kondisi Kendaraan" -> Excel dan PDF, dibuat langsung di HP
var PTK={NSRE:'NUSANTARA SAWIT PERSADA',CMPE:'NUSANTARA SAWIT PERSADA',PRSE:'NUSANTARA SAWIT PERSADA',RSTE:'NUSANTARA SAWIT PERSADA',PRSM:'NUSANTARA SAWIT PERSADA',JMRE:'BORNEO SAWIT PERDANA',TRTE:'BORNEO SAWIT PERDANA',SMTE:'BORNEO SAWIT PERDANA',JMRM:'BORNEO SAWIT PERDANA',KHYE:'PRASETYA MITRA MUDA',SRNE:'PRASETYA MITRA MUDA',BKME:'HAMPARAN MITRA ABADI',SKPE:'BINA SARANA SAWIT UTAMA'};
var BLP=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'],TTK='(..............................)';
// d: {kode,kebun,bulan:'2026-12',hari:'2026-12-31',unit:[{nama,sel:['B','R',''],ket}]}
function dataForm(d){var y=+d.bulan.slice(0,4),m=+d.bulan.slice(5),n=new Date(y,m,0).getDate(),mg=[];for(var i=1;i<=n;i++)mg.push(new Date(y,m-1,i).getDay()===0);
  return {pt:PTK[d.kode]?'PT. '+PTK[d.kode]:'',kb:d.kebun.toUpperCase(),bl:BLP[m-1].toUpperCase()+' '+y,n:n,mg:mg,u:d.unit,tp:d.kebun+', '+d.hari.slice(8)+' '+BLP[+d.hari.slice(5,7)-1]+' '+d.hari.slice(0,4),
    ttd:[['Diketahui oleh,','Sahlan Eka Putra','General Manager'],['Diperiksa oleh,',TTK,'Manager '+d.kebun],['Dibuat oleh,',TTK,'Asisten Teknik']]}}
function excelForm(d){
  var F=dataForm(d),X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',NS='http://schemas.openxmlformats.org/',M=NS+'spreadsheetml/2006/main',W=NS+'package/2006/',O=NS+'officeDocument/2006/relationships',K='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  var esc=function(s){return String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})};
  var kol=function(i){return i<26?String.fromCharCode(65+i):'A'+String.fromCharCode(39+i)},Z=F.n+2,R=[],G=[],H={};
  // gaya: 0 biasa, 1 tebal, 2 garis bawah, 3 judul, 4 kepala, 5 kepala Minggu, 6 kotak kiri, 7 kotak tengah, 8 merah, 9 kuning, 10 tengah, 11 tengah tebal garis bawah, 12 kanan
  var sel=function(r,c,v,s){(R[r]=R[r]||[])[c]='<c r="'+kol(c)+r+'" s="'+(s||0)+'"'+(v===''||v==null?'/>':typeof v==='number'?'><v>'+v+'</v></c>':' t="inlineStr"><is><t xml:space="preserve">'+esc(v)+'</t></is></c>')};
  var gab=function(r,a,b,v,s,q){for(var k=r;k<=(q||r);k++)for(var i=a;i<=b;i++)sel(k,i,k===r&&i===a?v:'',s);G.push(kol(a)+r+':'+kol(b)+(q||r))};
  sel(1,0,F.pt,1);sel(2,0,F.kb,2);gab(4,0,Z,'MONITORING KONDISI KENDARAAN',3);sel(6,0,'BULAN :   '+F.bl,1);
  gab(7,0,0,'No.',4,8);gab(7,1,1,'UNIT',4,8);gab(7,2,F.n+1,'TANGGAL',4);gab(7,Z,Z,'KETERANGAN',4,8);
  for(var i=0;i<F.n;i++)sel(8,i+2,i+1,F.mg[i]?5:4);
  F.u.forEach(function(u,j){var r=9+j;sel(r,0,j+1,7);sel(r,1,u.nama.toUpperCase(),6);for(var i=0;i<F.n;i++)sel(r,i+2,F.mg[i]?'':u.sel[i]||'',F.mg[i]?9:u.sel[i]==='R'?8:7);sel(r,Z,u.ket,13);if(u.ket.length>62)H[r]=Math.ceil(u.ket.length/58)*13+2});
  var r=10+F.u.length;sel(r,0,'Keterangan :',1);sel(r+1,1,'( B ) Mesin / Kendaraan Dalam Kondisi Baik');sel(r+2,1,'( R ) Mesin / Kendaraan Dalam Kondisi Rusak');sel(r+2,Z,F.tp,10);
  [[0,1],[11,21],[Z,Z]].forEach(function(k,i){[[4,F.ttd[i][0],10],[9,F.ttd[i][1],i?10:11],[10,F.ttd[i][2],10]].forEach(function(q){if(k[0]===k[1])sel(r+q[0],k[0],q[1],q[2]);else gab(r+q[0],k[0],k[1],q[1],q[2])})});
  var akhir=r+10,data='';for(i=1;i<=akhir;i++)data+='<row r="'+i+'" ht="'+(H[i]||(i===4?20:15))+'" customHeight="1">'+(R[i]||[]).filter(Boolean).join('')+'</row>';
  var f=function(b,u,z){return'<font>'+(b?'<b/>':'')+(u?'<u/>':'')+'<sz val="'+z+'"/><color rgb="FF000000"/><name val="Arial"/></font>'},il=function(c){return'<fill><patternFill patternType="solid"><fgColor rgb="FF'+c+'"/></patternFill></fill>'};
  var xf=[[0,0,0,'left'],[1,0,0,'left'],[2,0,0,'left'],[3,0,0,'center'],[1,0,1,'center'],[1,3,1,'center'],[0,0,1,'left'],[0,0,1,'center'],[0,2,1,'center'],[0,3,1,'center'],[0,0,0,'center'],[4,0,0,'center'],[0,0,0,'right'],[0,0,1,'left" wrapText="1']].map(function(q){return'<xf numFmtId="0" fontId="'+q[0]+'" fillId="'+q[1]+'" borderId="'+q[2]+'" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="'+q[3]+'" vertical="center"/></xf>'}).join('');
  var gs='<left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/>',lb=function(a,b,w){return'<col min="'+a+'" max="'+b+'" width="'+w+'" customWidth="1"/>'},N='\'Monitoring\'!';
  return jadiZip([['[Content_Types].xml',X+'<Types xmlns="'+W+'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+K+'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+K+'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="'+K+'styles+xml"/></Types>'],
  ['_rels/.rels',X+'<Relationships xmlns="'+W+'relationships"><Relationship Id="rId1" Type="'+O+'/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
  ['xl/workbook.xml',X+'<workbook xmlns="'+M+'" xmlns:r="'+O+'"><sheets><sheet name="Monitoring" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'+N+'$A$1:$'+kol(Z)+'$'+akhir+'</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'+N+'$7:$8</definedName></definedNames></workbook>'],
  ['xl/_rels/workbook.xml.rels',X+'<Relationships xmlns="'+W+'relationships"><Relationship Id="rId1" Type="'+O+'/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="'+O+'/styles" Target="styles.xml"/></Relationships>'],
  ['xl/styles.xml',X+'<styleSheet xmlns="'+M+'"><fonts count="5">'+f(0,0,10)+f(1,0,10)+f(0,1,10)+f(1,0,13)+f(1,1,10)+'</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'+il('E0403A')+il('FFC61A')+'</fills><borders count="2"><border/><border>'+gs+'</border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="14">'+xf+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
  ['xl/worksheets/sheet1.xml',X+'<worksheet xmlns="'+M+'"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane xSplit="2" ySplit="8" topLeftCell="C9" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>'+lb(1,1,5)+lb(2,2,48)+lb(3,F.n+2,3.4)+lb(Z+1,Z+1,58)+'</cols><sheetData>'+data+'</sheetData><mergeCells count="'+G.length+'">'+G.map(function(m){return'<mergeCell ref="'+m+'"/>'}).join('')+'</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>']])}
function pdfForm(d){
  var F=dataForm(d),P=[],s='',g=document.createElement('canvas').getContext('2d'),T=12,x0=24,xU=44,xT=212,w=12.3,xK=xT+F.n*w,x1=818;
  var lb=function(t,z,b){g.font=(b?'bold ':'')+'100px Helvetica,Arial,sans-serif';return g.measureText(t).width*z/100},an=function(v){return v.toFixed(2)};
  var tx=function(t,x,y,z,b,a){t=String(t).replace(/[^\x20-\x7e]/g,'-');if(a)x-=lb(t,z,b)/(a===1?2:1);s+='BT /F'+(b?2:1)+' '+z+' Tf '+an(x)+' '+an(595-y)+' Td ('+t.replace(/[\\()]/g,'\\$&')+') Tj ET\n'};
  var kt=function(x,y,l,t,c){s+=(c||'1 1 1')+' rg 0.4 w '+an(x)+' '+an(595-y-t)+' '+an(l)+' '+t+' re B 0 g\n'},ku='1 0.776 0.102',me='0.878 0.251 0.227';
  var muat=function(t,l,z){t=String(t);if(lb(t,z)<=l)return t;while(t&&lb(t+'...',z)>l)t=t.slice(0,-1);return t+'...'};
  var kep=function(y){kt(x0,y,xU-x0,20);tx('No.',34,y+12.5,7,1,1);kt(xU,y,xT-xU,20);tx('UNIT',(xU+xT)/2,y+12.5,7,1,1);kt(xT,y,F.n*w,10);tx('TANGGAL',(xT+xK)/2,y+7.5,6.5,1,1);kt(xK,y,x1-xK,20);tx('KETERANGAN',(xK+x1)/2,y+12.5,7,1,1);for(var i=0;i<F.n;i++){kt(xT+i*w,y+10,w,10,F.mg[i]&&ku);tx(i+1,xT+i*w+w/2,y+17.5,6.5,1,1)}return y+20};
  tx(F.pt,x0,32,9,1);tx(F.kb,x0,43,8.5);s+='0.5 w '+x0+' 550.5 m '+an(x0+lb(F.kb,8.5))+' 550.5 l S\n';tx('MONITORING KONDISI KENDARAAN',421,60,12,1,1);tx('BULAN :   '+F.bl,x0,76,8.5,1);
  var y=kep(82);
  F.u.forEach(function(u,j){if(y+T>575){P.push(s);s='';y=kep(24)}
    kt(x0,y,xU-x0,T);tx(j+1,34,y+8.4,6.8,0,1);kt(xU,y,xT-xU,T);var nz=lb(u.nama.toUpperCase(),6.8)>xT-xU-5?5.7:6.8;tx(muat(u.nama.toUpperCase(),xT-xU-5,nz),xU+3,y+8.4,nz);
    for(var i=0;i<F.n;i++){var v=F.mg[i]?'':u.sel[i]||'';kt(xT+i*w,y,w,T,F.mg[i]?ku:v==='R'&&me);if(v)tx(v,xT+i*w+w/2,y+8.4,6.8,0,1)}
    kt(xK,y,x1-xK,T);var l=x1-xK-6,z=lb(u.ket,6.8)>l?5.6:6.8;if(lb(u.ket,z)>l){var q=[''];u.ket.split(' ').forEach(function(k){var n=q.length-1,t=(q[n]+' '+k).trim();if(n<1&&lb(t,5)>l)q.push(k);else q[n]=t});tx(muat(q[0],l,5),xK+3,y+5.2,5);tx(muat(q[1]||'',l,5),xK+3,y+10.5,5)}else tx(u.ket,xK+3,y+8.4,z);y+=T});
  if(y+132>580){P.push(s);s='';y=24}
  y+=14;tx('Keterangan :',x0,y,8,1);tx('( B ) Mesin / Kendaraan Dalam Kondisi Baik',x0+14,y+11,8);tx('( R ) Mesin / Kendaraan Dalam Kondisi Rusak',x0+14,y+22,8);tx(F.tp,700,y+22,8.5,0,1);
  [130,421,700].forEach(function(x,i){var q=F.ttd[i];tx(q[0],x,y+40,8.5,0,1);tx(q[1],x,y+100,8.5,!i,1);tx(q[2],x,y+111,8.5,0,1)});P.push(s);
  var o=['<</Type/Catalog/Pages 2 0 R>>','<</Type/Pages/Kids['+P.map(function(_,i){return(5+i*2)+' 0 R'}).join(' ')+']/Count '+P.length+'>>','<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>','<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Bold>>'];
  P.forEach(function(p,i){o.push('<</Type/Page/Parent 2 0 R/MediaBox[0 0 842 595]/Resources<</Font<</F1 3 0 R/F2 4 0 R>>>>/Contents '+(6+i*2)+' 0 R>>','<</Length '+p.length+'>>stream\n'+p+'endstream')});
  var B='%PDF-1.4\n',L=o.map(function(x,i){var n=B.length;B+=(i+1)+' 0 obj\n'+x+'\nendobj\n';return('000000000'+n).slice(-10)+' 00000 n \n'}),n=B.length;
  return new Blob([B+'xref\n0 '+(o.length+1)+'\n0000000000 65535 f \n'+L.join('')+'trailer<</Size '+(o.length+1)+'/Root 1 0 R>>\nstartxref\n'+n+'\n%%EOF'],{type:'application/pdf'})}
function jadiZip(F){
  var E=new TextEncoder(),T=[],B=[],D=[],n=0,i,j,c;for(i=0;i<256;i++){c=i;for(j=0;j<8;j++)c=c&1?c>>>1^0xEDB88320:c>>>1;T[i]=c>>>0}
  var crc=function(u){var x=0xFFFFFFFF;for(var k=0;k<u.length;k++)x=T[(x^u[k])&255]^x>>>8;return(x^0xFFFFFFFF)>>>0};
  var a=function(L){var u=[];L.forEach(function(p){for(var k=0;k<p[1];k++)u.push(p[0]>>>8*k&255)});return new Uint8Array(u)};
  F.forEach(function(f){var m=E.encode(f[0]),u=E.encode(f[1]),k=[[20,2],[0,2],[0,2],[0,2],[0x5C21,2],[crc(u),4],[u.length,4],[u.length,4],[m.length,2],[0,2]];
    B.push(a([[0x04034b50,4]].concat(k)),m,u);D.push(a([[0x02014b50,4],[20,2]].concat(k,[[0,2],[0,2],[0,2],[0,4],[n,4]])),m);n+=30+m.length+u.length});
  var s=D.reduce(function(x,u){return x+u.length},0);return new Blob(B.concat(D,[a([[0x06054b50,4],[0,2],[0,2],[F.length,2],[F.length,2],[s,4],[n,4],[0,2]])]),{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
