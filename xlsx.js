// xlsx.js - esporta l'archivio in un file Excel con le stesse schede del file originale:
// "elenco" (colori per armadio), "ricerca nome" (tabella pivot) e "consegna doc".
const enc=new TextEncoder();
const NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main",RN="http://schemas.openxmlformats.org/officeDocument/2006/relationships",PK="http://schemas.openxmlformats.org/package/2006/relationships";
const HEAD='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const X=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const nat=(a,b)=>String(a).localeCompare(String(b),"it",{numeric:true});
const CONSEGNA="Oggetto: Consegna / Ricevuta documenti\n\nCONSEGNA DOCUMENTI\nIl sottoscritto Ing. Giovanni Scarola, in data …………………………………………………......…………,                                                                            presso il suo studio, in via P. Nenni n.56 a Matera\n                                                                           CONSEGNA\nla seguente documentazione in originale:\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n     - ……………………………………………………………………………………………………................……………\n\n                                                                                                                                    Firma\n\n                                                                                                         ____________________________\n\nRICEVUTA DOCUMENTI\nIl/la Signor/a ……………………………...…………....……………………………………………………………..……\nin qualità di …………………………………………………………………………………………………….....………….\ndichiara di aver ricevuto i documenti riportati nell’elenco soprastante.\n\nMatera, il ………………………\n                                                                                                                             Il Ricevente\n\n                                                                                                         ____________________________\n";
const CRC=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
const crc=b=>{let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0};
function zip(files){
 const parts=[],cd=[];let off=0;
 for(const [name,str] of files){
  const nb=enc.encode(name),d=enc.encode(str),c=crc(d);
  const h=new DataView(new ArrayBuffer(30));
  h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x0800,true);h.setUint16(12,0x21,true);
  h.setUint32(14,c,true);h.setUint32(18,d.length,true);h.setUint32(22,d.length,true);h.setUint16(26,nb.length,true);
  parts.push(new Uint8Array(h.buffer),nb,d);
  const e=new DataView(new ArrayBuffer(46));
  e.setUint32(0,0x02014b50,true);e.setUint16(4,20,true);e.setUint16(6,20,true);e.setUint16(8,0x0800,true);e.setUint16(14,0x21,true);
  e.setUint32(16,c,true);e.setUint32(20,d.length,true);e.setUint32(24,d.length,true);e.setUint16(28,nb.length,true);e.setUint32(42,off,true);
  cd.push(new Uint8Array(e.buffer),nb);
  off+=30+nb.length+d.length;
 }
 const cdl=cd.reduce((s,x)=>s+x.length,0),end=new DataView(new ArrayBuffer(22));
 end.setUint32(0,0x06054b50,true);end.setUint16(8,files.length,true);end.setUint16(10,files.length,true);end.setUint32(12,cdl,true);end.setUint32(16,off,true);
 return new Blob([...parts,...cd,new Uint8Array(end.buffer)],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
const cell=(r,c,s,t)=>t===""||t==null?`<c r="${c}${r}" s="${s}"/>`:`<c r="${c}${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${X(t)}</t></is></c>`;
function field(vals){const m=new Map(),items=[];const ix=vals.map(v=>{if(typeof v==="string")v=v.slice(0,255);const k=typeof v==="string"?"s:"+v.toLowerCase():typeof v+":"+v;if(!m.has(k)){m.set(k,items.length);items.push(v)}return m.get(k)});return{items,ix}}
function cacheField(name,F){
 const it=F.items,nums=it.filter(v=>typeof v==="number"),strs=it.filter(v=>typeof v==="string");let a="";
 if(it.includes(null))a+=' containsBlank="1"';
 const mm=nums.length?` containsNumber="1" containsInteger="1" minValue="${Math.min(...nums)}" maxValue="${Math.max(...nums)}"`:"";
 if(nums.length&&strs.length)a+=' containsMixedTypes="1"'+mm;else if(nums.length)a+=' containsSemiMixedTypes="0" containsString="0"'+mm;
 return`<cacheField name="${name}" numFmtId="0"><sharedItems${a} count="${it.length}">`+it.map(v=>v===null?"<m/>":typeof v==="number"?`<n v="${v}"/>`:`<s v="${X(v)}"/>`).join("")+`</sharedItems></cacheField>`;
}
const order=it=>it.map((v,i)=>i).sort((i,j)=>{const a=it[i],b=it[j];if(a===null||b===null)return a===b?0:a===null?1:-1;if(typeof a!==typeof b)return typeof a==="number"?-1:1;return typeof a==="number"?a-b:a.localeCompare(b,"it")});
const label=v=>v===null?"(vuoto)":String(v);
export function buildXlsx(items){
 const rows=[...items].sort((x,y)=>nat(x.a,y.a)||nat(x.f,y.f)||nat(x.c,y.c));
 const arm=[...new Set(rows.map(x=>x.a))].sort(nat),last=rows.length+1;
 // ---- foglio "elenco"
 let sd=`<row r="1">${cell(1,"A",1,"Cognome")}${cell(1,"B",1,"Pratica")}${cell(1,"C",1,"Armadio")}${cell(1,"D",1,"Numero")}</row>`;
 rows.forEach((x,i)=>{const r=i+2,k=x.fuori?8:2+2*(arm.indexOf(x.a)%3);
  sd+=`<row r="${r}">`+cell(r,"A",k,x.c)+cell(r,"B",k,x.n)+cell(r,"C",k+1,x.a)+(/^\d+$/.test(x.f)?`<c r="D${r}" s="${k+1}"><v>${+x.f}</v></c>`:cell(r,"D",k+1,x.f))+
   (x.fuori?cell(r,"F",0,"Fuori archivio: "+x.fuori+(x.dal?" dal "+new Date(x.dal).toLocaleDateString("it-IT"):"")):"")+`</row>`});
 const s1=`${HEAD}<worksheet xmlns="${NS}"><dimension ref="A1:F${last}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="48.85546875" customWidth="1"/><col min="2" max="2" width="63.28515625" customWidth="1"/><col min="3" max="3" width="8.5703125" customWidth="1"/><col min="4" max="4" width="8.28515625" customWidth="1"/><col min="6" max="6" width="60" customWidth="1"/></cols><sheetData>${sd}</sheetData><autoFilter ref="A1:D${last}"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"/></worksheet>`;
 // ---- tabella pivot
 const blank=v=>v==null||String(v).trim()==="";
 const F=[field(rows.map(x=>blank(x.c)?null:x.c)),field(rows.map(x=>blank(x.n)?null:x.n)),field(rows.map(x=>blank(x.a)?null:x.a)),field(rows.map(x=>/^\d+$/.test(x.f)?+x.f:blank(x.f)?null:x.f))];
 const O=F.map(f=>order(f.items)),P=O.map(o=>{const p=[];o.forEach((i,k)=>p[i]=k);return p});
 const names=["Cognome","Pratica","Armadio","Numero"];
 const recs=rows.map((_,i)=>F.map(f=>f.ix[i]));
 const T=[...new Set(recs.map(r=>r.map((v,j)=>P[j][v]).join(",")))].map(s=>s.split(",").map(Number)).sort((a,b)=>{for(let j=0;j<4;j++)if(a[j]!==b[j])return a[j]-b[j];return 0});
 const L=[];let prev=null;
 for(const t of T){let s=0;if(prev){while(s<4&&t[s]===prev[s])s++}for(let l=s;l<4;l++)L.push({l,p:t[l],t:label(F[l].items[O[l][t[l]]])});prev=t}
 const ri=L.map(e=>`<i${e.l?` r="${e.l}"`:""}><x${e.p?` v="${e.p}"`:""}/></i>`).join("")+`<i t="grand"><x/></i>`;
 const pc=`${HEAD}<pivotCacheDefinition xmlns="${NS}" xmlns:r="${RN}" r:id="rId1" refreshOnLoad="1" refreshedBy="Archivio pratiche" refreshedDate="46357" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${rows.length}"><cacheSource type="worksheet"><worksheetSource ref="A1:D${last}" sheet="elenco"/></cacheSource><cacheFields count="4">${F.map((f,j)=>cacheField(names[j],f)).join("")}</cacheFields></pivotCacheDefinition>`;
 const pr=`${HEAD}<pivotCacheRecords xmlns="${NS}" xmlns:r="${RN}" count="${rows.length}">${recs.map(r=>"<r>"+r.map(v=>`<x v="${v}"/>`).join("")+"</r>").join("")}</pivotCacheRecords>`;
 const pt=`${HEAD}<pivotTableDefinition xmlns="${NS}" name="Tabella pivot1" cacheId="0" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Valori" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"><location ref="A1:A${L.length+2}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="4">${O.map(o=>`<pivotField axis="axisRow" showAll="0"><items count="${o.length+1}">${o.map(i=>`<item x="${i}"/>`).join("")}<item t="default"/></items></pivotField>`).join("")}</pivotFields><rowFields count="4"><field x="0"/><field x="1"/><field x="2"/><field x="3"/></rowFields><rowItems count="${L.length+1}">${ri}</rowItems><colItems count="1"><i/></colItems><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`;
 const s2=`${HEAD}<worksheet xmlns="${NS}" xmlns:r="${RN}"><dimension ref="A1:A${L.length+2}"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="48" customWidth="1"/></cols><sheetData><row r="1">${cell(1,"A",16,"Etichette di riga")}</row>${L.map((e,i)=>`<row r="${i+2}">${cell(i+2,"A",10+e.l,e.t)}</row>`).join("")}<row r="${L.length+2}">${cell(L.length+2,"A",16,"Totale complessivo")}</row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
 // ---- foglio "consegna doc"
 const s3=`${HEAD}<worksheet xmlns="${NS}"><dimension ref="A1:B8"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="41.85546875" customWidth="1"/><col min="2" max="2" width="77.28515625" customWidth="1"/></cols><sheetData><row r="1" ht="29.25" customHeight="1"/><row r="2" ht="409.5" customHeight="1"><c r="A2" s="15"/>${cell(2,"B",14,CONSEGNA)}</row>${[3,4,5,6,7,8].map(r=>`<row r="${r}"${r===6?' ht="32.25" customHeight="1"':""}><c r="A${r}" s="15"/><c r="B${r}" s="14"/></row>`).join("")}</sheetData><mergeCells count="2"><mergeCell ref="B2:B8"/><mergeCell ref="A2:A8"/></mergeCells><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait"/></worksheet>`;
 // ---- stili
 const fill=c=>`<fill><patternFill patternType="solid"><fgColor rgb="${c}"/><bgColor indexed="64"/></patternFill></fill>`;
 const xf=(f,fi,b,al)=>`<xf numFmtId="0" fontId="${f}" fillId="${fi}" borderId="${b}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ${al}/></xf>`;
 const ce='horizontal="center" vertical="center"';
 const xfs=[`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`,xf(1,2,1,ce),xf(0,3,1,ce),xf(1,3,1,ce),xf(0,4,1,ce),xf(1,4,1,ce),xf(0,5,1,ce),xf(1,5,1,ce),xf(0,6,1,ce),xf(1,6,1,ce),
  xf(0,0,0,'horizontal="left"'),xf(0,0,0,'horizontal="left" indent="1"'),xf(0,0,0,'horizontal="left" indent="2"'),xf(0,0,0,'horizontal="left" indent="3"'),xf(0,0,0,'horizontal="left" vertical="top" wrapText="1"'),xf(0,0,0,'horizontal="center"'),xf(1,0,0,'horizontal="left"')];
 const st=`${HEAD}<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="7"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${["FFFFFF00","FFFAC090","FFB3A2C7","FFC3D69B","FF00B0F0"].map(fill).join("")}</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs><cellStyles count="1"><cellStyle name="Normale" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
 const rel=(id,type,target)=>`<Relationship Id="${id}" Type="${RN}/${type}" Target="${target}"/>`;
 const rels=a=>`${HEAD}<Relationships xmlns="${PK}">${a.join("")}</Relationships>`;
 const ov=(p,t)=>`<Override PartName="${p}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${t}+xml"/>`;
 const ct=`${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${[1,2,3].map(i=>ov(`/xl/worksheets/sheet${i}.xml`,"worksheet")).join("")}${ov("/xl/styles.xml","styles")}${ov("/xl/pivotTables/pivotTable1.xml","pivotTable")}${ov("/xl/pivotCache/pivotCacheDefinition1.xml","pivotCacheDefinition")}${ov("/xl/pivotCache/pivotCacheRecords1.xml","pivotCacheRecords")}</Types>`;
 const wb=`${HEAD}<workbook xmlns="${NS}" xmlns:r="${RN}"><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="elenco" sheetId="1" r:id="rId1"/><sheet name="ricerca nome" sheetId="2" r:id="rId2"/><sheet name="consegna doc" sheetId="3" r:id="rId3"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">elenco!$A$1:$D$${last}</definedName></definedNames><calcPr calcId="144525"/><pivotCaches><pivotCache cacheId="0" r:id="rId5"/></pivotCaches></workbook>`;
 return zip([["[Content_Types].xml",ct],["_rels/.rels",rels([rel("rId1","officeDocument","xl/workbook.xml")])],
  ["xl/workbook.xml",wb],["xl/_rels/workbook.xml.rels",rels([rel("rId1","worksheet","worksheets/sheet1.xml"),rel("rId2","worksheet","worksheets/sheet2.xml"),rel("rId3","worksheet","worksheets/sheet3.xml"),rel("rId4","styles","styles.xml"),rel("rId5","pivotCacheDefinition","pivotCache/pivotCacheDefinition1.xml")])],
  ["xl/styles.xml",st],["xl/worksheets/sheet1.xml",s1],["xl/worksheets/sheet2.xml",s2],["xl/worksheets/sheet3.xml",s3],
  ["xl/worksheets/_rels/sheet2.xml.rels",rels([rel("rId1","pivotTable","../pivotTables/pivotTable1.xml")])],
  ["xl/pivotTables/pivotTable1.xml",pt],["xl/pivotTables/_rels/pivotTable1.xml.rels",rels([rel("rId1","pivotCacheDefinition","../pivotCache/pivotCacheDefinition1.xml")])],
  ["xl/pivotCache/pivotCacheDefinition1.xml",pc],["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",rels([rel("rId1","pivotCacheRecords","pivotCacheRecords1.xml")])],
  ["xl/pivotCache/pivotCacheRecords1.xml",pr]]);
}
