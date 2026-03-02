import { useState, useRef, useEffect, useMemo } from "react";

const DEFAULT_HORIZON_COLORS = [
  "#8B6914","#A0785A","#C49A6C","#D4B896","#E8D5B7",
  "#6B8E5E","#4A7C59","#2D5A3D","#8B7355","#5C4033"
];
const HORIZON_NAMES = ["O","A","E","B","BC","C","R","Ab","Bt","Bw"];

const DEFAULT_PROFILE = `0, 0.10
1, 0.45
2, 0.80
3, 1.10
4, 1.20
5, 1.15
6, 0.95
7, 0.60
8, 0.30
9, 0.12
10, 0.08`;

const DEFAULT_HORIZONS = [
  { name:"O",  depthA:5,   depthB:4,  color:"#8B6914" },
  { name:"A",  depthA:25,  depthB:20, color:"#A0785A" },
  { name:"B",  depthA:60,  depthB:55, color:"#C49A6C" },
  { name:"C",  depthA:100, depthB:90, color:"#D4B896" },
];

// ── Pure-JS minimal XLSX builder ─────────────────────────────────────────────
// Generates a valid .xlsx (Office Open XML) blob without any external library.
// Supports: strings, numbers, basic column widths.
const XLSXBuilder = (() => {
  const esc = s => String(s)
    .replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;").replace(/'/g,"&apos;");

  const colName = n => {
    let s=""; n++;
    while(n>0){ s=String.fromCharCode(64+(n%26||26))+s; n=Math.floor((n-(n%26?n%26:26))/26); }
    return s;
  };

  const buildSheet = (rows, colWidths=[]) => {
    const sharedStrings = [];
    const ssMap = {};
    const getSS = v => { const k=String(v); if(ssMap[k]===undefined){ssMap[k]=sharedStrings.length;sharedStrings.push(k);} return ssMap[k]; };

    let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`;

    if(colWidths.length){
      xml+=`<cols>`;
      colWidths.forEach((w,i)=>{ if(w) xml+=`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`; });
      xml+=`</cols>`;
    }

    xml+=`<sheetData>`;
    rows.forEach((row,ri)=>{
      if(!row||row.length===0){xml+=`<row r="${ri+1}"/>`;return;}
      xml+=`<row r="${ri+1}">`;
      row.forEach((cell,ci)=>{
        const addr=`${colName(ci)}${ri+1}`;
        if(cell===null||cell===undefined){return;}
        if(typeof cell==="number"){
          xml+=`<c r="${addr}"><v>${cell}</v></c>`;
        } else {
          const idx=getSS(cell);
          xml+=`<c r="${addr}" t="s"><v>${idx}</v></c>`;
        }
      });
      xml+=`</row>`;
    });
    xml+=`</sheetData></worksheet>`;
    return {xml, sharedStrings};
  };

  const buildSSXml = (allStrings) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${allStrings.length}" uniqueCount="${allStrings.length}">
${allStrings.map(s=>`<si><t xml:space="preserve">${esc(s)}</t></si>`).join("")}
</sst>`;

  // Minimal ZIP builder (store method, no compression)
  const toZip = (files) => {
    const enc = new TextEncoder();
    const entries = [];
    let offset = 0;
    const crc32 = (buf) => {
      let crc=0xFFFFFFFF;
      const t=new Uint8Array(buf);
      for(let i=0;i<t.length;i++){
        crc^=t[i];
        for(let j=0;j<8;j++) crc=(crc&1)?(crc>>>1)^0xEDB88320:(crc>>>1);
      }
      return (crc^0xFFFFFFFF)>>>0;
    };
    const u16le=(n)=>[n&0xFF,(n>>8)&0xFF];
    const u32le=(n)=>[n&0xFF,(n>>8)&0xFF,(n>>16)&0xFF,(n>>24)&0xFF];

    const centralDir=[];
    for(const {name,data} of files){
      const nameBuf=enc.encode(name);
      const dataBuf=typeof data==="string"?enc.encode(data):data;
      const crc=crc32(dataBuf);
      const sz=dataBuf.length;
      const local=[
        0x50,0x4B,0x03,0x04, // sig
        20,0, // version needed
        0,0,  // flags
        0,0,  // compression (store)
        0,0,0,0, // mod time/date
        ...u32le(crc),
        ...u32le(sz),...u32le(sz),
        ...u16le(nameBuf.length),0,0,
        ...nameBuf,...dataBuf
      ];
      const central=[
        0x50,0x4B,0x01,0x02,
        20,0,20,0,0,0,0,0,0,0,0,0,
        ...u32le(crc),
        ...u32le(sz),...u32le(sz),
        ...u16le(nameBuf.length),0,0,0,0,0,0,0,0,0,0,
        ...u32le(offset),
        ...nameBuf
      ];
      entries.push({local,central});
      offset+=local.length;
      centralDir.push(central);
    }
    const cdStart=offset;
    const cdBytes=centralDir.flat();
    const eocd=[
      0x50,0x4B,0x05,0x06,0,0,0,0,
      ...u16le(entries.length),...u16le(entries.length),
      ...u32le(cdBytes.length),...u32le(cdStart),0,0
    ];
    const all=[...entries.flatMap(e=>e.local),...cdBytes,...eocd];
    return new Uint8Array(all);
  };

  return {
    generate(sheets) {
      // Collect all shared strings across sheets
      const allSheets = sheets.map(({rows,colWidths})=>buildSheet(rows,colWidths));
      // Merge shared strings (re-index)
      const globalSS = [];
      const globalMap = {};
      const getGlobal = s => {
        if(globalMap[s]===undefined){globalMap[s]=globalSS.length;globalSS.push(s);}
        return globalMap[s];
      };

      // Re-render sheets with global shared string indices
      const sheetXmls = sheets.map(({rows,colWidths},si)=>{
        const enc2 = new TextEncoder();
        const colName2 = n=>{let s="";n++;while(n>0){s=String.fromCharCode(64+(n%26||26))+s;n=Math.floor((n-(n%26?n%26:26))/26);}return s;};
        let xml=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`;
        if(colWidths&&colWidths.length){
          xml+=`<cols>`;
          colWidths.forEach((w,i)=>{if(w)xml+=`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`;});
          xml+=`</cols>`;
        }
        xml+=`<sheetData>`;
        rows.forEach((row,ri)=>{
          if(!row||row.length===0){xml+=`<row r="${ri+1}"/>`;return;}
          xml+=`<row r="${ri+1}">`;
          row.forEach((cell,ci)=>{
            const addr=`${colName2(ci)}${ri+1}`;
            if(cell===null||cell===undefined)return;
            if(typeof cell==="number"){
              xml+=`<c r="${addr}"><v>${cell}</v></c>`;
            } else {
              xml+=`<c r="${addr}" t="s"><v>${getGlobal(String(cell))}</v></c>`;
            }
          });
          xml+=`</row>`;
        });
        xml+=`</sheetData></worksheet>`;
        return xml;
      });

      const ssXml=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${globalSS.length}" uniqueCount="${globalSS.length}">\n${globalSS.map(s=>`<si><t xml:space="preserve">${esc(s)}</t></si>`).join("")}\n</sst>`;

      const sheetNames=sheets.map(s=>s.name);
      const wbXml=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n<sheets>${sheetNames.map((n,i)=>`<sheet name="${esc(n)}" sheetId="${i+1}" r:id="rId${i+2}"/>`).join("")}</sheets>\n</workbook>`;

      const wbRels=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>\n${sheetNames.map((_,i)=>`<Relationship Id="rId${i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("\n")}\n</Relationships>`;

      const rootRels=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>\n</Relationships>`;

      const ct=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n<Default Extension="xml" ContentType="application/xml"/>\n<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>\n${sheetNames.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("\n")}\n<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>\n</Types>`;

      const files=[
        {name:"[Content_Types].xml",  data:ct},
        {name:"_rels/.rels",           data:rootRels},
        {name:"xl/workbook.xml",       data:wbXml},
        {name:"xl/_rels/workbook.xml.rels", data:wbRels},
        {name:"xl/sharedStrings.xml",  data:ssXml},
        ...sheetXmls.map((xml,i)=>({name:`xl/worksheets/sheet${i+1}.xml`,data:xml})),
      ];
      return toZip(files);
    }
  };
})();

// ── Helpers ───────────────────────────────────────────────────────────────────
function parseProfile(text) {
  return text.trim().split("\n")
    .map(line=>{
      const parts=line.split(/[,;\t]+/).map(s=>parseFloat(s.trim()));
      if(parts.length>=2&&!isNaN(parts[0])&&!isNaN(parts[1])) return {x:parts[0],y:parts[1]};
      return null;
    }).filter(Boolean).sort((a,b)=>a.x-b.x);
}
function interpY(profile,x){
  if(!profile.length) return 0;
  if(x<=profile[0].x) return profile[0].y;
  if(x>=profile[profile.length-1].x) return profile[profile.length-1].y;
  for(let i=0;i<profile.length-1;i++){
    if(x>=profile[i].x&&x<=profile[i+1].x){
      const t=(x-profile[i].x)/(profile[i+1].x-profile[i].x);
      return profile[i].y+t*(profile[i+1].y-profile[i].y);
    }
  }
  return 0;
}
function isValidHex(hex){return /^#[0-9A-Fa-f]{6}$/.test(hex);}
function num(v,d=4){return +parseFloat(v).toFixed(d);}

// ── Main component ────────────────────────────────────────────────────────────
export default function SoilVolumetrics(){
  const [profileText,setProfileText]=useState(DEFAULT_PROFILE);
  const [numHorizons,setNumHorizons]=useState(4);
  const [horizons,setHorizons]=useState(DEFAULT_HORIZONS);
  const [moundWidth,setMoundWidth]=useState(6);
  const [xA,setXA]=useState(2);
  const [xB,setXB]=useState(8);
  const [activeTab,setActiveTab]=useState("input");
  const [exportMsg,setExportMsg]=useState("");
  const [sessionMsg,setSessionMsg]=useState("");
  const [sessionJson,setSessionJson]=useState(null);
  const [showImport,setShowImport]=useState(false);
  const [importText,setImportText]=useState("");
  const sessionImportRef=useRef(null);
  // Zoom/pan state for 2D and true2D tabs
  const [view2D,setView2D]=useState({scale:1,tx:0,ty:0});
  const [viewTrue,setViewTrue]=useState({scale:1,tx:0,ty:0});
  const pan2DRef=useRef(null);
  const panTrueRef=useRef(null);

  const profile=useMemo(()=>parseProfile(profileText),[profileText]);
  const xMin=profile.length?profile[0].x:0;
  const xMax=profile.length?profile[profile.length-1].x:10;
  const moundLen=xMax-xMin;
  const yBase=useMemo(()=>profile.length?Math.min(...profile.map(p=>p.y)):0,[profile]);
  const yMax=useMemo(()=>profile.length?Math.max(...profile.map(p=>p.y)):0,[profile]);
  const xACl=Math.max(xMin,Math.min(xMax,Number(xA)||0));
  const xBCl=Math.max(xMin,Math.min(xMax,Number(xB)||0));
  const abDist=Math.abs(xBCl-xACl);
  const surfA=interpY(profile,xACl);
  const surfB=interpY(profile,xBCl);

  const handleNumHorizonsChange=n=>{
    const newN=parseInt(n); setNumHorizons(newN);
    setHorizons(prev=>{
      const u=[...prev];
      while(u.length<newN) u.push({name:HORIZON_NAMES[u.length]||`H${u.length+1}`,depthA:0,depthB:0,color:DEFAULT_HORIZON_COLORS[u.length%DEFAULT_HORIZON_COLORS.length]});
      return u.slice(0,newN);
    });
  };
  const updateHorizon=(i,field,value)=>setHorizons(prev=>prev.map((h,idx)=>idx===i?{...h,[field]:value}:h));

  // Session
  const exportSession=()=>{
    const s={version:"1.0",createdAt:new Date().toISOString(),profileText,numHorizons,horizons,moundWidth,xA,xB};
    setSessionJson(JSON.stringify(s,null,2));
  };
  const applyImport=()=>{
    try{
      const s=JSON.parse(importText);
      if(s.profileText!==undefined) setProfileText(s.profileText);
      if(s.numHorizons!==undefined) setNumHorizons(s.numHorizons);
      if(s.horizons!==undefined)    setHorizons(s.horizons);
      if(s.moundWidth!==undefined)  setMoundWidth(s.moundWidth);
      if(s.xA!==undefined)          setXA(s.xA);
      if(s.xB!==undefined)          setXB(s.xB);
      setSessionMsg("✓ Sesión importada"); setActiveTab("input");
      setShowImport(false); setImportText("");
    }catch{ setSessionMsg("✗ JSON inválido"); }
    setTimeout(()=>setSessionMsg(""),3500);
  };


  // Horizon planes
  const horizonPlanes=useMemo(()=>{
    if(abDist===0||profile.length<2) return [];
    const depsA=horizons.slice(0,numHorizons).map(h=>(parseFloat(h.depthA)||0)/100);
    const depsB=horizons.slice(0,numHorizons).map(h=>(parseFloat(h.depthB)||0)/100);
    const topA=[0,...depsA.slice(0,-1)], topB=[0,...depsB.slice(0,-1)];
    return horizons.slice(0,numHorizons).map((_,i)=>{
      const tElevA=surfA-topA[i], tElevB=surfB-topB[i];
      const bElevA=surfA-depsA[i], bElevB=surfB-depsB[i];
      const tSlope=(tElevB-tElevA)/(xBCl-xACl), bSlope=(bElevB-bElevA)/(xBCl-xACl);
      return{topAt:x=>tElevA+tSlope*(x-xACl),botAt:x=>bElevA+bSlope*(x-xACl),tElevA,tElevB,bElevA,bElevB};
    });
  },[horizons,numHorizons,surfA,surfB,xACl,xBCl,abDist,profile.length]);

  // Volume
  const results=useMemo(()=>{
    if(profile.length<2||abDist===0||!horizonPlanes.length) return{layers:[],totalVolume:0};
    const N=500,dx=moundLen/N;
    const xs=Array.from({length:N+1},(_,i)=>xMin+i*dx);
    const layers=horizons.slice(0,numHorizons).map((h,i)=>{
      const plane=horizonPlanes[i];
      const color=isValidHex(h.color)?h.color:DEFAULT_HORIZON_COLORS[i%DEFAULT_HORIZON_COLORS.length];
      const thicknesses=xs.map(x=>{
        const surf=interpY(profile,x);
        return Math.max(0,Math.min(surf,Math.max(yBase,plane.topAt(x)))-Math.min(surf,Math.max(yBase,plane.botAt(x))));
      });
      let vol=0; for(let j=0;j<N;j++) vol+=(thicknesses[j]+thicknesses[j+1])/2*dx; vol*=moundWidth;
      const avgThick=thicknesses.reduce((a,b)=>a+b,0)/thicknesses.length*100;
      const thA=Math.max(0,Math.min(surfA,Math.max(yBase,plane.tElevA))-Math.min(surfA,Math.max(yBase,plane.bElevA)))*100;
      const thB=Math.max(0,Math.min(surfB,Math.max(yBase,plane.tElevB))-Math.min(surfB,Math.max(yBase,plane.bElevB)))*100;
      return{name:h.name,color,volume:vol,avgThick,thickA:thA,thickB:thB,plane};
    });
    return{layers,totalVolume:layers.reduce((s,l)=>s+l.volume,0)};
  },[profile,horizons,numHorizons,moundWidth,moundLen,xMin,horizonPlanes,yBase,surfA,surfB,abDist]);

  // Excel export — pure JS, no external libraries
  const exportExcel=()=>{
    const sheets=[];

    // Sheet 1: Volúmenes
    const vRows=[
      ["ESTIMACIÓN VOLUMÉTRICA DE HORIZONTES DE SUELO"],[],
      ["PARÁMETROS GENERALES"],
      ["Longitud total eje (m)", num(moundLen)],
      ["Anchura transversal (m)", num(moundWidth)],
      ["Posición punto A (m)", num(xACl)],
      ["Posición punto B (m)", num(xBCl)],
      ["Distancia A→B (m)", num(abDist)],
      ["Elevación superficie A (m)", num(surfA)],
      ["Elevación superficie B (m)", num(surfB)],
      ["Elevación base Y (m)", num(yBase)],
      ["Elevación máxima Y (m)", num(yMax)],
      ["Altura máxima montículo (cm)", num((yMax-yBase)*100,2)],[],
      ["VOLÚMENES POR HORIZONTE"],
      ["Horizonte","Color Hex","Prof. A (cm)","Prof. B (cm)","Esp. A (cm)","Esp. B (cm)","Esp. Prom. (cm)","Volumen (m³)","% Total"],
    ];
    results.layers.forEach((l,i)=>{
      const pct=results.totalVolume>0?l.volume/results.totalVolume*100:0;
      vRows.push([l.name,l.color,num(parseFloat(horizons[i]?.depthA)||0,2),num(parseFloat(horizons[i]?.depthB)||0,2),num(l.thickA,2),num(l.thickB,2),num(l.avgThick,2),num(l.volume,6),num(pct,2)]);
    });
    vRows.push(["TOTAL","","","","","","",num(results.totalVolume,6),100]);
    sheets.push({name:"Volúmenes",rows:vRows,colWidths:[26,14,16,16,14,14,18,14,10]});

    // Sheet 2: Perfil
    const pRows=[["PERFIL TOPOGRÁFICO"],[],["X (m)","Y — Elevación (m)"],...profile.map(p=>[num(p.x),num(p.y)])];
    sheets.push({name:"Perfil Topográfico",rows:pRows,colWidths:[14,22]});

    // Sheet 3: Horizontes
    const hRows=[["HORIZONTES — CONFIGURACIÓN"],[],["#","Horizonte","Color Hex","Prof. A (cm)","Prof. B (cm)","Elev. techo A (m)","Elev. techo B (m)","Elev. base A (m)","Elev. base B (m)"]];
    results.layers.forEach((l,i)=>{
      const p=horizonPlanes[i];
      hRows.push([i+1,l.name,l.color,num(parseFloat(horizons[i]?.depthA)||0,2),num(parseFloat(horizons[i]?.depthB)||0,2),num(p.tElevA),num(p.tElevB),num(p.bElevA),num(p.bElevB)]);
    });
    sheets.push({name:"Horizontes",rows:hRows,colWidths:[5,14,12,14,14,18,18,18,18]});

    // Sheet 4: Espesores en X
    const N_exp=50, dx_exp=moundLen/N_exp;
    const tRows=[["ESPESORES POR HORIZONTE A LO LARGO DEL EJE"],[],["X (m)","Sup (m)",...results.layers.map(l=>`${l.name} (cm)`),"Suma (cm)"]];
    for(let j=0;j<=N_exp;j++){
      const x=xMin+j*dx_exp, surf=interpY(profile,x);
      const thks=results.layers.map((_,i)=>{
        const pl=horizonPlanes[i];
        return num(Math.max(0,Math.min(surf,Math.max(yBase,pl.topAt(x)))-Math.min(surf,Math.max(yBase,pl.botAt(x))))*100,3);
      });
      tRows.push([num(x,3),num(surf,4),...thks,num(thks.reduce((a,b)=>a+b,0),3)]);
    }
    sheets.push({name:"Espesores en X",rows:tRows,colWidths:[10,12,...results.layers.map(()=>14),14]});

    // Sheet 5: Metodología
    const mRows=[["METODOLOGÍA"],[],["Parámetro","Descripción"],
      ["X","Distancia horizontal [m]"],
      ["Y","Elevación absoluta de la superficie [m]"],
      ["Profundidades","Profundidad acumulada desde la superficie hasta la base del horizonte [cm]"],
      ["Puntos A y B","Posiciones de muestreo donde se midieron las profundidades"],
      ["Plano de horizonte","Línea recta: elev(x) = elevA + (elevB−elevA)·(x−xA)/(xB−xA)"],
      ["elevA","Sup(xA) − profA/100  [m]"],
      ["elevB","Sup(xB) − profB/100  [m]"],
      ["Espesor en x","Intersección del plano con el montículo, truncado a [yBase, surf(x)]"],
      ["Integración","Regla del trapecio, 500 pasos uniformes en X"],
      ["Volumen","V = ∫ espesor(x) · ancho · dx  [m³]"],
    ];
    sheets.push({name:"Metodología",rows:mRows,colWidths:[22,60]});

    try{
      const bytes=XLSXBuilder.generate(sheets);
      let binary=""; for(let i=0;i<bytes.length;i++) binary+=String.fromCharCode(bytes[i]);
      const b64=btoa(binary);
      const uri="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,"+b64;
      const a=document.createElement("a"); a.href=uri; a.download="volumetria_horizontes.xlsx"; a.click();
      setExportMsg("✓ Descargando volumetria_horizontes.xlsx");
    }catch(e){
      setExportMsg("✗ Error al generar el archivo");
      console.error(e);
    }
    setTimeout(()=>setExportMsg(""),4000);
  };

  // ── Interactive SVG Profile Chart ────────────────────────────────────────────
  const ProfileSVG = ({ trueAspect, view, setView, panRef }) => {
    const svgRef = useRef(null);
    const isDragging = useRef(false);
    const lastPos = useRef({x:0,y:0});
    const W=900, H=510;
    const pad={top:50,bottom:68,left:76,right:182};
    const dW=W-pad.left-pad.right, dH=H-pad.top-pad.bottom;
    if(profile.length<2) return <div style={{color:"#f87171",padding:"20px"}}>⚠ Al menos 2 puntos válidos.</div>;
    const yr=yMax-yBase||0.01, yLo=yBase-yr*0.08, yHi=yMax+yr*0.08;
    let baseScaleX,baseScaleY,offsetX=0,offsetY=0;
    if(trueAspect){
      const s=Math.min(dW/moundLen,dH/(yHi-yLo));
      baseScaleX=s;baseScaleY=s;offsetX=(dW-moundLen*s)/2;offsetY=(dH-(yHi-yLo)*s)/2;
    }else{baseScaleX=dW/moundLen;baseScaleY=dH/(yHi-yLo);}
    const {scale,tx,ty}=view;
    const toX=x=>pad.left+offsetX+(x-xMin)*baseScaleX;
    const toY=y=>pad.top+offsetY+(yHi-y)*baseScaleY;
    const N=300, xs=Array.from({length:N+1},(_,i)=>xMin+i*(moundLen/N));
    const surfs=xs.map(x=>interpY(profile,x));
    // Tick computation
    const rs=(yHi-yLo)/7,mg=Math.pow(10,Math.floor(Math.log10(rs||1))),ty_=Math.ceil(rs/mg)*mg||0.1;
    const yTicks=[]; for(let v=Math.ceil(yLo/ty_)*ty_;v<=yHi+1e-9;v+=ty_) yTicks.push(+v.toFixed(6));
    const xTicks=[]; for(let v=xMin;v<=xMax+1e-9;v+=moundLen/5) xTicks.push(+v.toFixed(6));

    const handleWheel = (e) => {
      e.preventDefault();
      const rect = svgRef.current.getBoundingClientRect();
      const mx = (e.clientX - rect.left) * (W / rect.width);
      const my = (e.clientY - rect.top) * (H / rect.height);
      const delta = e.deltaY < 0 ? 1.15 : 1/1.15;
      const newScale = Math.max(0.5, Math.min(20, scale * delta));
      const newTx = mx - (mx - tx) * (newScale / scale);
      const newTy = my - (my - ty) * (newScale / scale);
      setView({scale:newScale,tx:newTx,ty:newTy});
    };
    const handleMouseDown = (e) => { isDragging.current=true; lastPos.current={x:e.clientX,y:e.clientY}; };
    const handleMouseMove = (e) => {
      if(!isDragging.current) return;
      const rect = svgRef.current.getBoundingClientRect();
      const scaleRatio = W / rect.width;
      const dx=(e.clientX-lastPos.current.x)*scaleRatio;
      const dy=(e.clientY-lastPos.current.y)*scaleRatio;
      lastPos.current={x:e.clientX,y:e.clientY};
      setView(v=>({...v,tx:v.tx+dx,ty:v.ty+dy}));
    };
    const handleMouseUp = () => { isDragging.current=false; };
    const handleTouchStart = (e) => { if(e.touches.length===1){isDragging.current=true;lastPos.current={x:e.touches[0].clientX,y:e.touches[0].clientY};} };
    const handleTouchMove = (e) => {
      if(!isDragging.current||e.touches.length!==1) return;
      const rect=svgRef.current.getBoundingClientRect();
      const scaleRatio=W/rect.width;
      const dx=(e.touches[0].clientX-lastPos.current.x)*scaleRatio;
      const dy=(e.touches[0].clientY-lastPos.current.y)*scaleRatio;
      lastPos.current={x:e.touches[0].clientX,y:e.touches[0].clientY};
      setView(v=>({...v,tx:v.tx+dx,ty:v.ty+dy}));
    };
    const handleTouchEnd = () => { isDragging.current=false; };
    const resetView = () => setView({scale:1,tx:0,ty:0});

    // horizon layer paths
    const layerPaths = results.layers.map(({color,plane},li)=>{
      const fwd=xs.map((x,i)=>{const ct=Math.min(surfs[i],Math.max(yBase,plane.topAt(x)));return`${toX(x)},${toY(ct)}`;});
      const bwd=[...xs].reverse().map((x,i)=>{const ri=xs.length-1-i;const cb=Math.min(surfs[ri],Math.max(yBase,plane.botAt(x)));return`${toX(x)},${toY(cb)}`;});
      return {color, d:`M ${fwd.join(" L ")} L ${bwd.join(" L ")} Z`};
    });
    const surfPath=`M ${xs.map((x,i)=>`${toX(x)},${toY(surfs[i])}`).join(" L ")}`;

    return (
      <div style={{position:"relative",userSelect:"none"}}>
        <div style={{display:"flex",gap:"8px",marginBottom:"6px",alignItems:"center",flexWrap:"wrap"}}>
          <button onClick={resetView} style={{padding:"4px 12px",fontSize:"10px",letterSpacing:"1px",background:"rgba(127,212,160,0.1)",color:"#7FD4A0",border:"1px solid rgba(127,212,160,0.3)",borderRadius:"4px",cursor:"pointer",fontFamily:"inherit"}}>⟲ RESET VISTA</button>
          <button onClick={()=>setView(v=>({...v,scale:Math.min(20,v.scale*1.3)}))} style={{padding:"4px 12px",fontSize:"14px",background:"rgba(127,212,160,0.1)",color:"#7FD4A0",border:"1px solid rgba(127,212,160,0.3)",borderRadius:"4px",cursor:"pointer"}}>＋</button>
          <button onClick={()=>setView(v=>({...v,scale:Math.max(0.5,v.scale/1.3)}))} style={{padding:"4px 12px",fontSize:"14px",background:"rgba(127,212,160,0.1)",color:"#7FD4A0",border:"1px solid rgba(127,212,160,0.3)",borderRadius:"4px",cursor:"pointer"}}>－</button>
          <span style={{fontSize:"10px",color:"#64748b",letterSpacing:"0.5px"}}>Zoom: {scale.toFixed(2)}× · Rueda del ratón para zoom · Arrastra para mover</span>
        </div>
        <svg ref={svgRef} width={W} height={H} style={{width:"100%",display:"block",borderRadius:"4px",background:"#0a0d14",cursor:isDragging.current?"grabbing":"grab",touchAction:"none"}}
          onWheel={handleWheel} onMouseDown={handleMouseDown} onMouseMove={handleMouseMove} onMouseUp={handleMouseUp} onMouseLeave={handleMouseUp}
          onTouchStart={handleTouchStart} onTouchMove={handleTouchMove} onTouchEnd={handleTouchEnd}>
          <defs>
            <clipPath id={`chartClip${trueAspect?"T":"F"}`}>
              <rect x={pad.left} y={pad.top} width={dW} height={dH}/>
            </clipPath>
          </defs>
          {/* Background axes */}
          <text x={W/2-pad.right/2} y={26} textAnchor="middle" fill="#7FD4A0" fontFamily="monospace" fontSize="13" fontWeight="bold">
            {trueAspect?"Sección 1:1 sin distorsión":"Perfil Longitudinal — Planos rectos"}
          </text>
          {/* Y axis ticks (static) */}
          {yTicks.map(v=>(
            <g key={v}>
              <line x1={pad.left-3} y1={toY(v)} x2={pad.left} y2={toY(v)} stroke="#444"/>
              <text x={pad.left-6} y={toY(v)+4} textAnchor="end" fill="#aaa" fontFamily="monospace" fontSize="10">{v.toFixed(2)}</text>
            </g>
          ))}
          {/* X axis ticks (static) */}
          {xTicks.map(v=>(
            <g key={v}>
              <line x1={toX(v)} y1={H-pad.bottom} x2={toX(v)} y2={H-pad.bottom+4} stroke="#444"/>
              <text x={toX(v)} y={H-pad.bottom+15} textAnchor="middle" fill="#aaa" fontFamily="monospace" fontSize="10">{v.toFixed(1)}</text>
            </g>
          ))}
          <text x={W/2-pad.right/2} y={H-4} textAnchor="middle" fill="#ccc" fontFamily="monospace" fontSize="11">Distancia X (m)</text>
          <text transform={`translate(14,${H/2}) rotate(-90)`} textAnchor="middle" fill="#ccc" fontFamily="monospace" fontSize="11">Elevación Y (m)</text>
          <text x={pad.left+4} y={H-pad.bottom+50} fill="#64748b" fontFamily="monospace" fontSize="10">Y base = {yBase.toFixed(3)} m</text>
          {/* Axes border */}
          <line x1={pad.left} y1={pad.top} x2={pad.left} y2={H-pad.bottom} stroke="#555"/>
          <line x1={pad.left} y1={H-pad.bottom} x2={W-pad.right} y2={H-pad.bottom} stroke="#555"/>
          {/* True aspect 1m scale bars */}
          {trueAspect&&(()=>{
            const bx=pad.left+offsetX+6,by0=toY(yLo),by1=toY(yLo+1),bx1=toX(xMin+1);
            return(<g>
              <line x1={bx} y1={by0} x2={bx1} y2={by0} stroke="rgba(255,255,100,0.55)" strokeWidth="1.5"/>
              <line x1={bx} y1={by0} x2={bx} y2={by1} stroke="rgba(255,255,100,0.55)" strokeWidth="1.5"/>
              <text x={bx1+3} y={by0+4} fill="rgba(255,255,100,0.7)" fontFamily="monospace" fontSize="9">1m</text>
              <text x={bx+4} y={by1+10} fill="rgba(255,255,100,0.7)" fontFamily="monospace" fontSize="9">1m</text>
              <text x={W-pad.right-4} y={pad.top-8} textAnchor="end" fill="rgba(255,255,100,0.5)" fontFamily="monospace" fontSize="9">escala 1:1</text>
            </g>);
          })()}
          {/* Zoomable/pannable content */}
          <g clipPath={`url(#chartClip${trueAspect?"T":"F"})`}>
            <g transform={`translate(${tx + pad.left*(1-scale)},${ty + pad.top*(1-scale)}) scale(${scale})`}>
              {/* Horizon fills */}
              {[...layerPaths].reverse().map((lp,i)=>(
                <path key={i} d={lp.d} fill={lp.color} stroke="rgba(0,0,0,0.4)" strokeWidth={0.8/scale}/>
              ))}
              {/* Dashed horizon planes */}
              {horizonPlanes.map((pl,li)=>
                [[pl.topAt,li>0],[pl.botAt,true]].map(([fn,draw],j)=>draw?(
                  <line key={`${li}-${j}`} x1={toX(xMin)} y1={toY(fn(xMin))} x2={toX(xMax)} y2={toY(fn(xMax))}
                    stroke="rgba(255,255,255,0.28)" strokeWidth={1.2/scale} strokeDasharray={`${6/scale},${4/scale}`}/>
                ):null)
              )}
              {/* Surface profile */}
              <polyline points={xs.map((x,i)=>`${toX(x)},${toY(surfs[i])}`).join(" ")} fill="none" stroke="#7FD4A0" strokeWidth={2.5/scale}/>
              {/* Profile points */}
              {profile.map((p,i)=><circle key={i} cx={toX(p.x)} cy={toY(p.y)} r={4/scale} fill="#7FD4A0"/>)}
              {/* Horizon labels */}
              {results.layers.map(({name,plane},i)=>{
                const mx=xMin+moundLen/2,ms=interpY(profile,mx);
                const et=Math.min(ms,Math.max(yBase,plane.topAt(mx))),eb=Math.min(ms,Math.max(yBase,plane.botAt(mx)));
                if(Math.abs(toY(eb)-toY(et))<12/scale) return null;
                return <text key={i} x={toX(mx)} y={toY((et+eb)/2)+4/scale} textAnchor="middle" fill="rgba(255,255,255,0.9)" fontFamily="monospace" fontSize={11/scale} fontWeight="bold">{name}</text>;
              })}
              {/* A and B markers */}
              {[{x:xACl,label:"A",col:"#FF6B6B"},{x:xBCl,label:"B",col:"#4ECDC4"}].map(pt=>{
                const px=toX(pt.x),sy=interpY(profile,pt.x);
                return(<g key={pt.label}>
                  <line x1={px} y1={pad.top} x2={px} y2={H-pad.bottom} stroke={pt.col+"88"} strokeWidth={1.5/scale} strokeDasharray={`${5/scale},${4/scale}`}/>
                  <circle cx={px} cy={toY(sy)} r={6/scale} fill={pt.col}/>
                  <text x={px} y={toY(sy)-10/scale} textAnchor="middle" fill="#fff" fontFamily="monospace" fontSize={12/scale} fontWeight="bold">{pt.label}</text>
                  <text x={px} y={H-pad.bottom+15/scale} textAnchor="middle" fill={pt.col} fontFamily="monospace" fontSize={10/scale}>x={pt.x.toFixed(2)}m</text>
                </g>);
              })}
              {/* A→B bracket */}
              {abDist>0&&(()=>{
                const bY=H-pad.bottom+30/scale;
                return(<g>
                  <path d={`M ${toX(xACl)},${bY-3/scale} L ${toX(xACl)},${bY} L ${toX(xBCl)},${bY} L ${toX(xBCl)},${bY-3/scale}`} fill="none" stroke="#aaa" strokeWidth={1/scale}/>
                  <text x={(toX(xACl)+toX(xBCl))/2} y={bY+12/scale} textAnchor="middle" fill="#aaa" fontFamily="monospace" fontSize={10/scale}>A→B = {abDist.toFixed(2)} m</text>
                </g>);
              })()}
            </g>
          </g>
          {/* Legend (static, outside zoom) */}
          {results.layers.map((l,i)=>(
            <g key={i}>
              <rect x={W-pad.right+14} y={pad.top+i*26} width={14} height={14} fill={l.color}/>
              <text x={W-pad.right+32} y={pad.top+i*26+11} fill="#ddd" fontFamily="monospace" fontSize="10">{l.name}  {l.volume.toFixed(3)} m³</text>
            </g>
          ))}
        </svg>
      </div>
    );
  };

  const SBtn=({col,onClick,children,disabled})=>(
    <button onClick={onClick} disabled={disabled} style={{padding:"7px 14px",fontSize:"11px",letterSpacing:"0.8px",background:"rgba(0,0,0,0.2)",color:disabled?"#555":col,border:`1px solid ${disabled?"#333":col+"55"}`,borderRadius:"4px",cursor:disabled?"not-allowed":"pointer",fontFamily:"inherit",fontWeight:"bold"}}>{children}</button>
  );

  return(
    <div style={{minHeight:"100vh",background:"linear-gradient(135deg,#0a0d14 0%,#111827 50%,#0d1f15 100%)",color:"#e2e8f0",fontFamily:"'Courier New',monospace",padding:"16px"}}>
      <div style={{textAlign:"center",marginBottom:"14px"}}>
        <div style={{fontSize:"10px",letterSpacing:"4px",color:"#6B8E5E",marginBottom:"4px"}}>HERRAMIENTA DE ANÁLISIS EDÁFICO</div>
        <h1 style={{fontSize:"22px",fontWeight:"900",color:"#7FD4A0",margin:0}}>ESTIMACIÓN VOLUMÉTRICA</h1>
        <div style={{fontSize:"11px",color:"#64748b",marginTop:"4px"}}>X·Y en m · Profundidades en cm · Planos rectos · Colores HEX · Sesiones exportables</div>
      </div>

      <div style={{display:"flex",gap:"8px",justifyContent:"center",marginBottom:"12px",flexWrap:"wrap",alignItems:"center"}}>
        <SBtn col="#7FD4A0" onClick={exportSession}>⬆ Exportar sesión</SBtn>
        <SBtn col="#4ECDC4" onClick={()=>setShowImport(true)}>⬇ Importar sesión</SBtn>
        {sessionMsg&&<span style={{fontSize:"11px",color:"#7FD4A0",padding:"4px 10px",background:"rgba(127,212,160,0.08)",borderRadius:"4px"}}>{sessionMsg}</span>}
      </div>

      {sessionJson&&(
        <div style={{position:"fixed",top:0,left:0,width:"100%",height:"100%",background:"rgba(0,0,0,0.8)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:"20px",boxSizing:"border-box"}}>
          <div style={{background:"#111827",border:"1px solid rgba(127,212,160,0.35)",borderRadius:"10px",padding:"20px",maxWidth:"700px",width:"100%",maxHeight:"85vh",display:"flex",flexDirection:"column",gap:"12px"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
              <span style={{color:"#7FD4A0",fontFamily:"monospace",fontSize:"13px",fontWeight:"bold",letterSpacing:"1px"}}>SESIÓN EXPORTADA</span>
              <button onClick={()=>setSessionJson(null)} style={{background:"none",border:"none",color:"#64748b",fontSize:"20px",cursor:"pointer",lineHeight:1,padding:"0 4px"}}>✕</button>
            </div>
            <div style={{fontSize:"11px",color:"#64748b",lineHeight:"1.5"}}>
              Copia este JSON y guárdalo en un archivo <code style={{color:"#a3e4c0"}}>.json</code>. Úsalo con "Importar sesión" para restaurar esta configuración en el futuro.
            </div>
            <textarea readOnly value={sessionJson} onClick={e=>e.target.select()}
              style={{flex:1,minHeight:"300px",background:"rgba(0,0,0,0.5)",border:"1px solid rgba(127,212,160,0.2)",borderRadius:"6px",color:"#a3e4c0",fontFamily:"monospace",fontSize:"11px",padding:"12px",resize:"vertical",outline:"none",lineHeight:"1.6"}}
            />
            <div style={{display:"flex",gap:"8px",justifyContent:"flex-end",flexWrap:"wrap"}}>
              <SBtn col="#7FD4A0" onClick={()=>{
                if(navigator.clipboard){navigator.clipboard.writeText(sessionJson).then(()=>{setSessionMsg("✓ Copiado al portapapeles");setSessionJson(null);setTimeout(()=>setSessionMsg(""),3000);}).catch(()=>setSessionMsg("Selecciona el texto arriba y copia con Ctrl+C"));}
                else{setSessionMsg("Selecciona el texto arriba y copia con Ctrl+C");}
              }}>📋 Copiar al portapapeles</SBtn>
              <SBtn col="#64748b" onClick={()=>setSessionJson(null)}>Cerrar</SBtn>
            </div>
          </div>
        </div>
      )}

      {showImport&&(
        <div style={{position:"fixed",top:0,left:0,width:"100%",height:"100%",background:"rgba(0,0,0,0.8)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:"20px",boxSizing:"border-box"}}>
          <div style={{background:"#111827",border:"1px solid rgba(78,205,196,0.35)",borderRadius:"10px",padding:"20px",maxWidth:"700px",width:"100%",maxHeight:"85vh",display:"flex",flexDirection:"column",gap:"12px"}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
              <span style={{color:"#4ECDC4",fontFamily:"monospace",fontSize:"13px",fontWeight:"bold",letterSpacing:"1px"}}>IMPORTAR SESIÓN</span>
              <button onClick={()=>{setShowImport(false);setImportText("");}} style={{background:"none",border:"none",color:"#64748b",fontSize:"20px",cursor:"pointer",lineHeight:1,padding:"0 4px"}}>✕</button>
            </div>
            <div style={{fontSize:"11px",color:"#64748b"}}>Pega aquí el JSON de una sesión exportada anteriormente.</div>
            <textarea value={importText} onChange={e=>setImportText(e.target.value)}
              placeholder='{"version":"1.0","profileText":"0, 0.10\n...",...}'
              style={{flex:1,minHeight:"300px",background:"rgba(0,0,0,0.5)",border:"1px solid rgba(78,205,196,0.2)",borderRadius:"6px",color:"#a3e4c0",fontFamily:"monospace",fontSize:"11px",padding:"12px",resize:"vertical",outline:"none",lineHeight:"1.6"}}
            />
            <div style={{display:"flex",gap:"8px",justifyContent:"flex-end"}}>
              <SBtn col="#4ECDC4" onClick={applyImport}>⬇ Cargar sesión</SBtn>
              <SBtn col="#64748b" onClick={()=>{setShowImport(false);setImportText("");}}>Cancelar</SBtn>
            </div>
          </div>
        </div>
      )}

      <div style={{display:"flex",gap:"4px",marginBottom:"16px",justifyContent:"center",flexWrap:"wrap"}}>
        {[{id:"input",label:"⚙ PARÁMETROS"},{id:"results",label:"📊 RESULTADOS"},{id:"2d",label:"📐 PERFIL 2D"},{id:"true2d",label:"📏 ESCALA 1:1"}].map(tab=>(
          <button key={tab.id} onClick={()=>setActiveTab(tab.id)} style={{padding:"8px 16px",fontSize:"11px",letterSpacing:"1px",background:activeTab===tab.id?"#7FD4A0":"rgba(127,212,160,0.08)",color:activeTab===tab.id?"#0a0d14":"#7FD4A0",border:"1px solid "+(activeTab===tab.id?"#7FD4A0":"rgba(127,212,160,0.2)"),borderRadius:"4px",cursor:"pointer",fontFamily:"inherit",fontWeight:"bold",transition:"all 0.2s"}}>{tab.label}</button>
        ))}
      </div>

      {activeTab==="input"&&(
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"16px",maxWidth:"980px",margin:"0 auto"}}>
          <div style={CS}>
            <div style={ST}>TABLA DE PERFIL TOPOGRÁFICO</div>
            <div style={{fontSize:"11px",color:"#64748b",marginBottom:"8px",lineHeight:"1.6"}}><strong style={{color:"#7FD4A0"}}>X (m)</strong> distancia horizontal · <strong style={{color:"#7FD4A0"}}>Y (m)</strong> elevación superficie. Un par por línea.</div>
            <textarea value={profileText} onChange={e=>setProfileText(e.target.value)} rows={10} style={{width:"100%",boxSizing:"border-box",background:"rgba(0,0,0,0.4)",border:"1px solid rgba(127,212,160,0.25)",borderRadius:"6px",color:"#a3e4c0",fontFamily:"'Courier New',monospace",fontSize:"13px",padding:"10px",resize:"vertical",outline:"none",lineHeight:"1.7"}} placeholder={"0, 0.10\n1, 0.50\n..."}/>
            {profile.length<2?<div style={{marginTop:"6px",color:"#f87171",fontSize:"11px"}}>⚠ Al menos 2 puntos válidos.</div>:<div style={{marginTop:"6px",color:"#7FD4A0",fontSize:"11px",lineHeight:"1.8"}}>✓ {profile.length} puntos · X: {xMin.toFixed(2)}–{xMax.toFixed(2)} m · Y: {yBase.toFixed(3)}–{yMax.toFixed(3)} m</div>}
            <div style={{marginTop:"14px"}}>
              <div style={ST}>POSICIÓN DE PUNTOS A Y B (m)</div>
              {[{label:"A",state:xA,setter:setXA,col:"#FF6B6B"},{label:"B",state:xB,setter:setXB,col:"#4ECDC4"}].map(pt=>(
                <label key={pt.label} style={LS}><span style={{display:"flex",alignItems:"center",gap:"8px"}}><span style={{width:"12px",height:"12px",borderRadius:"50%",background:pt.col,display:"inline-block"}}/><strong style={{color:pt.col}}>{pt.label}</strong></span><input type="number" step="0.1" value={pt.state} onChange={e=>pt.setter(e.target.value)} style={{...IS,borderColor:pt.col+"66"}}/></label>
              ))}
              {abDist===0?<div style={{color:"#f87171",fontSize:"11px",marginTop:"6px"}}>⚠ A y B deben estar en posiciones distintas.</div>:<div style={{color:"#7FD4A0",fontSize:"11px",marginTop:"6px"}}>✓ A→B = {abDist.toFixed(2)} m · Sup(A) = {surfA.toFixed(3)} m · Sup(B) = {surfB.toFixed(3)} m</div>}
            </div>
            <div style={{marginTop:"14px"}}>
              <div style={ST}>ANCHURA TRANSVERSAL (m)</div>
              <label style={LS}><span>Ancho del montículo</span><input type="number" min="0.1" step="0.1" value={moundWidth} onChange={e=>setMoundWidth(parseFloat(e.target.value)||1)} style={IS}/></label>
            </div>
          </div>

          <div style={CS}>
            <div style={ST}>HORIZONTES DE SUELO</div>
            <label style={LS}><span>Número de horizontes</span><select value={numHorizons} onChange={e=>handleNumHorizonsChange(e.target.value)} style={{...IS,cursor:"pointer",width:"80px"}}>{[...Array(15)].map((_,i)=><option key={i+1} value={i+1}>{i+1}</option>)}</select></label>
            <div style={{marginTop:"8px",padding:"10px",background:"rgba(127,212,160,0.05)",border:"1px solid rgba(127,212,160,0.1)",borderRadius:"6px",fontSize:"11px",color:"#94a3b8",lineHeight:"1.6"}}>Profundidad acumulada desde la superficie en <strong style={{color:"#7FD4A0"}}>cm</strong>. Haz clic en el cuadro o edita el código HEX.</div>
            <div style={{display:"grid",gridTemplateColumns:"62px 64px 1fr 1fr",gap:"6px",marginTop:"12px",marginBottom:"6px",fontSize:"10px",letterSpacing:"0.8px"}}>
              <span style={{color:"#6B8E5E"}}>COLOR</span><span style={{color:"#6B8E5E"}}>HORIZ.</span>
              <span style={{color:"#FF6B6B"}}>PROF. en A (cm)</span><span style={{color:"#4ECDC4"}}>PROF. en B (cm)</span>
            </div>
            <div style={{overflowY:"auto",maxHeight:"400px"}}>
              {horizons.slice(0,numHorizons).map((h,i)=>{
                const vc=isValidHex(h.color)?h.color:DEFAULT_HORIZON_COLORS[i%DEFAULT_HORIZON_COLORS.length];
                return(
                  <div key={i} style={{marginBottom:"10px"}}>
                    <div style={{display:"grid",gridTemplateColumns:"62px 64px 1fr 1fr",gap:"6px",alignItems:"center"}}>
                      <div style={{position:"relative",width:"28px",height:"28px"}}>
                        <div style={{width:"28px",height:"28px",borderRadius:"5px",background:vc,border:"2px solid rgba(255,255,255,0.2)",cursor:"pointer"}}/>
                        <input type="color" value={vc} onChange={e=>updateHorizon(i,"color",e.target.value)} style={{position:"absolute",top:0,left:0,width:"28px",height:"28px",opacity:0,cursor:"pointer",border:"none",padding:0}} title="Clic para selector"/>
                      </div>
                      <input value={h.name} onChange={e=>updateHorizon(i,"name",e.target.value)} style={{...IS,width:"100%",boxSizing:"border-box",padding:"5px 8px"}}/>
                      <input type="number" min="0" step="1" value={h.depthA} onChange={e=>updateHorizon(i,"depthA",parseFloat(e.target.value)||0)} style={{...IS,width:"100%",boxSizing:"border-box",padding:"5px 8px",borderColor:"rgba(255,107,107,0.4)"}}/>
                      <input type="number" min="0" step="1" value={h.depthB} onChange={e=>updateHorizon(i,"depthB",parseFloat(e.target.value)||0)} style={{...IS,width:"100%",boxSizing:"border-box",padding:"5px 8px",borderColor:"rgba(78,205,196,0.4)"}}/>
                    </div>
                    <div style={{display:"flex",alignItems:"center",gap:"6px",marginTop:"4px"}}>
                      <span style={{fontSize:"10px",color:"#64748b"}}>HEX:</span>
                      <input value={h.color} onChange={e=>updateHorizon(i,"color",e.target.value)} placeholder="#RRGGBB" style={{...IS,width:"90px",padding:"3px 7px",fontSize:"11px",borderColor:isValidHex(h.color)?"rgba(127,212,160,0.3)":"rgba(248,113,113,0.6)"}}/>
                      {!isValidHex(h.color)&&<span style={{fontSize:"10px",color:"#f87171"}}>⚠ inválido</span>}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {activeTab==="results"&&(
        <div style={{maxWidth:"920px",margin:"0 auto"}}>
          <div style={CS}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:"8px",marginBottom:"4px"}}>
              <div style={ST}>VOLÚMENES — MONTÍCULO COMPLETO</div>
              <div style={{display:"flex",alignItems:"center",gap:"10px",flexWrap:"wrap"}}>
                {exportMsg&&<span style={{fontSize:"11px",color:"#7FD4A0"}}>{exportMsg}</span>}
                <SBtn col="#4ECDC4" onClick={exportExcel}>⬇ Exportar Excel</SBtn>
              </div>
            </div>
            <div style={{overflowX:"auto"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:"12px"}}>
                <thead><tr style={{borderBottom:"1px solid rgba(127,212,160,0.2)"}}>
                  {["Horizonte","Color","Esp. A (cm)","Esp. B (cm)","Esp. Prom. (cm)","Volumen (m³)","% Total"].map(h=>(
                    <th key={h} style={{padding:"10px 12px",textAlign:"right",color:"#7FD4A0",fontSize:"10px",fontWeight:"normal",letterSpacing:"0.5px",textTransform:"uppercase"}}>{h}</th>
                  ))}
                </tr></thead>
                <tbody>
                  {results.layers.map((l,i)=>(
                    <tr key={i} style={{borderBottom:"1px solid rgba(255,255,255,0.05)"}}>
                      <td style={{padding:"10px 12px",textAlign:"right"}}><span style={{display:"inline-flex",alignItems:"center",gap:"8px"}}><span style={{width:"13px",height:"13px",background:l.color,borderRadius:"3px",display:"inline-block",border:"1px solid rgba(255,255,255,0.2)"}}/><strong>{l.name}</strong></span></td>
                      <td style={{padding:"10px 12px",textAlign:"right"}}><code style={{fontSize:"10px",color:"#94a3b8"}}>{l.color}</code></td>
                      <td style={{padding:"10px 12px",textAlign:"right"}}>{l.thickA.toFixed(1)}</td>
                      <td style={{padding:"10px 12px",textAlign:"right"}}>{l.thickB.toFixed(1)}</td>
                      <td style={{padding:"10px 12px",textAlign:"right"}}>{l.avgThick.toFixed(1)}</td>
                      <td style={{padding:"10px 12px",textAlign:"right",color:"#7FD4A0",fontWeight:"bold"}}>{l.volume.toFixed(4)}</td>
                      <td style={{padding:"10px 12px",textAlign:"right"}}>
                        <div style={{display:"flex",alignItems:"center",justifyContent:"flex-end",gap:"8px"}}>
                          <div style={{width:"50px",height:"8px",background:"rgba(255,255,255,0.08)",borderRadius:"4px",overflow:"hidden"}}><div style={{width:`${results.totalVolume>0?l.volume/results.totalVolume*100:0}%`,height:"100%",background:l.color,borderRadius:"4px"}}/></div>
                          {results.totalVolume>0?(l.volume/results.totalVolume*100).toFixed(1):"0.0"}%
                        </div>
                      </td>
                    </tr>
                  ))}
                  <tr style={{borderTop:"2px solid rgba(127,212,160,0.4)",fontWeight:"bold"}}>
                    <td colSpan={5} style={{padding:"12px",textAlign:"right",color:"#7FD4A0"}}>VOLUMEN TOTAL</td>
                    <td style={{padding:"12px",textAlign:"right",color:"#7FD4A0",fontSize:"16px"}}>{results.totalVolume.toFixed(4)} m³</td>
                    <td style={{padding:"12px",textAlign:"right"}}>100%</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:"12px",marginTop:"12px"}}>
            {[{label:"Longitud total",val:`${moundLen.toFixed(2)} m`},{label:"A → B",val:`${abDist.toFixed(2)} m`,sub:`x=${xACl.toFixed(2)}→${xBCl.toFixed(2)}`},{label:"Anchura",val:`${moundWidth} m`},{label:"Altura máxima",val:`${((yMax-yBase)*100).toFixed(1)} cm`}].map(s=>(
              <div key={s.label} style={{...CS,textAlign:"center",padding:"14px"}}>
                <div style={{fontSize:"18px",fontWeight:"900",color:"#7FD4A0"}}>{s.val}</div>
                {s.sub&&<div style={{fontSize:"9px",color:"#4ECDC4",marginTop:"2px"}}>{s.sub}</div>}
                <div style={{fontSize:"10px",color:"#64748b",marginTop:"4px",letterSpacing:"1px"}}>{s.label.toUpperCase()}</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {activeTab==="2d"&&(<div style={{maxWidth:"960px",margin:"0 auto"}}>
        <div style={{...CS,marginBottom:"8px",fontSize:"11px",color:"#94a3b8"}}>Ejes independientemente escalados para mejor visualización de horizontes.</div>
        <div style={CS}><ProfileSVG trueAspect={false} view={view2D} setView={setView2D} panRef={pan2DRef}/></div>
      </div>)}

      {activeTab==="true2d"&&(<div style={{maxWidth:"960px",margin:"0 auto"}}>
        <div style={{...CS,marginBottom:"8px",fontSize:"11px",color:"#94a3b8"}}><strong style={{color:"#7FD4A0"}}>Escala 1:1</strong> — 1 unidad horizontal = 1 unidad vertical (metros). Las barras amarillas indican 1 m de referencia.</div>
        <div style={CS}><ProfileSVG trueAspect={true} view={viewTrue} setView={setViewTrue} panRef={panTrueRef}/></div>
      </div>)}
    </div>
  );
}

const CS={background:"rgba(255,255,255,0.04)",border:"1px solid rgba(127,212,160,0.12)",borderRadius:"8px",padding:"16px"};
const ST={fontSize:"10px",letterSpacing:"2px",color:"#7FD4A0",marginBottom:"10px",marginTop:"10px",textTransform:"uppercase",borderBottom:"1px solid rgba(127,212,160,0.15)",paddingBottom:"6px"};
const LS={display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"8px",fontSize:"12px",color:"#94a3b8"};
const IS={background:"rgba(0,0,0,0.3)",border:"1px solid rgba(127,212,160,0.2)",borderRadius:"4px",color:"#e2e8f0",padding:"6px 10px",fontSize:"12px",fontFamily:"'Courier New',monospace",width:"110px",outline:"none"};
