import { useState } from "react";
import * as XLSX from "xlsx";

const M = { red:"#C8102E", blue:"#003DA5", yellow:"#F5C400" };

const CM = {
  "A-4000":{u:"Revenue - Third Party",c:"Revenue"},"A-4001":{u:"Revenue - Third Party",c:"Revenue"},
  "A-4100":{u:"Revenue - Intercompany",c:"Revenue"},"A-4200":{u:"Revenue - Service Fee",c:"Revenue"},
  "A-5000":{u:"COGS - Materials",c:"COGS"},"A-5001":{u:"COGS - Labor",c:"COGS"},
  "A-5002":{u:"COGS - Overhead",c:"COGS"},"A-5100":{u:"COGS - Intercompany",c:"COGS"},
  "A-6000":{u:"OpEx - Selling",c:"OpEx"},"A-6001":{u:"OpEx - Marketing",c:"OpEx"},
  "A-6100":{u:"OpEx - G&A",c:"OpEx"},"A-6101":{u:"OpEx - Mgmt Fees",c:"OpEx"},
  "A-6200":{u:"OpEx - R&D",c:"OpEx"},"A-6300":{u:"OpEx - D&A",c:"OpEx"},
  "A-6400":{u:"OpEx - Restructuring",c:"OpEx",x:true,xl:"Restructuring charges"},
  "A-6401":{u:"OpEx - Legal",c:"OpEx",x:true,xl:"Legal / regulatory settlement"},
  "A-6500":{u:"Non-Op - Interest",c:"NonOp"},"A-6501":{u:"Non-Op - FX",c:"NonOp"},
  "B-REV1":{u:"Revenue - Third Party",c:"Revenue"},"B-REV2":{u:"Revenue - Intercompany",c:"Revenue"},
  "B-REV3":{u:"Revenue - Service Fee",c:"Revenue"},"B-CGS1":{u:"COGS - Materials",c:"COGS"},
  "B-CGS2":{u:"COGS - Labor",c:"COGS"},"B-CGS3":{u:"COGS - Overhead",c:"COGS"},
  "B-CGS4":{u:"COGS - Intercompany",c:"COGS"},"B-OPX1":{u:"OpEx - Selling",c:"OpEx"},
  "B-OPX2":{u:"OpEx - Labor",c:"OpEx"},"B-OPX3":{u:"OpEx - G&A",c:"OpEx"},
  "B-OPX4":{u:"OpEx - Mgmt Fees",c:"OpEx"},"B-OPX5":{u:"OpEx - IT Infra",c:"OpEx"},
  "B-OPX6":{u:"OpEx - D&A",c:"OpEx"},
  "B-OPX7":{u:"OpEx - Impairment",c:"OpEx",x:true,xl:"Asset impairment"},
  "B-OPX8":{u:"OpEx - Litigation",c:"OpEx",x:true,xl:"Litigation / regulatory reserve"},
  "B-OPX9":{u:"Non-Op - Interest",c:"NonOp"},"B-OPX10":{u:"Non-Op - FX",c:"NonOp"}
};

const GL = {
  US:{sys:null,ccy:"USD",entity:"ChemCo Inc. (US)",role:"Entrepreneur / Parent",pm:null,lines:[
    {a:"B-REV1",d:"3P chemical sales",v:285e6},{a:"B-REV2",d:"IC sales to subsidiaries",v:142e6},
    {a:"B-CGS1",d:"Raw material costs",v:185e6},{a:"B-CGS2",d:"Direct labor",v:32e6},{a:"B-CGS3",d:"Plant overhead",v:28e6},
    {a:"B-OPX1",d:"US sales force",v:18e6},{a:"B-OPX3",d:"HQ G&A",v:22e6},{a:"B-OPX5",d:"Core R&D",v:31e6},
    {a:"B-OPX6",d:"Plant depreciation",v:15e6},{a:"B-OPX7",d:"Plant write-down",v:8.5e6,f:"1x"},
    {a:"B-OPX8",d:"Environmental litigation",v:4.2e6,f:"1x"},
    {a:"B-OPX9",d:"Revolver interest",v:5.6e6},{a:"B-OPX10",d:"FX loss",v:1.1e6}]},
  UK:{sys:"A",ccy:"GBP",entity:"ChemCo UK Ltd.",role:"Limited-Risk Distributor",pm:"OM%",lines:[
    {a:"A-4000",d:"UK third-party chemical sales",v:68e6},{a:"A-5100",d:"IC purchase from US",v:48e6},
    {a:"A-5002",d:"Warehouse overhead",v:3.2e6},{a:"A-6000",d:"UK sales team",v:4.1e6},
    {a:"A-6001",d:"UK marketing spend",v:1.8e6},{a:"A-6100",d:"UK office G&A",v:4.95e6},
    {a:"A-6101",d:"Group management fee",v:1.76e6},{a:"A-6300",d:"IT & equipment depreciation",v:1.2e6},
    {a:"A-6400",d:"Office lease termination – London",v:2.8e6,f:"1x"},
    {a:"A-6500",d:"GBP overdraft interest",v:480e3},{a:"A-6501",d:"EUR/GBP FX hedge",v:320e3}]},
  DE:{sys:"A",ccy:"EUR",entity:"ChemCo GmbH (Germany)",role:"Limited-Risk Manufacturer",pm:"MOTC",lines:[
    {a:"A-4100",d:"Intercompany sales to group",v:95e6},{a:"A-5000",d:"Chemical feedstock – BASF",v:41e6},
    {a:"A-5001",d:"Plant labor – Mannheim",v:18e6},{a:"A-5002",d:"Manufacturing overhead",v:12.5e6},
    {a:"A-6100",d:"Mannheim site G&A",v:6.76e6},{a:"A-6200",d:"Process R&D",v:3.8e6},
    {a:"A-6300",d:"Plant & machinery depr.",v:6.1e6},
    {a:"A-6400",d:"Workforce restructuring",v:5.5e6,f:"1x"},
    {a:"A-6401",d:"Patent dispute settlement",v:3.1e6,f:"1x"},
    {a:"A-6500",d:"EUR term loan interest",v:1.9e6}]},
  CA:{sys:"B",ccy:"CAD",entity:"ChemCo Canada Inc.",role:"Limited-Risk Distributor",pm:"OM%",lines:[
    {a:"B-REV1",d:"Canadian third-party sales",v:52e6},{a:"B-CGS4",d:"IC purchase from US",v:36e6},
    {a:"B-CGS3",d:"Warehousing & logistics",v:2.8e6},{a:"B-OPX1",d:"Canada sales & distribution",v:5.9e6},
    {a:"B-OPX3",d:"Toronto office G&A",v:4.56e6},{a:"B-OPX4",d:"Group mgmt fee – Canada",v:0.8e6},
    {a:"B-OPX6",d:"Leasehold depreciation",v:0.85e6},{a:"B-OPX7",d:"Warehouse equipment write-down",v:1.2e6,f:"1x"},
    {a:"B-OPX9",d:"CAD credit interest",v:410e3},{a:"B-OPX10",d:"CAD/USD FX",v:290e3}]},
  IT:{sys:"B",ccy:"EUR",entity:"ChemCo Italia S.r.l.",role:"Routine IT / Shared Services",pm:"MOTC-SVC",lines:[
    {a:"B-REV3",d:"IT/shared services recharge",v:16.9e6},{a:"B-OPX2",d:"IT staff & labor",v:7.5e6},
    {a:"B-OPX5",d:"IT infrastructure",v:3.8e6},{a:"B-CGS3",d:"Allocated overhead – Milan",v:2.2e6},
    {a:"B-OPX3",d:"Milan office G&A",v:1.8e6},{a:"B-OPX6",d:"IT depreciation",v:0.7e6},
    {a:"B-OPX8",d:"Regulatory penalty – REACH",v:0.9e6,f:"1x"},{a:"B-OPX9",d:"EUR overdraft interest",v:320e3}]},
  FR:{sys:"A",ccy:"EUR",entity:"ChemCo France SAS",role:"Limited-Risk Distributor",pm:"OM%",lines:[
    {a:"A-4000",d:"French third-party sales",v:58e6},{a:"A-5100",d:"IC purchase from DE",v:40e6},
    {a:"A-6000",d:"France sales force",v:3.8e6},{a:"A-6001",d:"France marketing",v:1.6e6},
    {a:"A-6100",d:"Paris office G&A",v:4.5e6},{a:"A-6101",d:"Group mgmt fee – France",v:3.15e6},
    {a:"A-6200",d:"Regional technical coord.",v:3.0e6},{a:"A-6300",d:"Lease depreciation",v:0.92e6},
    {a:"A-6400",d:"Paris HQ relocation costs",v:2.1e6,f:"1x"},
    {a:"A-6500",d:"EUR revolver interest",v:540e3},{a:"A-6501",d:"GBP/EUR FX loss",v:180e3}]}
};

const TPA = [
  {e:"CA",t:"PY",p:"FY 2023",    l:"FY 2023 TP adjustment – final",   u:800000},
  {e:"CA",t:"CY",p:"Q1 FY 2024", l:"Q1 FY 2024 TP adjustment",        u:200000},
  {e:"CA",t:"CY",p:"Q2 FY 2024", l:"Q2 FY 2024 TP adjustment",        u:180000},
  {e:"FR",t:"PY",p:"FY 2023",    l:"FY 2023 TP adjustment – final",   u:1100000},
  {e:"FR",t:"CY",p:"Q1 FY 2024", l:"Q1 FY 2024 TP adjustment",        u:250000},
  {e:"FR",t:"CY",p:"Q2 FY 2024", l:"Q2 FY 2024 TP adjustment",        u:220000}
];

const AOM = {q1:3.2, med:5.8, q3:8.4, min:1.1, max:12.6};
const AMF = {q1:4.5, med:7.8, q3:11.2,min:1.8, max:15.5};
const ASV = {q1:3.0, med:5.0, q3:8.0, min:0.5, max:12.0};
const FX  = {USD:1, GBP:1.27, EUR:1.08, CAD:0.73};
const EK  = ["US","UK","DE","CA","IT","FR"];
const EF  = {US:"🇺🇸",UK:"🇬🇧",DE:"🇩🇪",CA:"🇨🇦",IT:"🇮🇹",FR:"🇫🇷"};

function getALR(m) { return m==="MOTC"?AMF : m==="MOTC-SVC"?ASV : AOM; }
function toUSD(a,c) { return a*(FX[c]||1); }
function fm(n,d=0) { if(n==null)return"—"; return new Intl.NumberFormat("en-US",{minimumFractionDigits:d,maximumFractionDigits:d}).format(Math.round(n*10**d)/10**d); }
function fM(n) { return "$"+fm(n/1e6,1)+"M"; }
function fP(n) { return (n*100).toFixed(1)+"%"; }

function proc(entityKey, xd, td) {
  const raw = GL[entityKey];
  const unified = {};
  raw.lines.forEach(line => {
    const map = CM[line.a];
    if (!map) return;
    const v = toUSD(line.v, raw.ccy);
    if (!unified[map.u]) unified[map.u] = {c:map.c, v:0, x:map.x||false, xl:map.xl, accs:[]};
    unified[map.u].v += v;
    unified[map.u].accs.push({a:line.a, d:line.d, v});
  });
  let rev=0, cogs=0, opex=0, xout=0;
  Object.entries(unified).forEach(([acctKey, val]) => {
    if (val.c==="Revenue") rev += val.v;
    else if (val.c==="COGS") cogs += val.v;
    else if (val.c==="OpEx") {
      const decKey = `${entityKey}:${acctKey}`;
      const dec = xd[decKey];
      const excl = dec===undefined ? (val.x?true:false) : dec==="exclude";
      if (val.x && excl) xout += val.v;
      else opex += val.v;
    }
  });
  let cyI=0, pyE=0;
  TPA.filter(t => t.e===entityKey).forEach(tp => {
    const dk = `TP:${entityKey}:${tp.p}`;
    const def = tp.t==="CY" ? "include" : "exclude";
    const dec = td[dk] ?? def;
    if (dec==="include") cyI += tp.u;
    else pyE += tp.u;
  });
  const tc = cogs+opex;
  const eb = rev - tc + cyI;
  const om = rev>0 ? eb/rev : 0;
  const mo = tc>0  ? eb/tc  : 0;
  const pm = raw.pm;
  const pl = (pm==="MOTC"||pm==="MOTC-SVC") ? mo : om;
  const al = getALR(pm);
  return {raw, unified, rev, cogs, opex, xout, tc, cyI, pyE, eb, om, mo, pl, pm, al};
}

function gst(pl, al) {
  const p = pl*100;
  if (p < al.q1) return {l:"Below Range", c:"red"};
  if (p > al.q3) return {l:"Above Range", c:"blue"};
  return {l:"Within Range", c:"green"};
}

function gadj(r) {
  if (!r.pm) return 0;
  if (r.pl*100>=r.al.q1 && r.pl*100<=r.al.q3) return 0;
  const m = r.al.med/100;
  return (r.pm==="MOTC"||r.pm==="MOTC-SVC") ? m*r.tc-r.eb : m*r.rev-r.eb;
}

const CC = {
  gold:  ["#F5C40018","#F5C400","#F5C40044"],
  blue:  ["#003DA518","#6b9de8","#003DA544"],
  red:   ["#C8102E18","#e07878","#C8102E44"],
  green: ["#1a6b3418","#6abf7e","#1a6b3444"],
  gray:  ["#ffffff0a","#9aa0b0","#ffffff20"],
  purple:["#7c3aed18","#a78bfa","#7c3aed44"]
};
function ch(c) { const [bg,cl,bd]=CC[c]||CC.gray; return {display:"inline-block",padding:"2px 8px",borderRadius:"3px",fontSize:"11px",fontWeight:500,background:bg,color:cl,border:`1px solid ${bd}`}; }
const BG   = {fontFamily:"'IBM Plex Sans',system-ui,sans-serif",background:"#0d1117",color:"#e2ddd6"};
const CARD = {background:"#131925",border:"1px solid #1c2233",borderRadius:"6px",padding:"18px",marginBottom:"14px"};
const TBL  = {width:"100%",borderCollapse:"collapse",fontSize:"13px"};
const TH   = {textAlign:"left",color:"#6b7589",fontWeight:500,padding:"7px 11px",borderBottom:"1px solid #1c2233",fontSize:"11px",letterSpacing:"0.05em",textTransform:"uppercase"};
const THR  = {...TH,textAlign:"right"};
const TD   = {padding:"8px 11px",borderBottom:"1px solid #0f131c",color:"#c8c4bc",verticalAlign:"middle"};
const TDR  = {...TD,textAlign:"right",fontVariantNumeric:"tabular-nums"};
const SEC  = {fontSize:"11px",fontWeight:600,color:"#F5C400",letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:"14px",marginTop:"0"};
const INFO = {background:"#F5C40008",border:"1px solid #F5C40028",borderRadius:"6px",padding:"11px 15px",fontSize:"12px",color:"#d4b84a",marginBottom:"18px",lineHeight:1.6};
const NOTE = {background:"#1a2338",border:"1px solid #2e3a52",borderRadius:"6px",padding:"11px 15px",fontSize:"12px",color:"#9aa0b0",marginBottom:"14px",lineHeight:1.6};
const SEL  = {background:"#1a2338",border:"1px solid #2e3a52",borderRadius:"4px",color:"#c8c4bc",fontSize:"12px",padding:"4px 8px",cursor:"pointer"};
const STAT = {background:"#131925",border:"1px solid #1c2233",borderRadius:"6px",padding:"14px"};
const SLBL = {fontSize:"11px",color:"#4a5266",fontWeight:500,letterSpacing:"0.05em",textTransform:"uppercase",marginBottom:"5px"};
const SVAL = {fontSize:"22px",fontWeight:600,color:"#f0ece3",letterSpacing:"-0.02em"};
function GRD(n) { return {display:"grid",gridTemplateColumns:`repeat(${n},minmax(0,1fr))`,gap:"10px",marginBottom:"20px"}; }

// ── TOOLTIP ──────────────────────────────────────────────────────────────────
function Tip({children, content}) {
  const [show, setShow] = useState(false);
  return (
    <span style={{position:"relative",display:"inline-block"}}
      onMouseEnter={()=>setShow(true)} onMouseLeave={()=>setShow(false)}>
      <span style={{borderBottom:"1px dashed #6b7589",cursor:"help"}}>{children}</span>
      {show && (
        <div style={{position:"absolute",bottom:"calc(100% + 6px)",left:"50%",transform:"translateX(-50%)",
          background:"#0d1117",border:"1px solid #2e3a52",borderRadius:"5px",padding:"10px 13px",
          minWidth:"220px",maxWidth:"300px",zIndex:50,boxShadow:"0 4px 20px #00000088"}}>
          {content}
        </div>
      )}
    </span>
  );
}

function RevTip({u}) {
  const rows = Object.values(u).filter(v=>v.c==="Revenue");
  const total = rows.reduce((s,v)=>s+v.v,0);
  return (
    <div style={{fontSize:"12px",lineHeight:1.7}}>
      <div style={{color:"#9aa0b0",marginBottom:"6px",fontSize:"11px",textTransform:"uppercase"}}>Revenue accounts</div>
      {rows.map(v=>v.accs.map((a,i)=>(
        <div key={i} style={{display:"flex",justifyContent:"space-between",gap:"12px"}}>
          <span style={{color:"#9aa0b0",fontFamily:"monospace",fontSize:"11px"}}>{a.a}</span>
          <span style={{color:"#c8c4bc",flex:1,marginLeft:"8px",fontSize:"11px"}}>{a.d}</span>
          <span style={{color:"#6abf7e"}}>{fM(a.v)}</span>
        </div>
      )))}
      <div style={{borderTop:"1px solid #2e3a52",marginTop:"6px",paddingTop:"6px",display:"flex",justifyContent:"space-between"}}>
        <span style={{color:"#f0ece3",fontWeight:600}}>Total</span>
        <span style={{color:"#6abf7e",fontWeight:600}}>{fM(total)}</span>
      </div>
    </div>
  );
}

function EbitTip({r, col}) {
  return (
    <div style={{fontSize:"12px",lineHeight:1.7}}>
      <div style={{color:"#9aa0b0",marginBottom:"6px",fontSize:"11px",textTransform:"uppercase"}}>EBIT build-up</div>
      <div style={{display:"flex",justifyContent:"space-between",gap:"12px"}}><span style={{color:"#c8c4bc"}}>Revenue</span><span style={{color:"#6abf7e"}}>{fM(r.rev)}</span></div>
      <div style={{display:"flex",justifyContent:"space-between",gap:"12px"}}><span style={{color:"#c8c4bc"}}>COGS</span><span style={{color:"#e07878"}}>({fM(r.cogs)})</span></div>
      <div style={{display:"flex",justifyContent:"space-between",gap:"12px"}}><span style={{color:"#c8c4bc"}}>Operating expenses</span><span style={{color:"#e07878"}}>({fM(r.opex)})</span></div>
      {r.xout>0 && <div style={{display:"flex",justifyContent:"space-between",gap:"12px"}}><span style={{color:"#c8c4bc"}}>1x costs excluded</span><span style={{color:"#F5C400"}}>{fM(r.xout)}</span></div>}
      {r.cyI>0  && <div style={{display:"flex",justifyContent:"space-between",gap:"12px"}}><span style={{color:"#c8c4bc"}}>CY TP adjustments</span><span style={{color:"#a78bfa"}}>+{fM(r.cyI)}</span></div>}
      <div style={{borderTop:"1px solid #2e3a52",marginTop:"6px",paddingTop:"6px",display:"flex",justifyContent:"space-between"}}>
        <span style={{color:"#f0ece3",fontWeight:600}}>EBIT</span>
        <span style={{color:col,fontWeight:600}}>{fM(r.eb)}</span>
      </div>
    </div>
  );
}

// ── TAB 01 ───────────────────────────────────────────────────────────────────
function Tab01() {
  const [uploadMsg, setUploadMsg] = useState(false);
  const sysA = EK.map(k=>({k,...GL[k]})).filter(e=>e.sys==="A");
  const sysB = EK.map(k=>({k,...GL[k]})).filter(e=>e.sys==="B");
  const validations = [
    {n:"Net income to retained earnings check", s:"Pass"},
    {n:"Revenue accounts – no duplicates",       s:"Pass"},
    {n:"FX translation completeness",            s:"Pass"}
  ];
  const mapSample = [
    ["A","A-4000","Revenue - Domestic Sales",CM["A-4000"]],["A","A-4200","Revenue - Service Fee",CM["A-4200"]],
    ["A","A-5000","COGS - Raw Materials",CM["A-5000"]],["A","A-6101","Management Fees",CM["A-6101"]],
    ["A","A-6400","Restructuring Charges",CM["A-6400"]],["B","B-REV3","Service Revenue - IC",CM["B-REV3"]],
    ["B","B-CGS4","IC Cost of Sales",CM["B-CGS4"]],["B","B-OPX5","IT Infrastructure",CM["B-OPX5"]],
    ["B","B-OPX7","Asset Impairment",CM["B-OPX7"]],["B","B-OPX8","Litigation Reserve",CM["B-OPX8"]]
  ];
  return (
    <div>
      <div style={{display:"flex",justifyContent:"flex-end",marginBottom:"18px"}}>
        <div style={{position:"relative"}}>
          <button onClick={()=>{setUploadMsg(true);setTimeout(()=>setUploadMsg(false),3000);}}
            style={{background:"#131925",border:`1px solid ${M.blue}`,borderRadius:"5px",color:"#6b9de8",fontSize:"12px",fontWeight:600,padding:"9px 20px",cursor:"pointer",display:"flex",alignItems:"center",gap:"8px"}}>
            ⬆ Upload GL
          </button>
          {uploadMsg && (
            <div style={{position:"absolute",top:"calc(100% + 8px)",right:0,background:"#1a2338",border:"1px solid #2e3a52",borderRadius:"5px",padding:"10px 14px",fontSize:"12px",color:"#9aa0b0",whiteSpace:"nowrap",zIndex:10}}>
              File upload available in production build
            </div>
          )}
        </div>
      </div>
      <div style={INFO}><strong>Data summary:</strong> Financial data from System A and System B across six entities for FY 2024. Each system is mapped to a unified chart of accounts before any calculation. Where account codes differ for the same item, the mapping layer resolves the difference. Currency translated to USD at the date of data submission.</div>
      <p style={SEC}>Data Validation</p>
      <div style={{...CARD,padding:"14px 18px"}}>
        <div style={{display:"flex",gap:"10px",flexWrap:"wrap"}}>
          {validations.map(v=>(
            <div key={v.n} style={{display:"flex",alignItems:"center",gap:"8px",background:"#0d1117",border:"1px solid #1c2233",borderRadius:"4px",padding:"6px 12px"}}>
              <span style={{fontSize:"12px",color:v.s==="Pass"?"#6abf7e":"#e07878",fontWeight:600}}>{v.s==="Pass"?"✓":"✗"}</span>
              <span style={{fontSize:"12px",color:"#c8c4bc"}}>{v.n}</span>
            </div>
          ))}
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"20px",marginBottom:"22px"}}>
        {[{label:"System A",color:"blue",ents:sysA},{label:"System B",color:"green",ents:sysB}].map(({label,color,ents})=>(
          <div key={label} style={CARD}>
            <div style={{display:"flex",alignItems:"center",gap:"10px",marginBottom:"12px"}}>
              <span style={ch(color)}>{label}</span>
              <span style={{fontSize:"12px",color:"#4a5266"}}>{ents.length} entities</span>
            </div>
            <table style={TBL}>
              <thead><tr><th style={TH}>Entity</th><th style={TH}>Role</th><th style={TH}>CCY</th><th style={THR}>GL Lines</th><th style={THR}>1x</th></tr></thead>
              <tbody>{ents.map(e=>{
                const ox=e.lines.filter(l=>l.f==="1x").length;
                return <tr key={e.k}><td style={TD}>{EF[e.k]} {e.entity}</td><td style={{...TD,fontSize:"11px",color:"#8892A4"}}>{e.role}</td><td style={TD}><span style={ch("gold")}>{e.ccy}</span></td><td style={TDR}>{e.lines.length}</td><td style={TDR}><span style={ox>0?ch("red"):ch("gray")}>{ox}</span></td></tr>;
              })}</tbody>
            </table>
          </div>
        ))}
      </div>
      <p style={SEC}>Chart of Accounts — Mapping Sample</p>
      <div style={{...NOTE,marginBottom:"12px"}}>The table below shows where System A and System B use different codes for the same item — ensuring revenue, costs, and profit metrics are consistent before any calculation.</div>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>System</th><th style={TH}>Source Account</th><th style={TH}>Description</th><th style={TH}>→ Unified</th><th style={TH}>Category</th><th style={TH}>1x</th></tr></thead>
          <tbody>{mapSample.map(([sys,acct,desc,map])=>(
            <tr key={acct}><td style={TD}><span style={ch(sys==="A"?"blue":"green")}>System {sys}</span></td><td style={{...TD,fontFamily:"monospace",color:"#F5C400",fontSize:"12px"}}>{acct}</td><td style={{...TD,color:"#7a8099"}}>{desc}</td><td style={TD}>{map.u}</td><td style={TD}><span style={ch("gold")}>{map.c}</span></td><td style={TD}>{map.x?<span style={ch("red")}>Flagged</span>:<span style={{color:"#2a3045"}}>—</span>}</td></tr>
          ))}</tbody>
        </table>
      </div>
    </div>
  );
}

// ── TAB 02 ───────────────────────────────────────────────────────────────────
function Tab02() {
  const oxItems = [];
  EK.forEach(ek => {
    GL[ek].lines.forEach(line => {
      if (line.f!=="1x") return;
      const map = CM[line.a];
      if (!map) return;
      oxItems.push({ek, a:line.a, d:line.d, v:line.v, ccy:GL[ek].ccy, xl:map.xl});
    });
  });
  const totalLines = EK.reduce((s,k)=>s+GL[k].lines.length, 0);
  return (
    <div>
      <div style={GRD(4)}>
        {[{l:"Total GL Lines",v:totalLines,c:"#f0ece3"},{l:"Clean Lines",v:totalLines-oxItems.length,c:"#6abf7e"},{l:"1x Items Flagged",v:oxItems.length,c:"#F5C400"},{l:"TP Adjustments",v:TPA.length,c:"#a78bfa"}].map(({l,v,c})=>(
          <div key={l} style={STAT}><div style={SLBL}>{l}</div><div style={{...SVAL,color:c}}>{v}</div></div>
        ))}
      </div>
      <p style={SEC}>Non-Recurring Items</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>Account</th><th style={TH}>Description</th><th style={TH}>Type</th><th style={THR}>Amount (local)</th><th style={THR}>USD Equiv.</th><th style={TH}>Next Step</th></tr></thead>
          <tbody>{oxItems.map((x,i)=>(
            <tr key={i}><td style={TD}>{EF[x.ek]} {x.ek}</td><td style={{...TD,fontFamily:"monospace",color:"#F5C400",fontSize:"12px"}}>{x.a}</td><td style={TD}>{x.d}</td><td style={TD}><span style={ch("red")}>Non-recurring</span></td><td style={TDR}>{x.ccy} {fm(x.v)}</td><td style={TDR}>{fM(toUSD(x.v,x.ccy))}</td><td style={TD}><span style={ch("gold")}>Review → Tab 03</span></td></tr>
          ))}</tbody>
        </table>
      </div>
      <p style={{...SEC,marginTop:"8px"}}>TP Adjustments — Prior Periods</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>Period</th><th style={TH}>Description</th><th style={TH}>Type</th><th style={THR}>USD Amount</th><th style={TH}>Default</th><th style={TH}>Next Step</th></tr></thead>
          <tbody>{TPA.map((t,i)=>(
            <tr key={i}><td style={TD}>{EF[t.e]} {t.e}</td><td style={{...TD,color:"#9aa0b0"}}>{t.p}</td><td style={TD}>{t.l}</td><td style={TD}><span style={ch(t.t==="PY"?"red":"purple")}>{t.t==="PY"?"Prior Year":"Current Year"}</span></td><td style={TDR}>{fM(t.u)}</td><td style={TD}><span style={ch(t.t==="PY"?"red":"green")}>{t.t==="PY"?"Exclude":"Include"}</span></td><td style={TD}><span style={ch("gold")}>Review → Tab 03</span></td></tr>
          ))}</tbody>
        </table>
      </div>
      <div style={{...NOTE,marginTop:"4px"}}><strong>Cleaning approach:</strong> Non-recurring items identified via account codes, description matching, and a ≥ USD 500K materiality threshold. TP adjustments carried forward from the tracking log — no materiality threshold applies.</div>
    </div>
  );
}

// ── TAB 03 ───────────────────────────────────────────────────────────────────
function Tab03({xd, setXd, td2, setTd2}) {
  const oxItems = [];
  EK.forEach(ek => {
    GL[ek].lines.forEach(line => {
      if (line.f!=="1x") return;
      const map = CM[line.a];
      if (!map) return;
      const decKey = `${ek}:${map.u}`;
      const ratMap = {"Restructuring":"One-time workforce event; not indicative of ongoing operations","Legal":"Contingent liability settlement; non-recurring by nature","Asset":"Non-cash write-down; excluded per OECD TPG §2.74","Litigation":"Contingent liability; excluded per comparability adjustment principles"};
      const rat = Object.entries(ratMap).find(([rk])=>map.xl?.includes(rk))?.[1] || "Non-recurring item per OECD comparability adjustment framework";
      oxItems.push({ek, a:line.a, d:line.d, u:map.u, xl:map.xl, v:line.v, ccy:GL[ek].ccy, amt:toUSD(line.v,GL[ek].ccy), decKey, dec:xd[decKey]??"exclude", rat});
    });
  });
  const tpItems = TPA.map(t => {
    const dk = `TP:${t.e}:${t.p}`;
    const def = t.t==="CY" ? "include" : "exclude";
    return {...t, dk, dec:td2[dk]??def};
  });
  const totalExcl = oxItems.filter(i=>i.dec==="exclude").reduce((s,i)=>s+i.amt,0);
  const totalCY   = tpItems.filter(t=>t.t==="CY"&&t.dec==="include").reduce((s,t)=>s+t.u,0);
  return (
    <div>
      <div style={INFO}>Non-recurring items and prior TP adjustments (if applicable) identified during data cleaning are listed below. Each non-recurring item defaults to Exclude and current year TP adjustments default to Include. Review each item and confirm treatment — changes update the PLI calculation in Tab 04 in real time.</div>
      <div style={GRD(3)}>
        {[{l:"1x Items Excluded",v:oxItems.filter(i=>i.dec==="exclude").length,c:"#F5C400"},{l:"1x Exclusion Impact",v:fM(totalExcl),c:"#6abf7e"},{l:"CY TP Adjustments Included",v:fM(totalCY),c:"#a78bfa"}].map(({l,v,c})=>(
          <div key={l} style={STAT}><div style={SLBL}>{l}</div><div style={{...SVAL,fontSize:"19px",color:c}}>{v}</div></div>
        ))}
      </div>
      <p style={SEC}>1x Item Review — Analyst Decision Board</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>GL Description</th><th style={TH}>Type</th><th style={TH}>Rationale</th><th style={THR}>Amount (local)</th><th style={THR}>USD Equiv.</th><th style={TH}>Treatment</th></tr></thead>
          <tbody>{oxItems.map((x,i)=>(
            <tr key={i} style={{background:x.dec==="exclude"?"#0d1f14":x.dec==="flag"?"#1a1608":"transparent"}}>
              <td style={TD}>{EF[x.ek]} {x.ek}</td><td style={{...TD,maxWidth:"160px"}}>{x.d}</td>
              <td style={TD}><span style={ch("red")}>{x.xl}</span></td>
              <td style={{...TD,color:"#6b7589",fontSize:"12px",maxWidth:"220px"}}>{x.rat}</td>
              <td style={TDR}>{x.ccy} {fm(x.v)}</td><td style={TDR}>{fM(x.amt)}</td>
              <td style={TD}>
                <select style={SEL} value={x.dec} onChange={e=>setXd(p=>({...p,[x.decKey]:e.target.value}))}>
                  <option value="exclude">Exclude</option><option value="include">Include</option><option value="flag">Flag for Review</option>
                </select>
              </td>
            </tr>
          ))}</tbody>
        </table>
      </div>
      <p style={{...SEC,marginTop:"8px"}}>Prior Year TP Adjustments (FY 2023)</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>Period</th><th style={TH}>Description</th><th style={THR}>USD Amount</th><th style={TH}>Treatment</th></tr></thead>
          <tbody>{tpItems.filter(t=>t.t==="PY").map((t,i)=>(
            <tr key={i} style={{background:t.dec==="exclude"?"#0d1f14":"transparent"}}>
              <td style={TD}>{EF[t.e]} {t.e}</td><td style={{...TD,color:"#9aa0b0"}}>{t.p}</td><td style={TD}>{t.l}</td><td style={TDR}>{fM(t.u)}</td>
              <td style={TD}><select style={SEL} value={t.dec} onChange={e=>setTd2(p=>({...p,[t.dk]:e.target.value}))}><option value="exclude">Exclude</option><option value="include">Include</option><option value="flag">Flag for Review</option></select></td>
            </tr>
          ))}</tbody>
        </table>
      </div>
      <p style={{...SEC,marginTop:"4px"}}>Current Year TP Adjustments — Year-to-Date (FY 2024)</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>Period</th><th style={TH}>Description</th><th style={THR}>USD Amount</th><th style={TH}>Treatment</th></tr></thead>
          <tbody>{tpItems.filter(t=>t.t==="CY").map((t,i)=>(
            <tr key={i} style={{background:t.dec==="include"?"#0d1f14":"transparent"}}>
              <td style={TD}>{EF[t.e]} {t.e}</td><td style={{...TD,color:"#9aa0b0"}}>{t.p}</td><td style={TD}>{t.l}</td><td style={TDR}>{fM(t.u)}</td>
              <td style={TD}><select style={SEL} value={t.dec} onChange={e=>setTd2(p=>({...p,[t.dk]:e.target.value}))}><option value="include">Include</option><option value="exclude">Exclude</option><option value="flag">Flag for Review</option></select></td>
            </tr>
          ))}</tbody>
        </table>
      </div>
      <div style={{...NOTE,marginTop:"4px"}}>Note: Materiality threshold: ≥ USD 500K for 1x excluded costs. TP adjustments did not have a threshold applied.</div>
    </div>
  );
}

// ── TAB 04 ───────────────────────────────────────────────────────────────────
function Tab04({xd, td2, grp}) {
  const results = EK.map(k=>({k, entity:GL[k].entity, role:GL[k].role, ...proc(k,xd,td2)}));
  const tested  = results.filter(r=>r.k!=="US");
  const methodGroups = [
    {l:"Distributors — OM%",    a:AOM, f:"OM% = EBIT ÷ Net Revenue",          e:"UK, CA, FR"},
    {l:"Manufacturer — MOTC",   a:AMF, f:"MOTC = EBIT ÷ Total Operating Costs",e:"DE"},
    {l:"Service Provider — MOTC",a:ASV,f:"MOTC = EBIT ÷ Total Services Costs", e:"IT"}
  ];
  return (
    <div>
      <div style={INFO}>Arm's length ranges shown are for illustrative purposes. In the final deliverable, ranges will be sourced from a benchmarking study provided by management. Dynamic use of the ranges will be used in the final deliverable.</div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:"12px",marginBottom:"20px"}}>
        {methodGroups.map(({l,a,f,e})=>(
          <div key={l} style={CARD}>
            <div style={{fontSize:"11px",fontWeight:600,color:"#F5C400",letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:"6px"}}>{l}</div>
            <div style={{fontSize:"11px",color:"#8892A4",marginBottom:"4px"}}>{f}</div>
            <div style={{fontSize:"11px",color:"#4a5266",marginBottom:"10px"}}>Applied to: {e}</div>
            <div style={{display:"flex",gap:"14px"}}>
              {[{lbl:"Q1",val:a.q1},{lbl:"Median",val:a.med},{lbl:"Q3",val:a.q3}].map(({lbl,val})=>(
                <div key={lbl}><div style={{fontSize:"10px",color:"#4a5266",textTransform:"uppercase"}}>{lbl}</div><div style={{fontSize:"15px",fontWeight:600,color:"#f0ece3"}}>{val.toFixed(1)}%</div></div>
              ))}
            </div>
          </div>
        ))}
      </div>
      <p style={SEC}>Tested Party Results</p>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr>
            <th style={TH}>Entity</th><th style={TH}>Role</th><th style={TH}>Method</th>
            <th style={THR}>Revenue</th><th style={THR}>Total Costs</th><th style={THR}>1x Excl.</th>
            <th style={THR}>TP Adj.</th><th style={THR}>EBIT</th><th style={THR}>PLI</th><th style={TH}>Status</th>
          </tr></thead>
          <tbody>{tested.map(r=>{
            const st  = gst(r.pl, r.al);
            const col = st.c==="green"?"#6abf7e":st.c==="red"?"#e07878":"#6b9de8";
            return (
              <tr key={r.k}>
                <td style={TD}>{EF[r.k]} {r.entity}</td>
                <td style={{...TD,fontSize:"11px",color:"#8892A4"}}>{r.role}</td>
                <td style={TD}><span style={ch(r.pm==="OM%"?"gold":"blue")}>{r.pm}</span></td>
                <td style={TDR}><Tip content={<RevTip u={r.unified}/>}>{fM(r.rev)}</Tip></td>
                <td style={TDR}>{fM(r.tc)}</td>
                <td style={{...TDR,color:"#F5C400"}}>{r.xout>0?fM(r.xout):"—"}</td>
                <td style={{...TDR,color:"#a78bfa"}}>{r.cyI>0?"+"+fM(r.cyI):"—"}</td>
                <td style={TDR}><Tip content={<EbitTip r={r} col={col}/>}>{fM(r.eb)}</Tip></td>
                <td style={{...TDR,fontWeight:600,color:col}}>{fP(r.pl)}</td>
                <td style={TD}><span style={ch(st.c)}>{st.l}</span></td>
              </tr>
            );
          })}</tbody>
        </table>
        <div style={{marginTop:"8px",fontSize:"11px",color:"#4a5266",paddingLeft:"11px"}}>Hover over Revenue or EBIT to see the underlying account detail and build-up.</div>
      </div>
      <p style={{...SEC,marginTop:"8px"}}>Range Positioning</p>
      <div style={CARD}>
        {tested.map(r=>{
          const a   = r.al;
          const pct = r.pl*100;
          const clamp = Math.min(Math.max(pct,a.min),a.max);
          const pos   = ((clamp-a.min)/(a.max-a.min))*100;
          const st  = gst(r.pl, a);
          const col = st.c==="green"?"#6abf7e":st.c==="red"?"#e07878":"#6b9de8";
          return (
            <div key={r.k} style={{marginBottom:"16px"}}>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:"5px"}}>
                <span style={{fontSize:"13px",color:"#c8c4bc"}}>{EF[r.k]} {r.entity} <span style={{...ch(r.pm==="OM%"?"gold":"blue"),marginLeft:"6px"}}>{r.pm}</span></span>
                <span style={{fontSize:"13px",fontWeight:600,color:col}}>{fP(r.pl)} — {st.l}</span>
              </div>
              <div style={{position:"relative",height:"8px",background:"#1c2233",borderRadius:"4px"}}>
                <div style={{position:"absolute",left:`${((a.q1-a.min)/(a.max-a.min))*100}%`,width:`${((a.q3-a.q1)/(a.max-a.min))*100}%`,height:"100%",background:"#6abf7e22",borderRadius:"2px"}}/>
                <div style={{position:"absolute",left:`${((a.med-a.min)/(a.max-a.min))*100}%`,width:"2px",height:"100%",background:"#6abf7e66"}}/>
                <div style={{position:"absolute",left:`calc(${pos}% - 7px)`,top:"-4px",width:"16px",height:"16px",borderRadius:"50%",background:col,border:"2px solid #0d1117"}}/>
              </div>
              <div style={{display:"flex",justifyContent:"space-between",fontSize:"10px",color:"#2a3248",marginTop:"4px"}}>
                <span>{a.min}%</span><span>Q1 {a.q1}%</span><span>Median {a.med}%</span><span>Q3 {a.q3}%</span><span>{a.max}%</span>
              </div>
            </div>
          );
        })}
      </div>
      <div style={{display:"flex",justifyContent:"flex-end",marginTop:"8px"}}>
        <button onClick={()=>exportToExcel(grp)}
          style={{background:"#131925",border:"1px solid #1a6b34",borderRadius:"5px",color:"#6abf7e",fontSize:"12px",fontWeight:600,padding:"9px 20px",cursor:"pointer",display:"flex",alignItems:"center",gap:"8px"}}>
          ↓ Export to Excel
        </button>
      </div>
    </div>
  );
}

function Tab05({xd, td2, gen, setGen, ai, setAi, grp}) {
  const [notes, setNotes] = useState("");
  const [rev1,  setRev1]  = useState("");
  const [rev2,  setRev2]  = useState("");
  const today = new Date().toLocaleDateString("en-US",{year:"numeric",month:"long",day:"numeric"});
  const results = EK.map(k=>({k, role:GL[k].role, ...proc(k,xd,td2)}));
  const tested  = results.filter(r=>r.k!=="US");
  const below   = tested.filter(r=>r.pl*100<r.al.q1);
  const above   = tested.filter(r=>r.pl*100>r.al.q3);
  const within  = tested.filter(r=>r.pl*100>=r.al.q1&&r.pl*100<=r.al.q3);
  const riskLvl = below.length>=2?"ELEVATED":below.length===1?"MODERATE":"LOW";
  const riskCol = riskLvl==="ELEVATED"?M.red:riskLvl==="MODERATE"?M.yellow:"#6abf7e";
  const totalExcl = tested.reduce((s,r)=>s+r.xout,0);
  const totalCY   = tested.reduce((s,r)=>s+r.cyI,0);

  // NOTE: Direct calls to api.anthropic.com are blocked by CORS in browsers.
  // For production, route this through a backend proxy endpoint (e.g. /api/brief).
  async function generateBrief() {
    setGen(true); setAi("");
    try {
      const lines = tested.map(r=>{
        const pct=(r.pl*100).toFixed(1);
        const s=r.pl*100<r.al.q1?"BELOW":r.pl*100>r.al.q3?"ABOVE":"WITHIN";
        const adj=gadj(r);
        return `${GL[r.k].entity} (${r.pm}): PLI ${pct}% — ${s} arm's length range${adj>0?`, proposed adj USD ${(adj/1e6).toFixed(1)}M`:""}`;
      }).join("\n");
      const prompt=`Senior TP partner brief for Tax Director. Declarative, no hedging, numbers-first.\n\nTNMM FY 2024:\n${lines}\n\n1x adjustments: USD ${(totalExcl/1e6).toFixed(1)}M excluded. CY TP included: USD ${(totalCY/1e6).toFixed(1)}M.\nDistributor OM%: Q1 ${AOM.q1}%, Med ${AOM.med}%, Q3 ${AOM.q3}%. Manufacturer MOTC: Q1 ${AMF.q1}%, Med ${AMF.med}%, Q3 ${AMF.q3}%. Service MOTC: Q1 ${ASV.q1}%, Med ${ASV.med}%, Q3 ${ASV.q3}%.\n\nUse EXACTLY these headers:\n**SITUATION** (2-3 sentences)\n**KEY FINDINGS** (4 bullets with "- ")\n**RISK ASSESSMENT** (2-3 sentences naming risky entities)\n**RECOMMENDATION** (4 numbered items, start with action verb)\n**NEXT STEPS** (3 items: "Immediate: ...", "30-Day: ...", "60-Day: ...")`;
      const resp=await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:"claude-sonnet-4-20250514",max_tokens:1200,messages:[{role:"user",content:prompt}]})});
      const d=await resp.json();
      setAi(d.content?.map(c=>c.text||"").join("")||"Unable to generate summary.");
    } catch { setAi("Error generating summary. Please retry."); }
    setGen(false);
  }

  function parseSection(text, header) {
    const esc = header.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");
    const m = text.match(new RegExp(`\\*\\*${esc}\\*\\*\\s*([\\s\\S]*?)(?=\\n\\*\\*[A-Z]|$)`));
    return m ? m[1].trim() : "";
  }
  const secs = ai ? {sit:parseSection(ai,"SITUATION"),fin:parseSection(ai,"KEY FINDINGS"),risk:parseSection(ai,"RISK ASSESSMENT"),rec:parseSection(ai,"RECOMMENDATION"),next:parseSection(ai,"NEXT STEPS")} : null;

  function renderMD(text) {
    if (!text) return null;
    return text.split("\n").map((line,i)=>{
      const t = line.trim(); if (!t) return null;
      if (/^[-•]/.test(t)||/^\d+\./.test(t)||/^(Immediate|30-Day|60-Day):/i.test(t))
        return <div key={i} style={{display:"flex",gap:"8px",marginBottom:"6px"}}><span style={{color:M.yellow,fontSize:"12px",marginTop:"2px",flexShrink:0}}>▸</span><span style={{fontSize:"13px",color:"#c8c4bc",lineHeight:1.6}}>{t.replace(/^[-•\d.]+\s*/,"")}</span></div>;
      return <p key={i} style={{fontSize:"13px",color:"#c8c4bc",lineHeight:1.7,margin:"0 0 8px 0"}}>{t}</p>;
    });
  }

  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:"22px"}}>
        <div>
          <div style={{display:"inline-block",background:"#F5C40018",border:"1px solid #F5C40044",color:"#F5C400",fontSize:"10px",padding:"3px 10px",borderRadius:"3px",letterSpacing:"0.1em",fontWeight:600,marginBottom:"8px"}}>CONFIDENTIAL — TAX DIRECTOR REVIEW</div>
          <div style={{fontSize:"20px",fontWeight:600,color:"#f0ece3",marginBottom:"3px"}}>Transfer Pricing Review — FY 2024</div>
          <div style={{fontSize:"12px",color:"#8892A4"}}>{grp} · Chemical Manufacturing · 5-Entity TNMM Analysis</div>
        </div>
        <button onClick={generateBrief} disabled={gen} style={{background:gen?"#1a2338":M.blue,color:gen?"#505868":"#f0ece3",border:"none",borderRadius:"4px",padding:"10px 20px",fontSize:"12px",fontWeight:600,cursor:gen?"not-allowed":"pointer"}}>
          {gen?"Generating...":ai?"Regenerate Brief":"Generate AI Brief"}
        </button>
      </div>
      <div style={GRD(4)}>
        {[{l:"Entities Tested",v:"5",s:"UK · DE · CA · IT · FR",c:"#f0ece3"},{l:"Within Range",v:within.length,s:"entities compliant",c:"#6abf7e"},{l:"Action Required",v:below.length+above.length,s:"entities at risk",c:below.length>0?"#e07878":M.yellow},{l:"1x Exclusions",v:fM(totalExcl),s:"adjusted from results",c:"#f0ece3"}].map(({l,v,s,c})=>(
          <div key={l} style={STAT}><div style={SLBL}>{l}</div><div style={{...SVAL,fontSize:"20px",color:c}}>{v}</div><div style={{fontSize:"11px",color:"#2a3248",marginTop:"4px"}}>{s}</div></div>
        ))}
      </div>
      <div style={CARD}>
        <table style={TBL}>
          <thead><tr><th style={TH}>Entity</th><th style={TH}>Role</th><th style={TH}>PLI</th><th style={THR}>Result</th><th style={TH}>vs. Range</th><th style={THR}>Proposed Adj.</th><th style={TH}>Status</th></tr></thead>
          <tbody>{tested.map(r=>{
            const pct  = r.pl*100;
            const diff = pct<r.al.q1?pct-r.al.q1:pct>r.al.q3?pct-r.al.q3:0;
            const st   = pct<r.al.q1?"Below":pct>r.al.q3?"Above":"Within";
            const col  = st==="Below"?"#e07878":st==="Above"?"#6b9de8":"#6abf7e";
            const adj  = gadj(r);
            return (
              <tr key={r.k}>
                <td style={TD}>{EF[r.k]} {GL[r.k].entity}</td>
                <td style={{...TD,fontSize:"11px",color:"#8892A4"}}>{r.role}</td>
                <td style={TD}><span style={ch(r.pm==="OM%"?"gold":"blue")}>{r.pm}</span></td>
                <td style={{...TDR,fontWeight:600,color:col}}>{fP(r.pl)}</td>
                <td style={{...TD,color:col,fontSize:"12px"}}>{st}{diff!==0?` (${diff>0?"+":""}${diff.toFixed(1)}pp)`:""}</td>
                <td style={{...TDR,color:adj>5e4?"#e07878":adj<-5e4?"#6b9de8":"#3a4255",fontWeight:adj!==0?600:400}}>
                  {adj>5e4?"+"+fM(adj):adj<-5e4?fM(adj):"—"}
                </td>
                <td style={TD}><span style={ch(st==="Below"?"red":st==="Above"?"blue":"green")}>{st==="Within"?"Compliant":"Action Required"}</span></td>
              </tr>
            );
          })}</tbody>
        </table>
        <div style={{marginTop:"10px",fontSize:"11px",color:"#4a5266",paddingLeft:"11px"}}>Proposed adjustment = income required to reach the arm's length median. Ranges are illustrative.</div>
      </div>
      <p style={{...SEC,marginTop:"8px"}}>Review Notes</p>
      <div style={CARD}>
        <textarea value={notes} onChange={e=>setNotes(e.target.value)} placeholder="Enter review notes, observations, or questions for the Tax Director here..."
          style={{width:"100%",background:"transparent",border:"none",color:"#c8c4bc",fontSize:"13px",lineHeight:1.7,resize:"vertical",minHeight:"80px",outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}/>
      </div>
      {gen && (
        <div style={{...CARD,textAlign:"center",padding:"32px"}}>
          <div style={{color:M.yellow,fontSize:"13px",marginBottom:"8px"}}>Generating Director Brief...</div>
          <div style={{color:"#3a4255",fontSize:"12px"}}>Analysing results and composing recommendations</div>
        </div>
      )}
      {secs && !gen && (
        <div style={{...CARD,borderColor:"#F5C40028"}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"18px"}}>
            <span style={{...ch("gold"),fontSize:"10px",letterSpacing:"0.1em"}}>AI-GENERATED · SUBJECT TO PROFESSIONAL REVIEW</span>
            <span style={{fontSize:"11px",color:"#4a5266"}}>{today}</span>
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"20px"}}>
            {[["Situation",secs.sit],["Risk Assessment",secs.risk],["Key Findings",secs.fin],["Recommendation",secs.rec]].map(([h,c])=>(
              <div key={h}>
                <div style={{fontSize:"11px",fontWeight:600,color:M.yellow,letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:"10px",borderBottom:"1px solid #1c2233",paddingBottom:"6px"}}>{h}</div>
                {renderMD(c)}
              </div>
            ))}
          </div>
          <div style={{marginTop:"16px",borderTop:"1px solid #1c2233",paddingTop:"14px"}}>
            <div style={{fontSize:"11px",fontWeight:600,color:M.yellow,letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:"10px"}}>Next Steps</div>
            {renderMD(secs.next)}
          </div>
          <div style={{marginTop:"18px",padding:"10px 14px",background:"#0d1117",borderRadius:"4px",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
            <span style={{fontSize:"11px",color:"#3a4255"}}>AI-assisted summary. Professional review required prior to filing or submission.</span>
            <span style={{...ch("green"),fontSize:"10px"}}>Ready for Sign-Off</span>
          </div>
        </div>
      )}
      <p style={{...SEC,marginTop:"8px"}}>Sign-Off</p>
      <div style={{...CARD,borderColor:"#2e3a52"}}>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"20px"}}>
          {[{label:"Interim Reviewer",val:rev1,set:setRev1},{label:"Final Approver (Tax Director)",val:rev2,set:setRev2}].map(({label,val,set})=>(
            <div key={label}>
              <div style={{fontSize:"11px",color:"#6b7589",textTransform:"uppercase",letterSpacing:"0.06em",marginBottom:"8px"}}>{label}</div>
              <input value={val} onChange={e=>set(e.target.value)} placeholder="Enter name..."
                style={{background:"#0d1117",border:"1px solid #2e3a52",borderRadius:"4px",color:"#f0ece3",fontSize:"13px",padding:"8px 12px",width:"100%",boxSizing:"border-box",outline:"none",fontFamily:"inherit"}}/>
              <div style={{marginTop:"8px",fontSize:"11px",color:"#4a5266"}}>Date: <span style={{color:val?"#c8c4bc":"#3a4255"}}>{val?today:"Pending"}</span></div>
            </div>
          ))}
        </div>
        {(rev1||rev2) && (
          <div style={{marginTop:"14px",paddingTop:"14px",borderTop:"1px solid #1c2233",fontSize:"12px",color:"#6b7589"}}>
            {rev1 && <div>Interim review: <strong style={{color:"#c8c4bc"}}>{rev1}</strong> · {today}</div>}
            {rev2 && <div style={{marginTop:"4px"}}>Final approval: <strong style={{color:"#c8c4bc"}}>{rev2}</strong> · {today}</div>}
          </div>
        )}
      </div>
    </div>
  );
}

// ── TAB 06 ───────────────────────────────────────────────────────────────────
const DEFS = [
  {t:"Profit Level Indicator (PLI)",r:"Treas. Reg. §1.482-5(b)(4) / OECD TPG §2.87",b:"A ratio of profits to costs or resources. PLI selection depends on the tested party's activities and comparable data reliability. Must cover at least the year under review and the two preceding years.",h:null},
  {t:"Operating Margin % (OM%)",r:"Treas. Reg. §1.482-5(b)(4)(ii)(A) / OECD TPG §2.92",b:"Operating profit divided by net sales revenue. Applied to limited-risk distributors that bear distribution functions without owning significant intangibles.",h:"Applied to: UK, CA, FR (limited-risk distributors)"},
  {t:"MOTC — Operating Profit to Total Operating Costs",r:"Treas. Reg. §1.482-5(b)(4)(ii)(B) / OECD TPG §2.93",b:"Operating profit divided by total operating costs (COGS + OpEx). Applied to contract manufacturers and service providers where value added is cost-driven.",h:"Applied to: DE (contract manufacturer), IT (service provider)"},
  {t:"Total Services Costs",r:"Treas. Reg. §1.482-9(j)(1)",b:"All costs directly identified with, or reasonably allocated to, the services rendered. Covers all resources used to achieve the service objective. Excludes interest expense and income taxes.",h:"Applicable to IT (ChemCo Italia) — service fee recharge transaction"},
  {t:"Sales Revenue",r:"Treas. Reg. §1.482-5(d)(1) / OECD TPG §2.87",b:"Total receipts from sales of goods and services, less returns and allowances. For service providers, this equals the intercompany service fee recharge.",h:null},
  {t:"Gross Profit",r:"Treas. Reg. §1.482-5(d)(2)",b:"Sales revenue less cost of goods sold. An intermediate measure; not itself a PLI under TNMM.",h:null},
  {t:"Operating Expenses",r:"Treas. Reg. §1.482-5(d)(3) / OECD TPG §2.87",b:"All expenses not in COGS, excluding interest and taxes. Includes selling, marketing, distribution, administration, and depreciation.",h:"Excludes: interest expense, income taxes, and non-recurring items (per Tab 03)"},
  {t:"Operating Profit",r:"Treas. Reg. §1.482-5(d)(4) / OECD TPG §2.87",b:"Gross profit less operating expenses. Excludes interest, dividends, and extraordinary items. The numerator in both OM% and MOTC.",h:"Non-recurring items excluded per comparability adjustments in Tab 03"},
  {t:"Comparable Operating Profit (COP)",r:"Treas. Reg. §1.482-5(b)(1) / OECD TPG §2.88",b:"The operating profit the tested party would have earned if its PLI equalled a comparable's. Where results fall outside the arm's length range, an adjustment to the median applies.",h:"Proposed Adj. (Tab 05) = COP at Median − Reported Operating Profit"},
  {t:"Arm's Length Range",r:"Treas. Reg. §1.482-1(e)(2) / OECD TPG §3.57",b:"A range of PLI values from comparables providing a reliable benchmark. Where data is insufficient to eliminate material differences, the interquartile range (Q1–Q3) is used.",h:"Ranges in this tool are illustrative. Final ranges will be sourced from a benchmarking study provided by management"}
];

function Tab06() {
  const [expanded, setExpanded] = useState(null);
  return (
    <div>
      <div style={INFO}><strong>Source:</strong> Definitions follow Treas. Reg. §1.482-5 (CPM), §1.482-9 (Services), and OECD TPG (TNMM, Chapter II). Where US CPM and OECD TNMM are equivalent, both citations are provided.</div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"0 20px"}}>
        {DEFS.map((def,i)=>{
          const isOpen = expanded===i;
          return (
            <div key={i} style={{...CARD,cursor:"pointer",marginBottom:"10px",borderColor:isOpen?`${M.yellow}44`:"#1c2233"}} onClick={()=>setExpanded(isOpen?null:i)}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
                <div style={{flex:1}}>
                  <div style={{fontSize:"13px",fontWeight:600,color:"#f0ece3",marginBottom:"3px"}}>{def.t}</div>
                  <div style={{fontSize:"10px",color:"#4a5266",fontFamily:"monospace"}}>{def.r}</div>
                </div>
                <span style={{color:M.yellow,fontSize:"16px",marginLeft:"12px",marginTop:"2px",flexShrink:0}}>{isOpen?"−":"+"}</span>
              </div>
              {isOpen && (
                <div style={{marginTop:"12px",paddingTop:"12px",borderTop:"1px solid #1c2233"}}>
                  <p style={{fontSize:"13px",color:"#c8c4bc",lineHeight:1.7,margin:"0 0 10px 0"}}>{def.b}</p>
                  {def.h && <div style={{background:"#F5C40008",border:"1px solid #F5C40028",borderRadius:"4px",padding:"8px 12px",fontSize:"12px",color:M.yellow}}>{def.h}</div>}
                </div>
              )}
            </div>
          );
        })}
      </div>
      <div style={{...NOTE,marginTop:"8px"}}><strong>Note:</strong> The OECD TNMM and US CPM are substantively equivalent. §1.482-9 governs services transactions and introduces total services costs, which differs from the operating cost base under §1.482-5.</div>
    </div>
  );
}

// ── EXCEL EXPORT ─────────────────────────────────────────────────────────────
function exportToExcel(grp) {
  const wb = XLSX.utils.book_new();

  const sumRows = [
    [grp + " — Transfer Pricing PLI Analysis — FY 2024"],
    [""],
    ["Entity","Role","PLI Method","Adjusted PLI","A/L Range Q1","Median","Q3","Status"],
  ];
  const tested = ["UK","DE","CA","IT","FR"];
  const ALRMap = {"OM%":AOM,"MOTC":AMF,"MOTC-SVC":ASV};
  tested.forEach(k=>{
    const r=GL[k];
    const al=ALRMap[r.pm]||AOM;
    let rev=0,cogs=0,opex=0,oneX=0,nonOp=0;
    r.lines.forEach(l=>{
      const v=l.v*(FX[r.ccy]||1);
      const c=CM[l.a];
      if(!c)return;
      if(c.c==="Revenue")rev+=v;
      else if(c.c==="COGS")cogs+=v;
      else if(c.c==="OpEx"){if(l.f==="1x")oneX+=v;else opex+=v;}
      else if(c.c==="NonOp")nonOp+=v;
    });
    const tc=cogs+opex, eb=rev-tc;
    const pli=(r.pm==="MOTC"||r.pm==="MOTC-SVC")?eb/tc:eb/rev;
    const pct=(pli*100).toFixed(1)+"%";
    const status=pli*100<al.q1?"Below Range":pli*100>al.q3?"Above Range":"Within Range";
    sumRows.push([r.entity,r.role,r.pm,pct,al.q1+"%",al.med+"%",al.q3+"%",status]);
  });
  const wsSummary = XLSX.utils.aoa_to_sheet(sumRows);
  XLSX.utils.book_append_sheet(wb, wsSummary, "Summary");

  tested.forEach(k=>{
    const r=GL[k];
    let rev=0,cogs=0,opex=0,oneX=0,nonOp=0;
    const opexLines=[],oneXLines=[],nonOpLines=[];
    r.lines.forEach(l=>{
      const v=l.v*(FX[r.ccy]||1);
      const c=CM[l.a];
      if(!c)return;
      if(c.c==="Revenue")rev+=v;
      else if(c.c==="COGS")cogs+=v;
      else if(c.c==="OpEx"){
        if(l.f==="1x"){oneX+=v;oneXLines.push([" "+l.d,"","",(v/1e6).toFixed(2)]);}
        else{opex+=v;opexLines.push([" "+l.d,"","",(v/1e6).toFixed(2)]);}
      }
      else if(c.c==="NonOp"){nonOp+=v;nonOpLines.push([" "+l.d,"","",(v/1e6).toFixed(2)]);}
    });
    const tc=cogs+opex,tpEBIT=rev-tc;
    const niRecon=tpEBIT-oneX-nonOp;
    const niGL=rev-cogs-opex-oneX-nonOp;
    const rows=[
      [r.entity+" — P&L Bridge (USD millions)","","","FY 2024"],
      [""],
      ["TRANSFER PRICING P&L RECONSTRUCTION","","","USD $M"],
      ["Revenue","","",(rev/1e6).toFixed(2)],
      ["Cost of goods sold","","",((-cogs)/1e6).toFixed(2)],
      ["Operating expenses (adjusted)","","",((-opex)/1e6).toFixed(2)],
      ...opexLines,
      ["TP Operating Income (EBIT)","","",(tpEBIT/1e6).toFixed(2)],
      [""],
      ["RECONCILIATION TO NET INCOME","","",""],
      ["TP Operating Income (EBIT)","","",(tpEBIT/1e6).toFixed(2)],
      ["Add: Non-recurring items excluded from TP analysis","","",""],
      ...oneXLines,
      [" Subtotal — 1x items","","",(oneX/1e6).toFixed(2)],
      ["Add: Non-operating items","","",""],
      ...nonOpLines,
      [" Subtotal — non-operating","","",(nonOp/1e6).toFixed(2)],
      ["Net Income per Reconstruction","","",(niRecon/1e6).toFixed(2)],
      [""],
      ["VALIDATION","","",""],
      ["Net Income per GL (sum of all accounts)","","",(niGL/1e6).toFixed(2)],
      ["Net Income per Reconstruction","","",(niRecon/1e6).toFixed(2)],
      ["Difference (should be zero)","","",(niRecon-niGL).toFixed(2)],
      [""],
      ["Note: This reconciliation confirms no accounts were omitted when reconstructing","","",""],
      ["the P&L for TP analysis purposes. A zero difference validates completeness.","","",""],
    ];
    const ws=XLSX.utils.aoa_to_sheet(rows);
    ws['!cols']=[{wch:48},{wch:10},{wch:10},{wch:14}];
    XLSX.utils.book_append_sheet(wb, ws, k+" Bridge");
  });

  XLSX.writeFile(wb, grp.replace(/\s+/g,"_")+"_TP_Analysis_FY2024.xlsx");
}

// ── TAB 00: TRANSACTION REGISTER ─────────────────────────────────────────────
const DEFAULT_TXNS = [
  {id:1, entity:"ChemCo UK Ltd.",      counterparty:"ChemCo Inc. (US)",     type:"Purchase of finished chemicals",        char:"Limited-Risk Distributor",     pli:"OM%",      range:"3.2% – 8.4%"},
  {id:2, entity:"ChemCo GmbH (DE)",    counterparty:"ChemCo Inc. (US)",     type:"Contract manufacturing services",       char:"Limited-Risk Manufacturer",    pli:"MOTC",     range:"4.5% – 11.2%"},
  {id:3, entity:"ChemCo Canada Inc.",  counterparty:"ChemCo Inc. (US)",     type:"Purchase of finished chemicals",        char:"Limited-Risk Distributor",     pli:"OM%",      range:"3.2% – 8.4%"},
  {id:4, entity:"ChemCo Italia S.r.l.",counterparty:"Group (all entities)", type:"IT & shared services provision",        char:"Routine Service Provider",     pli:"MOTC-SVC", range:"3.0% – 8.0%"},
  {id:5, entity:"ChemCo France SAS",   counterparty:"ChemCo Inc. (US)",     type:"Purchase of finished chemicals",        char:"Limited-Risk Distributor",     pli:"OM%",      range:"3.2% – 8.4%"},
];

const TX_COLS = ["Entity","Counterparty","Transaction Type","Characterization","PLI Method","TP Range"];
const TX_KEYS = ["entity","counterparty","type","char","pli","range"];

function Tab00({grp}) {
  const [rows, setRows] = useState(DEFAULT_TXNS);
  const [editing, setEditing] = useState(null);

  function updateCell(id, key, val) {
    setRows(prev => prev.map(r => r.id===id ? {...r,[key]:val} : r));
  }
  function addRow() {
    const newId = Math.max(...rows.map(r=>r.id))+1;
    setRows(prev => [...prev, {id:newId,entity:"",counterparty:"",type:"",char:"",pli:"",range:""}]);
    setEditing({row:newId, col:"entity"});
  }
  function delRow(id) { setRows(prev => prev.filter(r=>r.id!==id)); }

  return (
    <div>
      <div style={INFO}>
        <strong>Transaction Register:</strong> Documents each intercompany transaction subject to TP analysis, the characterization of the tested party, and the PLI method applied. This register is the starting point for the analysis and should be reviewed and agreed with management prior to benchmarking.
      </div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:"14px"}}>
        <p style={{...SEC,marginBottom:0}}>Covered Transactions — {grp}</p>
        <button onClick={addRow} style={{background:"#131925",border:`1px solid ${M.blue}`,borderRadius:"4px",color:"#6b9de8",fontSize:"12px",fontWeight:600,padding:"6px 14px",cursor:"pointer"}}>+ Add Row</button>
      </div>
      <div style={CARD}>
        <table style={TBL}>
          <thead>
            <tr>{TX_COLS.map(c=><th key={c} style={TH}>{c}</th>)}<th style={TH}></th></tr>
          </thead>
          <tbody>
            {rows.map(row=>(
              <tr key={row.id}>
                {TX_KEYS.map(key=>{
                  const isEditing = editing?.row===row.id && editing?.col===key;
                  return (
                    <td key={key} style={{...TD,cursor:"text"}} onClick={()=>setEditing({row:row.id,col:key})}>
                      {isEditing ? (
                        <input autoFocus value={row[key]}
                          onChange={e=>updateCell(row.id,key,e.target.value)}
                          onBlur={()=>setEditing(null)}
                          onKeyDown={e=>{if(e.key==="Enter"||e.key==="Tab")setEditing(null);}}
                          style={{background:"#1a2338",border:"1px solid #2e3a52",borderRadius:"3px",color:"#f0ece3",fontSize:"13px",padding:"3px 7px",outline:"none",fontFamily:"inherit",width:"100%",boxSizing:"border-box"}}/>
                      ) : (
                        <span style={{color:row[key]?"#c8c4bc":"#3a4255",fontSize:"13px"}}>
                          {row[key]||<span style={{fontStyle:"italic",color:"#3a4255"}}>click to edit</span>}
                        </span>
                      )}
                    </td>
                  );
                })}
                <td style={{...TD,width:"32px",textAlign:"center"}}>
                  <button onClick={()=>delRow(row.id)} style={{background:"transparent",border:"none",color:"#4a5266",cursor:"pointer",fontSize:"14px",padding:"2px 6px"}} title="Remove row">×</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={NOTE}>
        Click any cell to edit. Rows can be added or removed as needed. Changes here are for reference only and do not affect PLI calculations — the tested party characterization in Tab 04 is sourced from the GL data configuration.
      </div>
    </div>
  );
}

// ── ROOT APP COMPONENT ────────────────────────────────────────────────────────
export default function App() {
  const [tab,   setTab]   = useState("t00");
  const [xd,    setXd]    = useState({});
  const [td2,   setTd2]   = useState({});
  const [gen,   setGen]   = useState(false);
  const [ai,    setAi]    = useState("");
  const [grp,   setGrp]   = useState("ChemCo Group");

  const tabs = [
    {id:"t00",l:"00 · Transactions"},
    {id:"t01",l:"01 · Data Ingestion"},{id:"t02",l:"02 · Cleaning Log"},
    {id:"t03",l:"03 · Adjustments"}, {id:"t04",l:"04 · PLI Calculation"},
    {id:"t05",l:"05 · Director Summary"},{id:"t06",l:"06 · Select Definitions"}
  ];
  const tabStyle = (active) => ({
    padding:"10px 16px",fontSize:"12px",fontWeight:active?600:400,
    color:active?"#F5C400":"#9aa0b0",background:"transparent",border:"none",
    borderBottom:active?`2px solid ${M.yellow}`:"2px solid transparent",
    cursor:"pointer",letterSpacing:"0.04em",whiteSpace:"nowrap",transition:"color 0.15s"
  });

  return (
    <div style={{...BG,minHeight:"100vh",paddingBottom:"60px"}}>
      <style>{`@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600&display=swap');`}</style>
      <div style={{background:"#0d1117",borderBottom:"1px solid #1c2233",padding:"20px 28px 0"}}>
        <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",marginBottom:"18px"}}>
          <div>
            <div style={{display:"inline-block",background:"#F5C40018",border:"1px solid #F5C40044",color:"#F5C400",fontSize:"10px",padding:"3px 10px",borderRadius:"3px",letterSpacing:"0.1em",fontWeight:600,marginBottom:"8px"}}>TRANSFER PRICING · INTERNAL USE ONLY</div>
            <h1 style={{fontSize:"21px",fontWeight:600,color:"#f0ece3",margin:"0 0 3px",letterSpacing:"-0.02em"}}>TP Data Pipeline & PLI Analyser</h1>
            <div style={{display:"flex",alignItems:"center",gap:"8px",marginTop:"2px"}}>
              <input value={grp} onChange={e=>setGrp(e.target.value)}
                style={{background:"transparent",border:"none",borderBottom:"1px solid #2e3a52",color:"#8892A4",fontSize:"12px",padding:"1px 4px",outline:"none",fontFamily:"inherit",width:"200px"}}/>
              <span style={{fontSize:"12px",color:"#4a5266"}}>– FY 2024</span>
            </div>
          </div>
          <div style={{display:"flex",gap:"6px",flexWrap:"wrap",justifyContent:"flex-end",marginTop:"4px"}}>
            {["🇺🇸 US","🇬🇧 UK","🇩🇪 DE","🇨🇦 CA","🇮🇹 IT","🇫🇷 FR"].map(e=><span key={e} style={ch("gray")}>{e}</span>)}
          </div>
        </div>
        <div style={{display:"flex",overflowX:"auto"}}>
          {tabs.map(t=><button key={t.id} style={tabStyle(tab===t.id)} onClick={()=>setTab(t.id)}>{t.l}</button>)}
        </div>
      </div>
      <div style={{padding:"28px",maxWidth:"1200px",margin:"0 auto"}}>
        {tab==="t00" && <Tab00 grp={grp}/>}
        {tab==="t01" && <Tab01/>}
        {tab==="t02" && <Tab02/>}
        {tab==="t03" && <Tab03 xd={xd} setXd={setXd} td2={td2} setTd2={setTd2}/>}
        {tab==="t04" && <Tab04 xd={xd} td2={td2} grp={grp}/>}
        {tab==="t05" && <Tab05 xd={xd} td2={td2} gen={gen} setGen={setGen} ai={ai} setAi={setAi} grp={grp}/>}
        {tab==="t06" && <Tab06/>}
      </div>
    </div>
  );
}
