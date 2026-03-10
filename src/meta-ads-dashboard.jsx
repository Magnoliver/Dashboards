import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, CartesianGrid } from "recharts";

/* ─── THEME ──────────────────────────────────────────────── */
const C = {
  bg:"#07090D", surface:"#0D1017", card:"#111520", border:"#1C2233", borderHi:"#2A3450",
  accent:"#3B82F6", accentLo:"rgba(59,130,246,0.10)", accentMid:"rgba(59,130,246,0.20)",
  green:"#10B981", greenLo:"rgba(16,185,129,0.10)",
  red:"#F43F5E", redLo:"rgba(244,63,94,0.10)",
  yellow:"#F59E0B", yellowLo:"rgba(245,158,11,0.10)",
  purple:"#8B5CF6", cyan:"#06B6D4",
  text:"#E8EDF5", textMid:"#6B7A99", textDim:"#323D52",
};

/* ─── COLUMN MAPPING ─────────────────────────────────────── */
const COL_MAP = {
  "nome da campanha":"campaign","campaign name":"campaign",
  "nome do conjunto de anúncios":"adset","ad set name":"adset",
  "nome do anúncio":"ad","ad name":"ad",
  "valor usado (brl)":"spend","valor gasto (brl)":"spend","amount spent (brl)":"spend",
  "amount spent":"spend","valor usado":"spend","investimento":"spend","spend":"spend",
  "impressões":"impressions","impressions":"impressions",
  "cliques no link":"clicks","link clicks":"clicks","cliques (todos)":"clicks",
  "clicks (all)":"clicks","cliques":"clicks",
  "ctr (taxa de cliques no link)":"ctr","ctr (link click-through rate)":"ctr","ctr (todos)":"ctr","ctr":"ctr",
  "cpm (custo por 1.000 impressões)":"cpm","cpm (cost per 1,000 impressions)":"cpm","cpm":"cpm",
  "cpc (custo por clique no link)":"cpc","cpc (cost per link click)":"cpc","cpc (todos)":"cpc","cpc":"cpc",
  "alcance":"reach","reach":"reach","frequência":"frequency","frequency":"frequency",
  "leads":"leads","resultados":"leads","cadastros de lead":"leads","lead":"leads",
  "valor de conversão de compras":"revenue",
  "purchase roas (return on ad spend)":"roas_raw",
  "roas de compra (retorno do investimento em anúncios)":"roas_raw","roas":"roas_raw",
  "compras":"purchases","purchases":"purchases",
  "custo por lead":"cpl","cost per lead":"cpl",
  "custo por resultado":"cpa","cost per result":"cpa",
};

const normKey = s => s.trim().toLowerCase().replace(/\s+/g," ");
const parseNum = v => { if(v==null||v===""||v==="-") return null; const n=parseFloat(String(v).replace(/[^\d.,-]/g,"").replace(",",".")); return isNaN(n)?null:n; };
const buildHeaderMap = hs => { const m={}; hs.forEach(h=>{const k=COL_MAP[normKey(h)];if(k)m[h]=k;}); return m; };

function mapRow(raw, hMap) {
  const o={};
  for(const [col,key] of Object.entries(hMap)) o[key]=raw[col];
  o.name = o.ad||o.adset||o.campaign||"—";
  ["spend","impressions","clicks","ctr","cpm","cpc","reach","frequency","leads","revenue","roas_raw","purchases","cpl","cpa"]
    .forEach(f=>{if(o[f]!==undefined) o[f]=parseNum(o[f]);});
  if(!o.roas && o.roas_raw) o.roas=o.roas_raw;
  if(!o.roas && o.revenue && o.spend) o.roas=o.revenue/o.spend;
  if(!o.cpl && o.leads && o.spend) o.cpl=o.spend/o.leads;
  if(!o.cpa && o.purchases && o.spend) o.cpa=o.spend/o.purchases;
  o.connectRate = o.ctr??(o.clicks&&o.impressions?(o.clicks/o.impressions)*100:null);
  return o;
}

function aggregateSummary(rows) {
  const s=k=>rows.reduce((a,r)=>a+(r[k]||0),0);
  const spend=s("spend"),impressions=s("impressions"),clicks=s("clicks"),
    leads=s("leads"),purchases=s("purchases"),revenue=s("revenue"),reach=s("reach");
  return {
    spend,impressions,clicks,reach,
    leads:leads||null,purchases:purchases||null,revenue:revenue||null,
    ctr:impressions?(clicks/impressions)*100:null,
    cpm:impressions?(spend/impressions)*1000:null,
    cpc:clicks?spend/clicks:null,
    roas:revenue&&spend?revenue/spend:null,
    cpl:leads&&spend?spend/leads:null,
    cpa:purchases&&spend?spend/purchases:null,
    connectRate:impressions?(clicks/impressions)*100:null,
  };
}

/* ─── FORMATTERS ─────────────────────────────────────────── */
const fmt = {
  brl: v=>v==null?"—":`R$\u00A0${Number(v).toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2})}`,
  brlShort: v=>{ if(v==null) return "—"; if(v>=1000) return `R$${(v/1000).toFixed(1)}k`; return `R$${Number(v).toFixed(0)}`; },
  pct: v=>v==null?"—":`${Number(v).toFixed(2)}%`,
  pctShort: v=>v==null?"—":`${Number(v).toFixed(1)}%`,
  num: v=>v==null?"—":Number(v).toLocaleString("pt-BR"),
  numShort: v=>{ if(v==null) return "—"; if(v>=1000000) return `${(v/1000000).toFixed(1)}M`; if(v>=1000) return `${(v/1000).toFixed(1)}k`; return String(v); },
  x: v=>v==null?"—":`${Number(v).toFixed(2)}x`,
};

/* ─── CHART METRIC OPTIONS ───────────────────────────────── */
const CHART_METRICS = [
  { key:"spend",     label:"Investimento",  fmtFn:fmt.brlShort,  color:C.accent  },
  { key:"roas",      label:"ROAS",          fmtFn:v=>`${Number(v).toFixed(2)}x`, color:C.green },
  { key:"impressions",label:"Impressões",   fmtFn:fmt.numShort,  color:C.purple  },
  { key:"clicks",    label:"Cliques",       fmtFn:fmt.numShort,  color:C.cyan    },
  { key:"ctr",       label:"CTR (%)",       fmtFn:fmt.pctShort,  color:C.yellow  },
  { key:"cpm",       label:"CPM (R$)",      fmtFn:fmt.brlShort,  color:"#EC4899" },
  { key:"cpc",       label:"CPC (R$)",      fmtFn:fmt.brlShort,  color:"#F97316" },
  { key:"leads",     label:"Leads",         fmtFn:fmt.numShort,  color:C.green   },
  { key:"cpl",       label:"CPL (R$)",      fmtFn:fmt.brlShort,  color:"#14B8A6" },
  { key:"purchases", label:"Vendas",        fmtFn:fmt.numShort,  color:C.cyan    },
  { key:"cpa",       label:"CPA (R$)",      fmtFn:fmt.brlShort,  color:"#A78BFA" },
  { key:"connectRate",label:"Connect Rate", fmtFn:fmt.pctShort,  color:C.yellow  },
];

/* ─── COMPONENTS ─────────────────────────────────────────── */
function KpiCard({ label, value, icon, accent=C.accent }) {
  return (
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:14,padding:"18px 20px",position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",inset:0,background:`radial-gradient(ellipse at top left,${accent}09,transparent 65%)`,pointerEvents:"none"}}/>
      <div style={{position:"absolute",top:0,left:0,right:0,height:2,background:accent,opacity:0.65}}/>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
        <span style={{fontSize:10,fontWeight:700,letterSpacing:"0.1em",color:C.textMid,textTransform:"uppercase"}}>{label}</span>
        <span style={{fontSize:15,opacity:0.4}}>{icon}</span>
      </div>
      <div style={{fontSize:23,fontWeight:800,color:C.text,letterSpacing:"-0.03em",lineHeight:1}}>{value}</div>
    </div>
  );
}

function MiniBar({value,max}){
  const pct=max?Math.min((value/max)*100,100):0;
  return <div style={{height:2,background:C.border,borderRadius:2,marginTop:5}}><div style={{height:"100%",width:`${pct}%`,background:C.accent,borderRadius:2}}/></div>;
}

function ColorVal({v,fmtFn,good="high",hi,lo}){
  if(v==null) return <span style={{color:C.textDim}}>—</span>;
  let color=C.textMid;
  if(hi!=null&&lo!=null) color=good==="high"?(v>=hi?C.green:v<lo?C.red:C.yellow):(v<=lo?C.green:v>hi?C.red:C.yellow);
  return <span style={{color,fontWeight:600}}>{fmtFn(v)}</span>;
}

/* ─── CUSTOM TOOLTIP ─────────────────────────────────────── */
function CustomTooltip({active,payload,metricMeta}){
  if(!active||!payload?.length) return null;
  const d=payload[0];
  return (
    <div style={{background:C.surface,border:`1px solid ${C.borderHi}`,borderRadius:10,padding:"10px 14px",fontSize:12,maxWidth:220}}>
      <div style={{color:C.textMid,marginBottom:4,fontWeight:600,wordBreak:"break-word"}}>{d.payload.name}</div>
      <div style={{color:metricMeta.color,fontWeight:700,fontSize:15}}>{metricMeta.fmtFn(d.value)}</div>
    </div>
  );
}

/* ─── BAR CHART PANEL ────────────────────────────────────── */
function BarChartPanel({rows}){
  const [metric, setMetric] = useState("spend");
  const [topN, setTopN] = useState(10);

  const metricMeta = CHART_METRICS.find(m=>m.key===metric)||CHART_METRICS[0];

  const chartData = [...rows]
    .filter(r=>r[metric]!=null)
    .sort((a,b)=>(b[metric]||0)-(a[metric]||0))
    .slice(0,topN)
    .map(r=>({
      name: r.name.length>22 ? r.name.slice(0,22)+"…" : r.name,
      fullName: r.name,
      value: r[metric],
    }));

  const availableMetrics = CHART_METRICS.filter(m=>rows.some(r=>r[m.key]!=null));

  return (
    <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:16,padding:"20px 24px",marginBottom:24}}>
      {/* Controls */}
      <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:12,marginBottom:20}}>
        <div style={{fontSize:13,fontWeight:700,color:C.text}}>📊 Gráfico de Barras</div>
        <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"center"}}>
          {/* Top N */}
          <div style={{display:"flex",gap:4}}>
            {[5,10,20].map(n=>(
              <button key={n} onClick={()=>setTopN(n)} style={{
                padding:"4px 12px",fontSize:11,fontWeight:600,borderRadius:6,cursor:"pointer",
                border:`1px solid ${topN===n?C.accent:C.border}`,
                background:topN===n?C.accentLo:"transparent",
                color:topN===n?C.accent:C.textMid,
              }}>Top {n}</button>
            ))}
          </div>
          {/* Metric selector */}
          <select
            value={metric} onChange={e=>setMetric(e.target.value)}
            style={{
              padding:"5px 12px",fontSize:12,fontWeight:600,borderRadius:8,cursor:"pointer",
              border:`1px solid ${C.borderHi}`,background:C.surface,color:C.text,
              fontFamily:"Sora",
            }}
          >
            {availableMetrics.map(m=><option key={m.key} value={m.key}>{m.label}</option>)}
          </select>
        </div>
      </div>

      {chartData.length === 0 ? (
        <div style={{textAlign:"center",padding:"40px 0",color:C.textDim,fontSize:13}}>
          Nenhum dado disponível para esta métrica
        </div>
      ) : (
        <ResponsiveContainer width="100%" height={Math.max(220, chartData.length * 38)}>
          <BarChart data={chartData} layout="vertical" margin={{top:0,right:60,left:4,bottom:0}}>
            <CartesianGrid horizontal={false} strokeDasharray="3 3" stroke={C.border} />
            <XAxis
              type="number" dataKey="value" hide={false}
              tick={{fill:C.textDim,fontSize:10}}
              tickFormatter={metricMeta.fmtFn}
              axisLine={{stroke:C.border}} tickLine={false}
            />
            <YAxis
              type="category" dataKey="name" width={160}
              tick={{fill:C.textMid,fontSize:11}}
              axisLine={false} tickLine={false}
            />
            <Tooltip content={<CustomTooltip metricMeta={metricMeta}/>} cursor={{fill:"rgba(255,255,255,0.03)"}}/>
            <Bar dataKey="value" radius={[0,6,6,0]} maxBarSize={28}>
              {chartData.map((entry,i)=>(
                <Cell key={i} fill={metricMeta.color} fillOpacity={1-(i*0.035)} />
              ))}
            </Bar>
          </BarChart>
        </ResponsiveContainer>
      )}
    </div>
  );
}

/* ─── UPLOAD ZONE ────────────────────────────────────────── */
function UploadZone({onFile}){
  const [drag,setDrag]=useState(false);
  const ref=useRef();
  const handle=f=>f&&onFile(f);
  return (
    <div
      onDragOver={e=>{e.preventDefault();setDrag(true);}}
      onDragLeave={()=>setDrag(false)}
      onDrop={e=>{e.preventDefault();setDrag(false);handle(e.dataTransfer.files[0]);}}
      onClick={()=>ref.current.click()}
      style={{border:`2px dashed ${drag?C.accent:C.borderHi}`,borderRadius:18,padding:"56px 32px",textAlign:"center",cursor:"pointer",background:drag?C.accentLo:C.card,transition:"all .2s"}}
    >
      <input ref={ref} type="file" accept=".csv,.xlsx,.xls" style={{display:"none"}} onChange={e=>handle(e.target.files[0])}/>
      <div style={{fontSize:48,marginBottom:16}}>📂</div>
      <div style={{fontSize:18,fontWeight:800,color:C.text,marginBottom:8}}>Arraste ou clique para importar</div>
      <div style={{fontSize:13,color:C.textMid,marginBottom:24}}>Aceita <strong style={{color:C.text}}>.CSV</strong> e <strong style={{color:C.text}}>.XLSX / .XLS</strong> exportados do Meta Ads Manager</div>
      <div style={{display:"inline-flex",gap:8,padding:"10px 24px",borderRadius:10,background:C.accentMid,border:`1px solid ${C.accent}`,color:C.accent,fontSize:13,fontWeight:700}}>
        ⬆ Selecionar arquivo
      </div>
      <div style={{marginTop:28,padding:"16px 20px",borderRadius:12,background:C.surface,border:`1px solid ${C.border}`,textAlign:"left",maxWidth:560,margin:"28px auto 0"}}>
        <div style={{fontSize:12,color:C.textMid,lineHeight:1.9}}>
          <strong style={{color:C.accent}}>Como exportar do Meta Ads Manager:</strong><br/>
          1. Abra o <strong style={{color:C.text}}>Gerenciador de Anúncios</strong><br/>
          2. Selecione as campanhas desejadas<br/>
          3. Clique em <strong style={{color:C.text}}>Exportar → Exportar dados da tabela → CSV ou Excel</strong><br/>
          4. Inclua: Investimento, Impressões, Cliques, CTR, CPM, CPC, Alcance, Leads, Compras, Receita
        </div>
      </div>
    </div>
  );
}

/* ─── APP ────────────────────────────────────────────────── */
export default function MetaAdsDashboard() {
  const [rows,setRows]=useState([]);
  const [summary,setSummary]=useState(null);
  const [fileName,setFileName]=useState(null);
  const [error,setError]=useState(null);
  const [warning,setWarning]=useState(null);
  const [sortKey,setSortKey]=useState("spend");
  const [sortDir,setSortDir]=useState("desc");
  const [search,setSearch]=useState("");
  const [view,setView]=useState("both"); // both | chart | table

  const parseFile = useCallback((file)=>{
    setError(null);setWarning(null);
    const reader=new FileReader();
    reader.onload=e=>{
      try {
        const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});
        const raw=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:""});
        if(!raw.length) throw new Error("Planilha vazia ou sem dados reconhecíveis.");
        const hMap=buildHeaderMap(Object.keys(raw[0]));
        const mapped=Object.values(hMap);
        if(!mapped.includes("spend")&&!mapped.includes("impressions"))
          throw new Error("Colunas essenciais não identificadas (Investimento/Impressões). Verifique se o arquivo foi exportado corretamente.");
        const processed=raw.map(r=>mapRow(r,hMap)).filter(r=>r.spend!=null||r.impressions!=null);
        if(!processed.length) throw new Error("Nenhuma linha válida encontrada.");
        const missed=Object.keys(raw[0]).filter(h=>!hMap[h]);
        if(missed.length) setWarning(`Colunas não reconhecidas (ignoradas): ${missed.slice(0,5).join(", ")}${missed.length>5?" …":""}`);
        setRows(processed);
        setSummary(aggregateSummary(processed));
        setFileName(file.name);
      } catch(err){setError(err.message);}
    };
    reader.readAsArrayBuffer(file);
  },[]);

  const reset=()=>{setRows([]);setSummary(null);setFileName(null);setError(null);setWarning(null);setSearch("");};
  const toggleSort=k=>{if(sortKey===k)setSortDir(d=>d==="desc"?"asc":"desc");else{setSortKey(k);setSortDir("desc");}};

  const filtered=[...rows]
    .filter(r=>!search||r.name.toLowerCase().includes(search.toLowerCase()))
    .sort((a,b)=>{const av=a[sortKey]??-Infinity,bv=b[sortKey]??-Infinity;return sortDir==="desc"?bv-av:av-bv;});

  const maxSpend=Math.max(...rows.map(r=>r.spend||0),1);

  const Th=({k,children,left})=>(
    <th onClick={()=>toggleSort(k)} style={{
      padding:"9px 14px",fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",
      cursor:"pointer",userSelect:"none",textAlign:left?"left":"right",
      color:sortKey===k?C.accent:C.textDim,whiteSpace:"nowrap",
    }}>
      {children}{sortKey===k?(sortDir==="desc"?" ↓":" ↑"):""}
    </th>
  );

  return (
    <div style={{minHeight:"100vh",background:C.bg,color:C.text,fontFamily:"'Sora','Helvetica Neue',sans-serif"}}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Sora:wght@400;500;600;700;800&display=swap');
        *{box-sizing:border-box;margin:0;padding:0;}
        ::-webkit-scrollbar{width:5px;height:5px;}
        ::-webkit-scrollbar-track{background:${C.bg};}
        ::-webkit-scrollbar-thumb{background:${C.border};border-radius:3px;}
        tbody tr:hover td{background:rgba(255,255,255,0.018);}
        select option{background:#1C2233;}
      `}</style>

      {/* HEADER */}
      <div style={{background:C.surface,borderBottom:`1px solid ${C.border}`,padding:"0 28px",height:56,display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:100}}>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          <div style={{width:32,height:32,borderRadius:8,background:"linear-gradient(135deg,#1877F2,#3B82F6)",display:"flex",alignItems:"center",justifyContent:"center",fontSize:16,fontWeight:900,color:"#fff"}}>f</div>
          <div>
            <div style={{fontSize:14,fontWeight:800,letterSpacing:"-0.02em"}}>Meta Ads Dashboard</div>
            {fileName&&<div style={{fontSize:10,color:C.textMid,fontFamily:"monospace"}}>{fileName}</div>}
          </div>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center"}}>
          {rows.length>0&&(
            <>
              <div style={{display:"flex",gap:4}}>
                {[{v:"both",l:"Gráfico + Tabela"},{v:"chart",l:"Só Gráfico"},{v:"table",l:"Só Tabela"}].map(o=>(
                  <button key={o.v} onClick={()=>setView(o.v)} style={{
                    padding:"5px 12px",fontSize:11,fontWeight:600,borderRadius:7,cursor:"pointer",
                    border:`1px solid ${view===o.v?C.accent:C.border}`,
                    background:view===o.v?C.accentLo:"transparent",
                    color:view===o.v?C.accent:C.textMid,
                  }}>{o.l}</button>
                ))}
              </div>
              <button onClick={reset} style={{padding:"5px 14px",fontSize:11,fontWeight:600,borderRadius:7,border:`1px solid ${C.border}`,background:"transparent",color:C.textMid,cursor:"pointer"}}>
                ↩ Nova importação
              </button>
            </>
          )}
        </div>
      </div>

      <div style={{maxWidth:1380,margin:"0 auto",padding:"28px 24px 60px"}}>

        {/* UPLOAD */}
        {!rows.length&&(
          <>
            {error&&<div style={{marginBottom:16,padding:"14px 18px",borderRadius:12,background:C.redLo,border:`1px solid ${C.red}`,color:C.red,fontSize:13}}>⚠ {error}</div>}
            <UploadZone onFile={parseFile}/>
          </>
        )}

        {/* DASHBOARD */}
        {rows.length>0&&summary&&(
          <>
            {warning&&<div style={{marginBottom:20,padding:"12px 16px",borderRadius:10,background:C.yellowLo,border:`1px solid ${C.yellow}`,fontSize:12,color:C.yellow}}>⚠ {warning}</div>}

            {/* KPIs */}
            <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(155px,1fr))",gap:12,marginBottom:24}}>
              <KpiCard label="Investimento"  value={fmt.brl(summary.spend)}        icon="💰" accent={C.accent}/>
              <KpiCard label="ROAS"          value={fmt.x(summary.roas)}           icon="📈" accent={summary.roas>=3?C.green:summary.roas>=1?C.yellow:C.red}/>
              <KpiCard label="CTR"           value={fmt.pct(summary.ctr)}          icon="🎯" accent={C.yellow}/>
              <KpiCard label="Connect Rate"  value={fmt.pct(summary.connectRate)}  icon="⚡" accent={C.yellow}/>
              <KpiCard label="CPM"           value={fmt.brl(summary.cpm)}          icon="👁" accent={C.purple}/>
              <KpiCard label="CPC"           value={fmt.brl(summary.cpc)}          icon="🖱" accent={C.purple}/>
              {summary.leads!=null&&    <KpiCard label="Leads"    value={fmt.num(summary.leads)}     icon="✉️" accent={C.green}/>}
              {summary.cpl!=null&&      <KpiCard label="CPL"      value={fmt.brl(summary.cpl)}       icon="💬" accent={C.green}/>}
              {summary.purchases!=null&&<KpiCard label="Vendas"   value={fmt.num(summary.purchases)} icon="🛒" accent={C.cyan}/>}
              {summary.cpa!=null&&      <KpiCard label="CPA"      value={fmt.brl(summary.cpa)}       icon="🏷" accent={C.cyan}/>}
              {summary.revenue!=null&&  <KpiCard label="Receita"  value={fmt.brl(summary.revenue)}   icon="💵" accent={C.cyan}/>}
              <KpiCard label="Impressões"    value={fmt.num(summary.impressions)}  icon="📊" accent={C.textMid}/>
              <KpiCard label="Cliques"       value={fmt.num(summary.clicks)}       icon="👆" accent={C.textMid}/>
              <KpiCard label="Alcance"       value={fmt.num(summary.reach)}        icon="🌐" accent={C.textMid}/>
            </div>

            {/* CHART */}
            {(view==="both"||view==="chart")&&<BarChartPanel rows={rows}/>}

            {/* TABLE */}
            {(view==="both"||view==="table")&&(
              <div style={{background:C.card,border:`1px solid ${C.border}`,borderRadius:16,overflow:"hidden"}}>
                <div style={{padding:"14px 18px",borderBottom:`1px solid ${C.border}`,display:"flex",alignItems:"center",justifyContent:"space-between",gap:12,flexWrap:"wrap"}}>
                  <div style={{fontSize:13,fontWeight:700}}>Detalhamento — <span style={{color:C.accent}}>{filtered.length}</span> linhas</div>
                  <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="🔍 Buscar por nome..."
                    style={{padding:"7px 14px",borderRadius:8,fontSize:12,background:C.surface,border:`1px solid ${C.border}`,color:C.text,width:240,fontFamily:"Sora"}}/>
                </div>
                <div style={{overflowX:"auto"}}>
                  <table style={{width:"100%",borderCollapse:"collapse"}}>
                    <thead style={{background:C.surface}}>
                      <tr>
                        <Th k="name" left>Nome</Th>
                        <Th k="spend">Investimento</Th>
                        <Th k="roas">ROAS</Th>
                        <Th k="impressions">Impressões</Th>
                        <Th k="clicks">Cliques</Th>
                        <Th k="ctr">CTR</Th>
                        <Th k="connectRate">Connect %</Th>
                        <Th k="cpm">CPM</Th>
                        <Th k="cpc">CPC</Th>
                        <Th k="leads">Leads</Th>
                        <Th k="cpl">CPL</Th>
                        <Th k="purchases">Vendas</Th>
                        <Th k="cpa">CPA</Th>
                        <Th k="revenue">Receita</Th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.map((row,i)=>(
                        <tr key={i} style={{borderBottom:`1px solid ${C.border}`}}>
                          <td style={{padding:"10px 14px",maxWidth:220,minWidth:150}}>
                            <div style={{overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontSize:13,color:C.text,fontWeight:500}} title={row.name}>{row.name}</div>
                            <MiniBar value={row.spend||0} max={maxSpend}/>
                          </td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.text,fontWeight:600,whiteSpace:"nowrap"}}>{fmt.brl(row.spend)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",whiteSpace:"nowrap"}}><ColorVal v={row.roas} fmtFn={fmt.x} good="high" hi={3} lo={1}/></td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.num(row.impressions)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.num(row.clicks)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",whiteSpace:"nowrap"}}><ColorVal v={row.ctr} fmtFn={fmt.pct} good="high" hi={2} lo={0.5}/></td>
                          <td style={{padding:"10px 14px",textAlign:"right",whiteSpace:"nowrap"}}><ColorVal v={row.connectRate} fmtFn={fmt.pct} good="high" hi={2} lo={0.5}/></td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpm)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpc)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.num(row.leads)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpl)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.num(row.purchases)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.cpa)}</td>
                          <td style={{padding:"10px 14px",textAlign:"right",fontSize:13,color:C.textMid,whiteSpace:"nowrap"}}>{fmt.brl(row.revenue)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </>
        )}
      </div>
    </div>
  );
}
