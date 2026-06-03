import { useState, useEffect, useRef, useCallback, useMemo, createContext, useContext } from "react";
import * as XLSX from "xlsx";
import { Auth, UsersAPI, StatsAPI } from "./api.js";
import { LineChart, Line, BarChart, Bar, AreaChart, Area, XAxis, YAxis,
  CartesianGrid, Tooltip, Legend, ResponsiveContainer, ReferenceLine } from "recharts";

const LOGO_SRC = "data:image/png;base64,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";
const ArgallLogo = ({ size=40, style }) => <img src={LOGO_SRC} alt="Argall" width={size} height={size} style={{ objectFit:"contain", display:"block", ...style }}/>;

/* ══ THEME ══ */
const THEMES = {
  dark: {
    name:"dark", bg:"#06060f", surface:"#0a0a18", card:"rgba(14,14,30,0.8)", card2:"rgba(20,20,42,0.92)",
    cardSolid:"#0e0e1e", border:"rgba(139,92,246,0.14)", borderHi:"rgba(139,92,246,0.55)", borderGlow:"rgba(139,92,246,0.28)",
    primary:"#8B5CF6", primaryL:"#A78BFA", primaryD:"#6D28D9", primaryDim:"rgba(139,92,246,0.12)",
    primaryGrad:"linear-gradient(135deg,#7C3AED 0%,#4F46E5 100%)",
    gold:"#F59E0B", goldL:"#FCD34D", goldDim:"rgba(245,158,11,0.12)", goldGrad:"linear-gradient(135deg,#D97706 0%,#B45309 100%)",
    green:"#10B981", greenL:"#34D399", greenDim:"rgba(16,185,129,0.12)",
    red:"#EF4444", redL:"#F87171", redDim:"rgba(239,68,68,0.12)",
    blue:"#60A5FA", blueDim:"rgba(96,165,250,0.12)",
    text:"#F1F5F9", textSub:"#8892A4", textMuted:"#4A5568",
    muted:"rgba(255,255,255,0.05)", mutedSolid:"#1a1a30",
    shadow:"0 4px 24px rgba(0,0,0,0.45), 0 1px 4px rgba(0,0,0,0.3)",
    shadowHi:"0 8px 40px rgba(139,92,246,0.28), 0 4px 20px rgba(0,0,0,0.4)",
    shadowGold:"0 8px 32px rgba(245,158,11,0.22)",
    navBg:"rgba(6,6,15,0.88)", orb1:"rgba(124,58,237,0.28)", orb2:"rgba(245,158,11,0.13)", orb3:"rgba(96,165,250,0.16)",
  },
  light: {
    name:"light", bg:"#EEF0FF", surface:"#FFFFFF", card:"rgba(255,255,255,0.88)", card2:"rgba(248,248,255,0.96)",
    cardSolid:"#FFFFFF", border:"rgba(139,92,246,0.14)", borderHi:"rgba(139,92,246,0.55)", borderGlow:"rgba(139,92,246,0.22)",
    primary:"#7C3AED", primaryL:"#8B5CF6", primaryD:"#5B21B6", primaryDim:"rgba(124,58,237,0.09)",
    primaryGrad:"linear-gradient(135deg,#7C3AED 0%,#4F46E5 100%)",
    gold:"#D97706", goldL:"#F59E0B", goldDim:"rgba(217,119,6,0.09)", goldGrad:"linear-gradient(135deg,#D97706 0%,#B45309 100%)",
    green:"#059669", greenL:"#10B981", greenDim:"rgba(5,150,105,0.09)",
    red:"#DC2626", redL:"#EF4444", redDim:"rgba(220,38,38,0.09)",
    blue:"#2563EB", blueDim:"rgba(37,99,235,0.09)",
    text:"#0F172A", textSub:"#64748B", textMuted:"#94A3B8",
    muted:"rgba(0,0,0,0.04)", mutedSolid:"#EEF0FF",
    shadow:"0 4px 24px rgba(139,92,246,0.1), 0 1px 4px rgba(0,0,0,0.06)",
    shadowHi:"0 12px 48px rgba(124,58,237,0.22), 0 4px 16px rgba(0,0,0,0.08)",
    shadowGold:"0 8px 32px rgba(217,119,6,0.2)",
    navBg:"rgba(238,240,255,0.92)", orb1:"rgba(124,58,237,0.1)", orb2:"rgba(245,158,11,0.07)", orb3:"rgba(96,165,250,0.08)",
  },
};
const ThemeCtx = createContext(THEMES.dark);
const useT = () => useContext(ThemeCtx);
const ease = "cubic-bezier(.16,1,.3,1)";

/* ══ GLOBAL CSS ══ */
const GCSS = `
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700;800&family=Inter:wght@400;500;600;700&display=swap');
*,*::before,*::after{box-sizing:border-box;-webkit-tap-highlight-color:transparent;}
html,body,#root{margin:0;padding:0;min-height:100vh;}
body{font-family:'Inter',system-ui,sans-serif;-webkit-font-smoothing:antialiased;}
::-webkit-scrollbar{width:5px;height:5px;}
::-webkit-scrollbar-track{background:transparent;}
::-webkit-scrollbar-thumb{background:rgba(139,92,246,0.4);border-radius:3px;}
::selection{background:rgba(139,92,246,0.22);color:inherit;}
input::placeholder{opacity:.4;}
button{font-family:inherit;cursor:pointer;}
@keyframes fadeUp{from{opacity:0;transform:translateY(16px)}to{opacity:1;transform:translateY(0)}}
@keyframes fadeIn{from{opacity:0}to{opacity:1}}
@keyframes float1{0%,100%{transform:translate(0,0) scale(1)}33%{transform:translate(40px,-30px) scale(1.07)}66%{transform:translate(-25px,35px) scale(0.94)}}
@keyframes float2{0%,100%{transform:translate(0,0) scale(1)}33%{transform:translate(-35px,25px) scale(0.93)}66%{transform:translate(30px,-40px) scale(1.06)}}
@keyframes float3{0%,100%{transform:translate(0,0) scale(1)}50%{transform:translate(18px,18px) scale(1.04)}}
@keyframes pulse{0%,100%{opacity:1;transform:scale(1)}50%{opacity:.6;transform:scale(.91)}}
@keyframes spin{from{transform:rotate(0deg)}to{transform:rotate(360deg)}}
.fu{animation:fadeUp .38s cubic-bezier(.16,1,.3,1) both;}
.fi{animation:fadeIn .25s ease both;}
`;

/* ══ UTILS ══ */
const fk=n=>{n=Number(n)||0;const a=Math.abs(n),s=n<0?"-":"";return a>=1e6?s+"$"+(a/1e6).toFixed(1)+"M":a>=1e3?s+"$"+(a/1e3).toFixed(1)+"K":s+"$"+Math.round(a).toLocaleString();};
const ff=n=>{n=Number(n)||0;return(n<0?"-$":"$")+Math.abs(Math.round(n)).toLocaleString();};
const fp=n=>(Number(n)||0).toFixed(1)+"%";
const tAgo=ts=>{if(!ts)return"Nunca";const d=Date.now()-ts;if(d<60000)return"Ahora";if(d<3600000)return Math.floor(d/60000)+"m";if(d<86400000)return Math.floor(d/3600000)+"h";return Math.floor(d/86400000)+"d";};
const todayO=hist=>{const t=new Date().toISOString().slice(0,10);return hist?.find(h=>h.date===t)?.count||0;};

/* ══ AMBIENT BACKGROUND ══ */
function AnimBg(){
  const t=useT();
  return(
    <div style={{position:"fixed",inset:0,zIndex:0,overflow:"hidden",pointerEvents:"none"}}>
      <div style={{position:"absolute",top:"-25%",left:"-15%",width:"70vw",height:"70vw",borderRadius:"50%",background:`radial-gradient(circle,${t.orb1} 0%,transparent 65%)`,animation:"float1 22s ease-in-out infinite"}}/>
      <div style={{position:"absolute",bottom:"-20%",right:"-15%",width:"60vw",height:"60vw",borderRadius:"50%",background:`radial-gradient(circle,${t.orb2} 0%,transparent 65%)`,animation:"float2 28s ease-in-out infinite"}}/>
      <div style={{position:"absolute",top:"38%",right:"18%",width:"40vw",height:"40vw",borderRadius:"50%",background:`radial-gradient(circle,${t.orb3} 0%,transparent 65%)`,animation:"float3 18s ease-in-out infinite"}}/>
      {t.name==="light"&&<div style={{position:"absolute",inset:0,background:"rgba(238,240,255,0.35)"}}/>}
    </div>
  );
}

/* ══ BASE COMPONENTS ══ */
const GradText=({children,from,to,style})=>{
  const t=useT();
  return <span style={{backgroundImage:`linear-gradient(135deg,${from||t.primary},${to||t.blue})`,backgroundClip:"text",WebkitBackgroundClip:"text",WebkitTextFillColor:"transparent",color:"transparent",display:"inline-block",fontFamily:"'Space Grotesk',sans-serif",...style}}>{children}</span>;
};

function Card({children,style,onClick,glow,delay=0}){
  const t=useT();const[hov,setHov]=useState(false);
  return(
    <div onMouseEnter={()=>setHov(true)} onMouseLeave={()=>setHov(false)} onClick={onClick} className="fu"
      style={{position:"relative",background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${hov&&onClick?t.borderHi:t.border}`,borderRadius:20,padding:"20px 22px",boxShadow:hov&&onClick?t.shadowHi:t.shadow,transform:hov&&onClick?"translateY(-3px)":"translateY(0)",transition:`all .28s ${ease}`,cursor:onClick?"pointer":"default",animationDelay:`${delay}ms`,...style}}>
      {glow&&<div style={{position:"absolute",inset:0,borderRadius:20,background:`radial-gradient(ellipse at 25% 0%,${t.primary}0d,transparent 55%)`,pointerEvents:"none"}}/>}
      {children}
    </div>
  );
}

function GlowBorder({children,color,style}){
  const t=useT();
  return(
    <div style={{position:"relative",borderRadius:22,padding:1.5,background:`linear-gradient(135deg,${(color||t.primary)}55,${(color||t.primary)}11,${t.blue}33)`,boxShadow:`0 0 40px ${(color||t.primary)}20`,...style}}>
      <div style={{background:t.cardSolid,borderRadius:21}}>{children}</div>
    </div>
  );
}

function MetricCard({label,value,sub,color,icon,change,delay=0}){
  const t=useT();const[hov,setHov]=useState(false);
  return(
    <div onMouseEnter={()=>setHov(true)} onMouseLeave={()=>setHov(false)} className="fu"
      style={{position:"relative",background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${hov?t.borderHi:t.border}`,borderRadius:20,padding:"18px 18px 16px 22px",overflow:"hidden",boxShadow:hov?t.shadowHi:t.shadow,transform:hov?"translateY(-2px)":"none",transition:`all .28s ${ease}`,animationDelay:`${delay}ms`}}>
      <div style={{position:"absolute",left:0,top:14,bottom:14,width:3.5,background:color||t.primary,borderRadius:2,boxShadow:`0 0 14px ${(color||t.primary)}99`}}/>
      <div style={{position:"absolute",top:0,left:0,right:0,height:1,background:`linear-gradient(90deg,transparent,${(color||t.primary)}55,transparent)`}}/>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start"}}>
        <div style={{flex:1}}>
          <div style={{fontSize:10,fontWeight:700,color:t.textSub,letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:10}}>{label}</div>
          <div style={{fontSize:22,fontWeight:800,color:color||t.text,fontFamily:"'Space Grotesk',sans-serif",lineHeight:1.1}}>{value}</div>
          {sub&&<div style={{fontSize:11,color:t.textSub,marginTop:5,fontWeight:500}}>{sub}</div>}
          {change!==undefined&&<div style={{fontSize:11,fontWeight:700,color:change>=0?t.green:t.red,marginTop:4}}>{change>=0?"↑":"↓"} {Math.abs(change).toFixed(1)}%</div>}
        </div>
        {icon&&<span style={{fontSize:24,opacity:.6,marginTop:2}}>{icon}</span>}
      </div>
    </div>
  );
}

function Badge({children,color,size="sm"}){
  const t=useT();const p=size==="sm"?{fontSize:10,padding:"3px 10px"}:{fontSize:12,padding:"5px 14px"};
  return <span style={{...p,background:`${(color||t.primary)}1e`,color:color||t.primary,borderRadius:999,fontWeight:700,letterSpacing:"0.05em",border:`1px solid ${(color||t.primary)}30`,display:"inline-flex",alignItems:"center",lineHeight:1.5,whiteSpace:"nowrap"}}>{children}</span>;
}

function Btn({children,onClick,variant="primary",style,disabled,icon}){
  const t=useT();const[hov,setHov]=useState(false);const[press,setPress]=useState(false);
  const V={
    primary:{background:t.primaryGrad,color:"#fff",border:"none",fontWeight:700,boxShadow:hov?`0 8px 28px ${t.primary}55`:`0 4px 14px ${t.primary}30`},
    ghost:{background:hov?t.muted:"none",color:t.textSub,border:`1px solid ${t.border}`,fontWeight:600},
    danger:{background:hov?t.redDim:"none",color:t.red,border:`1px solid ${t.red}30`,fontWeight:600},
    gold:{background:t.goldGrad,color:"#fff",border:"none",fontWeight:700,boxShadow:hov?`0 8px 28px ${t.gold}55`:`0 4px 14px ${t.gold}30`},
  };
  return(
    <button onMouseEnter={()=>setHov(true)} onMouseLeave={()=>{setHov(false);setPress(false);}} onMouseDown={()=>setPress(true)} onMouseUp={()=>setPress(false)} onClick={onClick} disabled={disabled}
      style={{...V[variant],borderRadius:12,padding:"11px 20px",fontSize:13,fontFamily:"inherit",opacity:disabled?.5:1,transform:press?"scale(.96)":hov&&!disabled?"translateY(-1px)":"none",transition:`all .18s ${ease}`,...style}}>{icon&&<span style={{marginRight:7}}>{icon}</span>}{children}</button>
  );
}

function Input({label,value,onChange,type="text",placeholder}){
  const t=useT();const[focus,setFocus]=useState(false);
  return(
    <div style={{marginBottom:18}}>
      {label&&<label style={{display:"block",fontSize:11,fontWeight:700,color:t.textSub,letterSpacing:"0.09em",textTransform:"uppercase",marginBottom:8}}>{label}</label>}
      <input type={type} value={value} onChange={e=>onChange(e.target.value)} onFocus={()=>setFocus(true)} onBlur={()=>setFocus(false)} placeholder={placeholder}
        style={{width:"100%",background:focus?t.card:t.muted,backdropFilter:"blur(10px)",WebkitBackdropFilter:"blur(10px)",border:`1.5px solid ${focus?t.primary:t.border}`,borderRadius:12,padding:"13px 16px",color:t.text,fontSize:13,outline:"none",fontFamily:"inherit",transition:`all .2s ${ease}`,boxShadow:focus?`0 0 0 4px ${t.primary}18`:"none"}}/>
    </div>
  );
}

function SearchBar({value,onChange,placeholder}){
  const t=useT();const[focus,setFocus]=useState(false);
  return(
    <div style={{position:"relative",marginBottom:16}}>
      <span style={{position:"absolute",left:14,top:"50%",transform:"translateY(-50%)",fontSize:15,color:t.textSub,pointerEvents:"none"}}>🔍</span>
      <input value={value} onChange={e=>onChange(e.target.value)} placeholder={placeholder} onFocus={()=>setFocus(true)} onBlur={()=>setFocus(false)}
        style={{width:"100%",background:t.card,backdropFilter:"blur(20px)",WebkitBackdropFilter:"blur(20px)",border:`1px solid ${focus?t.primary:t.border}`,borderRadius:14,padding:"12px 14px 12px 42px",color:t.text,fontSize:13,outline:"none",fontFamily:"inherit",transition:`all .2s ${ease}`,boxShadow:focus?`0 0 0 3px ${t.primary}18`:t.shadow}}/>
    </div>
  );
}

function Modal({children,onClose,title}){
  const t=useT();
  return(
    <div className="fi" style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.72)",zIndex:500,display:"flex",alignItems:"center",justifyContent:"center",padding:20,backdropFilter:"blur(10px)",WebkitBackdropFilter:"blur(10px)"}} onClick={onClose}>
      <div className="fu" style={{background:t.cardSolid,border:`1px solid ${t.borderHi}`,borderRadius:24,padding:"28px 26px",width:"100%",maxWidth:420,maxHeight:"90vh",overflowY:"auto",boxShadow:t.shadowHi}} onClick={e=>e.stopPropagation()}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:24}}>
          <h3 style={{margin:0,fontSize:20,fontWeight:800,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{title}</h3>
          <button onClick={onClose} style={{background:t.muted,border:`1px solid ${t.border}`,borderRadius:10,width:32,height:32,fontSize:14,color:t.textSub,display:"flex",alignItems:"center",justifyContent:"center",transition:`all .2s ${ease}`}}>✕</button>
        </div>
        {children}
      </div>
    </div>
  );
}

function SRow({label,val,color}){
  const t=useT();
  return(
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"11px 0",borderBottom:`1px solid ${t.border}`}}>
      <span style={{fontSize:13,color:t.textSub,fontWeight:400}}>{label}</span>
      <span style={{fontSize:14,fontWeight:700,color:color||t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{val}</span>
    </div>
  );
}

function SLbl({children}){
  const t=useT();
  return <div style={{fontSize:11,fontWeight:700,color:t.textSub,letterSpacing:"0.1em",textTransform:"uppercase",margin:"26px 0 12px"}}>{children}</div>;
}

function CustomTT({active,payload,label}){
  const t=useT();
  if(!active||!payload?.length)return null;
  return(
    <div style={{background:t.cardSolid,border:`1px solid ${t.borderHi}`,borderRadius:14,padding:"12px 16px",fontSize:12,boxShadow:t.shadowHi}}>
      <div style={{color:t.textSub,marginBottom:8,fontWeight:700,fontSize:11,textTransform:"uppercase",letterSpacing:"0.07em"}}>{label}</div>
      {payload.map(p=><div key={p.name} style={{color:p.color,marginBottom:4,fontWeight:600,display:"flex",justifyContent:"space-between",gap:20}}><span style={{color:t.textSub}}>{p.name}</span><span style={{color:t.text}}>{fk(p.value)}</span></div>)}
    </div>
  );
}

function ThemeBtn({theme,toggle}){
  const t=useT();const[hov,setHov]=useState(false);
  return(
    <button onMouseEnter={()=>setHov(true)} onMouseLeave={()=>setHov(false)} onClick={toggle}
      style={{background:hov?t.card:t.muted,backdropFilter:"blur(20px)",WebkitBackdropFilter:"blur(20px)",border:`1px solid ${hov?t.borderHi:t.border}`,borderRadius:12,width:40,height:40,fontSize:17,display:"flex",alignItems:"center",justifyContent:"center",transition:`all .2s ${ease}`,boxShadow:hov?t.shadowHi:t.shadow}}>
      {theme==="dark"?"☀️":"🌙"}
    </button>
  );
}

/* ══ NAV ══ */
const NAV=[{key:"dashboard",icon:"⊞",label:"Inicio"},{key:"periodos",icon:"📅",label:"Períodos"},{key:"analisis",icon:"📈",label:"Análisis"},{key:"inventario",icon:"📦",label:"Inventario"},{key:"resumen",icon:"📋",label:"Resumen"}];

function BottomNav({tab,setTab}){
  const t=useT();
  return(
    <div style={{position:"fixed",bottom:0,left:0,right:0,zIndex:200,background:t.navBg,backdropFilter:"blur(24px)",WebkitBackdropFilter:"blur(24px)",borderTop:`1px solid ${t.border}`,display:"flex",padding:"6px 4px 10px"}}>
      {NAV.map(n=>{const a=tab===n.key;return(
        <button key={n.key} onClick={()=>setTab(n.key)}
          style={{flex:1,background:a?`${t.primary}1a`:"none",border:"none",padding:"9px 4px 7px",display:"flex",flexDirection:"column",alignItems:"center",gap:3,borderRadius:12,transition:`all .2s ${ease}`}}>
          <span style={{fontSize:19,filter:a?"none":"grayscale(0.4)",transform:a?"scale(1.1)":"scale(1)",transition:`transform .2s ${ease}`}}>{n.icon}</span>
          <span style={{fontSize:9,fontWeight:700,letterSpacing:"0.04em",color:a?t.primary:t.textSub,transition:`color .2s ${ease}`}}>{n.label}</span>
          {a&&<div style={{width:22,height:2.5,background:t.primaryGrad,borderRadius:2,boxShadow:`0 0 8px ${t.primary}99`}}/>}
        </button>
      );})}
    </div>
  );
}

function TopBar({bizName,username,onReset,onLogout,theme,toggleTheme}){
  const t=useT();
  return(
    <div style={{background:t.navBg,backdropFilter:"blur(24px)",WebkitBackdropFilter:"blur(24px)",borderBottom:`1px solid ${t.border}`,padding:"12px 20px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:100}}>
      <div style={{display:"flex",alignItems:"center",gap:10}}>
        <ArgallLogo size={28}/>
        <div>
          <span style={{fontSize:15,fontWeight:800,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>Argall</span>
          {bizName&&<span style={{fontSize:11,color:t.textSub,marginLeft:8}}>{bizName}</span>}
        </div>
      </div>
      <div style={{display:"flex",alignItems:"center",gap:8}}>
        <ThemeBtn theme={theme} toggle={toggleTheme}/>
        {onReset&&<Btn variant="ghost" onClick={onReset} style={{padding:"7px 12px",fontSize:12}}>📂</Btn>}
        <Btn variant="ghost" onClick={onLogout} style={{padding:"7px 12px",fontSize:12}}>Salir</Btn>
      </div>
    </div>
  );
}

/* ══ LOGIN ══ */
function LoginScreen({onLogin,theme,toggleTheme}){
  const t=useT();const[user,setUser]=useState(""),[pass,setPass]=useState(""),[err,setErr]=useState(""),[loading,setLoading]=useState(false);
  const submit=async()=>{
    if(!user.trim()||!pass.trim())return setErr("Completa todos los campos");
    setLoading(true);setErr("");
    try{const u=await Auth.login(user.trim(),pass.trim());onLogin(u);}catch(e){setErr(e.message);}
    setLoading(false);
  };
  return(
    <div style={{background:t.bg,minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",padding:24,position:"relative",overflow:"hidden"}}>
      <AnimBg/>
      <div style={{position:"absolute",top:20,right:20,zIndex:10}}><ThemeBtn theme={theme} toggle={toggleTheme}/></div>
      <div className="fu" style={{maxWidth:400,width:"100%",position:"relative",zIndex:1}}>
        <div style={{textAlign:"center",marginBottom:44}}>
          <div style={{display:"inline-flex",padding:18,borderRadius:26,background:t.primaryDim,border:`1px solid ${t.border}`,marginBottom:22,boxShadow:t.shadowHi}}>
            <ArgallLogo size={60}/>
          </div>
          <h1 style={{fontSize:38,fontWeight:900,margin:"0 0 8px",fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.03em",lineHeight:1.1}}>
            <span style={{color:t.text}}>Bienvenido a </span>
            <GradText>Argall</GradText>
          </h1>
          <p style={{color:t.textSub,fontSize:15,margin:0}}>Business Analytics Platform</p>
        </div>
        <GlowBorder>
          <div style={{padding:"32px 28px"}}>
            <Input label="Usuario" value={user} onChange={setUser} placeholder="Tu usuario"/>
            <div onKeyDown={e=>e.key==="Enter"&&submit()}>
              <Input label="Contraseña" value={pass} onChange={setPass} type="password" placeholder="••••••••"/>
            </div>
            {err&&<div style={{background:t.redDim,border:`1px solid ${t.red}30`,borderRadius:12,padding:"12px 16px",fontSize:13,color:t.red,marginBottom:18,fontWeight:500}}>⚠️ {err}</div>}
            <Btn onClick={submit} disabled={loading} variant="primary" style={{width:"100%",padding:"14px",fontSize:15,borderRadius:14,letterSpacing:"0.01em"}}>{loading?"Verificando…":"Ingresar →"}</Btn>
          </div>
        </GlowBorder>
        <p style={{textAlign:"center",color:t.textMuted,fontSize:11,marginTop:20}}>🔒 Procesado localmente · Sin servidores externos</p>
      </div>
    </div>
  );
}

/* ══ PARSER ══ */
function parseSingleSheet(data,name,seq,p1Ref,p2Ref){
  let ventas=0,costo=0,utilBruta=0,utilP1=0,utilP2=0,salario=0,seguridad=0,economico=0,efectivo=0,inversion=0,sobrante=0;const diasMap={};
  for(let r=0;r<Math.min(data.length,38);r++){const row=data[r];if(!row)continue;for(let c=0;c<row.length;c++){const v=String(row[c]??"").trim();if(!v)continue;const n1=Number(row[c+1]),n2=Number(row[c+2]);
    if(v==="IMPORTE TOTAL VENTAS:"||v==="IMPORTE TOTAL VENTAS")ventas=isFinite(n1)?n1:ventas;
    if(v==="COSTO")costo=isFinite(n1)?n1:costo;if(v==="UTILIDAD BRUTA")utilBruta=isFinite(n1)?n1:utilBruta;
    if(v.startsWith("UTILIDAD NETA ")){const pn=v.replace("UTILIDAD NETA ","").trim(),val=(isFinite(n2)&&n2>0)?n2:(isFinite(n1)?n1:0);if(pn===p1Ref[0]||p1Ref[0]==="Socio 1"){p1Ref[0]=pn;utilP1=val;}else{p2Ref[0]=pn;utilP2=val;}}
    if(v==="Salario a Pagar")salario=isFinite(n2)?n2:(isFinite(n1)?n1:salario);if(v==="Salario Dependiente"&&!salario)salario=isFinite(n2)?n2:(isFinite(n1)?n1:0);
    if(v==="SEGURIDAD")seguridad=isFinite(n1)?n1:seguridad;if(v==="ECONÓMICO"||v==="ECONOMICO")economico=isFinite(n1)?n1:economico;
    if(v==="EFECTIVO A LLEVAR")efectivo=isFinite(n1)?n1:efectivo;if(v==="INVERSION RESTANTE")inversion=isFinite(n1)?n1:inversion;
    if(v==="SOBRANTE"&&isFinite(n1))sobrante=n1;if(v==="FALTANTE"&&isFinite(n1)&&n1!==0)sobrante=-Math.abs(n1);
    const dm=v.match(/^DIA (\d+)$/);if(dm){const d=+dm[1];if(isFinite(n1)&&n1>0&&!diasMap[d])diasMap[d]=n1;}
  }}
  const products=[];let hdr=-1;for(let r=33;r<Math.min(data.length,44);r++){if(data[r]?.[1]==="PRECIO CAD"){hdr=r;break;}}
  if(hdr>=0){for(let r=hdr+1;r<data.length;r++){const row=data[r];if(!row||!row[4])break;products.push({cat:String(row[3]??"").trim(),nombre:String(row[4]).trim(),costoUnit:Number(row[11])||0,ventasQty:Number(row[14])||0,precio:Number(row[16])||0,importe:Number(row[17])||0,ccP1:Number(row[18])||0,final:Number(row[20])||0,costos:Number(row[21])||0,utilidad:Number(row[22])||0,ccP2:Number(row[24])||0});}}
  const iP1=products.filter(p=>p.ccP1>0).map(p=>({nombre:p.nombre,cantidad:p.ccP1}));
  const iP2=products.filter(p=>p.ccP2>0).map(p=>({nombre:p.nombre,cantidad:p.ccP2}));
  if(iP1.length===0||iP2.length===0){for(let r=4;r<Math.min(data.length,16);r++){const row=data[r];if(!row)continue;if(typeof row[5]==="string"&&row[5].trim()&&typeof row[6]==="number"&&row[6]>0&&iP1.length===0)iP1.push({nombre:row[5].trim(),cantidad:row[6]});if(typeof row[7]==="string"&&row[7].trim()&&typeof row[8]==="number"&&row[8]>0&&iP2.length===0)iP2.push({nombre:row[7].trim(),cantidad:row[8]});}}
  return{num:seq,name,ventas,costo,utilBruta,utilP1,utilP2,salario,seguridad,economico,efectivo,inversion,sobrante,margen:ventas>0?(utilBruta/ventas)*100:0,costosPct:ventas>0?(costo/ventas)*100:0,dias:Object.entries(diasMap).map(([d,v])=>({dia:+d,ventas:v})).sort((a,b)=>a.dia-b.dia),products,top10:[...products].filter(p=>p.importe>0).sort((a,b)=>b.importe-a.importe).slice(0,10),itemsP1:iP1,itemsP2:iP2};
}

async function parseWBAsync(wb,filename,onProgress){
  const dRgx=/^\d+[-\u2013]\d+[-\u2013]\d+[-\u2013]\d+/;
  let biz=(filename||"Mi Negocio").replace(/\.(xlsm?|xlsx)$/i,"").replace(/_/g," ");
  const sheets=wb.SheetNames.filter(n=>dRgx.test(n)),total=sheets.length;
  onProgress({phase:"Identificando hojas…",pct:2,current:0,total});await new Promise(r=>setTimeout(r,0));
  if(sheets.length>0){const d0=XLSX.utils.sheet_to_json(wb.Sheets[sheets[0]],{header:1,defval:null,range:3});for(let r=0;r<3;r++){for(const v of(d0[r]||[])){if(typeof v==="string"&&v.trim().length>4&&/[A-Za-záéíóúÁÉÍÓÚñÑ\s]{4,}/.test(v)){const c=v.trim();if(!/^\d/.test(c)&&!c.includes(":")&&c.length<50){biz=c;break;}}}}}
  const periods=[],p1=["Socio 1"],p2=["Socio 2"];
  for(let i=0;i<sheets.length;i++){
    onProgress({phase:`Procesando período ${i+1} de ${total}`,pct:Math.round(5+((i/total)*90)),current:i+1,total,periodName:sheets[i]});
    await new Promise(r=>setTimeout(r,0));
    periods.push(parseSingleSheet(XLSX.utils.sheet_to_json(wb.Sheets[sheets[i]],{header:1,defval:null}),sheets[i],i+1,p1,p2));
  }
  onProgress({phase:"¡Listo!",pct:100,current:total,total});await new Promise(r=>setTimeout(r,80));
  return{periods,bizName:biz,partner1:p1[0],partner2:p2[0]};
}

/* ══ LOADING ══ */
function LoadingScreen({progress}){
  const t=useT();const{phase,pct,current,total,periodName}=progress;
  return(
    <div style={{background:t.bg,minHeight:"100vh",display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",padding:32,position:"relative",overflow:"hidden"}}>
      <AnimBg/>
      <div style={{position:"relative",zIndex:1,width:"100%",maxWidth:340,textAlign:"center"}}>
        <div style={{animation:"pulse 2s ease-in-out infinite",marginBottom:24,display:"inline-block"}}>
          <div style={{padding:18,borderRadius:26,background:t.primaryDim,border:`1px solid ${t.border}`,boxShadow:t.shadowHi}}>
            <ArgallLogo size={58}/>
          </div>
        </div>
        <h2 style={{fontSize:24,fontWeight:900,margin:"0 0 8px",fontFamily:"'Space Grotesk',sans-serif"}}>
          <GradText>Procesando Excel…</GradText>
        </h2>
        <p style={{color:t.textSub,fontSize:13,margin:"0 0 36px"}}>{phase}</p>
        <div style={{background:t.muted,borderRadius:999,height:8,overflow:"hidden",marginBottom:14,boxShadow:`inset 0 2px 6px rgba(0,0,0,.15)`}}>
          <div style={{height:"100%",width:`${pct}%`,borderRadius:999,background:t.primaryGrad,transition:`width .3s ${ease}`,boxShadow:`0 0 16px ${t.primary}bb`}}/>
        </div>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
          <span style={{fontSize:12,color:t.textSub,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",maxWidth:"72%"}}>{periodName||phase}</span>
          <span style={{fontSize:16,fontWeight:900,color:t.primary,fontFamily:"'Space Grotesk',sans-serif"}}>{pct}%</span>
        </div>
        {total>0&&<>
          <div style={{fontSize:11,color:t.textSub,fontFamily:"monospace",marginBottom:16,textAlign:"right"}}>{current} / {total}</div>
          <div style={{display:"flex",flexWrap:"wrap",gap:4,justifyContent:"center"}}>
            {Array.from({length:Math.min(total,60)}).map((_,i)=>(
              <div key={i} style={{width:7,height:7,borderRadius:"50%",background:i<current?t.primary:t.muted,boxShadow:i===current-1?`0 0 8px ${t.primary}`:"none",transition:`all .15s ${ease}`}}/>
            ))}
            {total>60&&<span style={{fontSize:9,color:t.textSub}}>+{total-60}</span>}
          </div>
        </>}
      </div>
    </div>
  );
}

/* ══ UPLOAD ══ */
function UploadScreen({onLoad}){
  const t=useT();const[drag,setDrag]=useState(false);const ref=useRef();
  const processFile=useCallback(async file=>{
    if(!file)return;
    onLoad({loading:true,progress:{phase:"Leyendo archivo…",pct:1,current:0,total:0}});
    await new Promise(r=>setTimeout(r,30));
    const reader=new FileReader();
    reader.onload=async ev=>{
      try{const wb=XLSX.read(ev.target.result,{type:"array"});const result=await parseWBAsync(wb,file.name,prog=>onLoad({loading:true,progress:prog,filename:file.name}));onLoad({loading:false,data:result,filename:file.name});}
      catch(err){alert("Error: "+err.message);onLoad(null);}
    };
    reader.readAsArrayBuffer(file);
  },[onLoad]);
  return(
    <div style={{display:"flex",alignItems:"center",justifyContent:"center",padding:24,minHeight:"calc(100vh - 60px)"}}>
      <div className="fu" style={{maxWidth:420,width:"100%",textAlign:"center"}}>
        <div style={{display:"inline-flex",padding:20,borderRadius:28,background:t.primaryDim,border:`1px solid ${t.border}`,marginBottom:22,boxShadow:t.shadowHi}}>
          <ArgallLogo size={68}/>
        </div>
        <h1 style={{fontSize:34,fontWeight:900,margin:"0 0 10px",fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.03em"}}>
          <GradText>Argall</GradText>
        </h1>
        <p style={{color:t.textSub,fontSize:15,margin:"0 0 36px",lineHeight:1.65}}>Carga el Excel de tu negocio para obtener análisis completo y recomendaciones automáticas.</p>
        <div onDrop={e=>{e.preventDefault();setDrag(false);processFile(e.dataTransfer.files[0]);}} onDragOver={e=>{e.preventDefault();setDrag(true);}} onDragLeave={()=>setDrag(false)} onClick={()=>ref.current.click()}
          style={{background:drag?t.primaryDim:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`2px dashed ${drag?t.primary:t.border}`,borderRadius:24,padding:"46px 32px",cursor:"pointer",transition:`all .25s ${ease}`,marginBottom:18,boxShadow:drag?t.shadowHi:t.shadow,transform:drag?"scale(1.02)":"scale(1)"}}>
          <div style={{fontSize:42,marginBottom:14}}>📂</div>
          <div style={{color:t.text,fontWeight:700,fontSize:16,marginBottom:6}}>Arrastra tu Excel aquí</div>
          <div style={{color:t.textSub,fontSize:13}}>o haz clic · .xlsm · .xlsx</div>
        </div>
        <input ref={ref} type="file" accept=".xlsm,.xlsx" onChange={e=>processFile(e.target.files[0])} style={{display:"none"}}/>
        <p style={{color:t.textMuted,fontSize:11,lineHeight:1.7}}>🔒 Datos procesados localmente · Sin servidores externos</p>
      </div>
    </div>
  );
}

/* ══ INSIGHTS ══ */
function genInsights(periods){
  if(!periods.length)return[];
  const desc=[...periods].reverse(),latest=desc[0],out=[];
  const avgV=periods.reduce((s,p)=>s+p.ventas,0)/periods.length;
  const avgM=periods.reduce((s,p)=>s+p.margen,0)/periods.length;
  const vd=avgV>0?((latest.ventas-avgV)/avgV)*100:0;
  out.push({icon:vd>=5?"🚀":vd>=-5?"📊":"⚠️",ck:vd>=5?"green":vd>=-5?"gold":"red",title:vd>=5?"Ventas por encima del promedio":vd>=-5?"Ventas cerca del promedio":"Ventas por debajo del promedio",detail:`Último período ${fk(latest.ventas)} vs promedio ${fk(avgV)} (${vd>=0?"+":""}${vd.toFixed(1)}%)`});
  const md=latest.margen-avgM;
  out.push({icon:latest.margen>=avgM?"💹":"📉",ck:latest.margen>=15?"green":latest.margen>=10?"gold":"red",title:`Margen del ${fp(latest.margen)} en el último período`,detail:`Promedio histórico: ${fp(avgM)}. ${md>=0?"↑ Por encima":"↓ Por debajo"} en ${Math.abs(md).toFixed(1)} pts`});
  const l5=desc.slice(0,Math.min(5,desc.length));
  if(l5.length>=3){const a1=l5.slice(-3).reduce((s,p)=>s+p.ventas,0)/3,a2=l5.slice(0,3).reduce((s,p)=>s+p.ventas,0)/3,tr=a1>0?((a2-a1)/a1)*100:0;out.push({icon:tr>5?"📈":tr<-5?"📉":"➡️",ck:tr>5?"green":tr<-5?"red":"gold",title:tr>5?"Tendencia positiva":tr<-5?"Tendencia negativa":"Ventas estables",detail:`Últimos 3 períodos vs 3 anteriores: ${tr>=0?"+":""}${tr.toFixed(1)}%`});}
  if(latest.sobrante!==0)out.push({icon:latest.sobrante>0?"✅":"🔴",ck:latest.sobrante>0?"green":"red",title:latest.sobrante>0?`Sobrante de ${fk(latest.sobrante)}`:`Faltante de ${fk(Math.abs(latest.sobrante))}`,detail:latest.sobrante>0?"El período cerró con saldo positivo.":"Período cerró en negativo. Revisar costos."});
  const pm={};periods.forEach(p=>p.products.forEach(pr=>{if(!pm[pr.nombre])pm[pr.nombre]=0;pm[pr.nombre]+=pr.importe;}));
  const top=Object.entries(pm).sort((a,b)=>b[1]-a[1])[0];
  if(top){const tv=periods.reduce((s,p)=>s+p.ventas,0);out.push({icon:"🏆",ck:"gold",title:`"${top[0]}" es el producto líder`,detail:`${fk(top[1])} acumulado · ${tv>0?(top[1]/tv*100).toFixed(1):0}% del total`});}
  return out;
}

/* ══ DASHBOARD ══ */
function Dashboard({periods,bizName,p1,p2,onPeriodClick}){
  const t=useT();
  const desc=[...periods].reverse(),latest=desc[0],prev=desc[1];
  const insights=genInsights(periods);
  const totV=periods.reduce((s,p)=>s+p.ventas,0),totU=periods.reduce((s,p)=>s+p.utilBruta,0);
  const totP1=periods.reduce((s,p)=>s+p.utilP1,0),totP2=periods.reduce((s,p)=>s+p.utilP2,0);
  const avgM=periods.reduce((s,p)=>s+p.margen,0)/periods.length;
  const dV=prev?((latest.ventas-prev.ventas)/(prev.ventas||1))*100:0;
  const dU=prev?((latest.utilBruta-prev.utilBruta)/(prev.utilBruta||1))*100:0;
  const cmap={green:t.green,gold:t.gold,red:t.red};
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      {/* HERO */}
      <div className="fu" onClick={()=>latest&&onPeriodClick(latest)}
        style={{position:"relative",overflow:"hidden",borderRadius:24,padding:"26px 24px",margin:"20px 0 16px",cursor:"pointer",background:`linear-gradient(135deg,${t.primary}22 0%,${t.blue}11 100%)`,border:`1px solid ${t.borderGlow}`,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",boxShadow:t.shadowHi,transition:`all .3s ${ease}`}}>
        <div style={{position:"absolute",top:"-50%",right:"-8%",width:"58%",paddingBottom:"58%",borderRadius:"50%",background:`radial-gradient(circle,${t.primary}33,transparent 65%)`,pointerEvents:"none"}}/>
        <div style={{position:"absolute",bottom:"-30%",left:"5%",width:"38%",paddingBottom:"38%",borderRadius:"50%",background:`radial-gradient(circle,${t.gold}1e,transparent 65%)`,pointerEvents:"none"}}/>
        <div style={{position:"relative"}}>
          <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:18}}>
            <div>
              <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:5}}>
                <div style={{width:8,height:8,borderRadius:"50%",background:t.green,boxShadow:`0 0 10px ${t.green}`}}/>
                <span style={{fontSize:11,fontWeight:700,color:t.textSub,letterSpacing:"0.1em",textTransform:"uppercase"}}>Último Período</span>
              </div>
              <span style={{fontSize:13,color:t.textSub,fontWeight:500}}>{latest?.name}</span>
            </div>
            <div style={{textAlign:"right"}}>
              <div style={{fontSize:11,color:t.textSub,marginBottom:3}}>Utilidad bruta</div>
              <div style={{fontSize:21,fontWeight:900,color:t.green,fontFamily:"'Space Grotesk',sans-serif"}}>{fk(latest?.utilBruta)}</div>
              <Badge color={latest?.margen>=15?t.green:latest?.margen>=10?t.gold:t.red} size="sm">{fp(latest?.margen)} margen</Badge>
            </div>
          </div>
          <div style={{marginBottom:16}}>
            <div style={{fontSize:12,color:t.textSub,marginBottom:6,fontWeight:500}}>Ventas totales</div>
            <div style={{fontSize:40,fontWeight:900,letterSpacing:"-0.04em",fontFamily:"'Space Grotesk',sans-serif",lineHeight:1}}>
              <GradText>{ff(latest?.ventas)}</GradText>
            </div>
          </div>
          <div style={{display:"flex",gap:18,flexWrap:"wrap"}}>
            <span style={{fontSize:12,fontWeight:700,color:dV>=0?t.green:t.red}}>{dV>=0?"↑":"↓"} {Math.abs(dV).toFixed(1)}% ventas vs anterior</span>
            <span style={{fontSize:12,fontWeight:700,color:dU>=0?t.green:t.red}}>{dU>=0?"↑":"↓"} {Math.abs(dU).toFixed(1)}% utilidad</span>
          </div>
        </div>
      </div>
      {/* KPIs */}
      <div style={{display:"grid",gridTemplateColumns:"repeat(2,1fr)",gap:10,marginBottom:4}}>
        <MetricCard label="Costo" value={fk(latest?.costo)} sub={fp(latest?.costosPct)+" de ventas"} color={t.red} icon="💸" delay={50}/>
        <MetricCard label="Inversión" value={fk(latest?.inversion)} sub="Capital activo" color={t.primary} icon="🏦" delay={100}/>
        <MetricCard label={p1} value={fk(latest?.utilP1)} sub="Utilidad neta" color={t.green} icon="👤" delay={150}/>
        <MetricCard label={p2} value={fk(latest?.utilP2)} sub="Utilidad neta" color={t.gold} icon="👤" delay={200}/>
        <MetricCard label="Salario" value={fk(latest?.salario)} sub="Nómina pagada" color={t.blue} icon="💼" delay={250}/>
        <MetricCard label="Sobrante" value={fk(latest?.sobrante)} sub={latest?.sobrante>=0?"Saldo positivo":"Faltante"} color={latest?.sobrante>=0?t.green:t.red} icon={latest?.sobrante>=0?"✅":"⚠️"} delay={300}/>
      </div>
      {/* INSIGHTS */}
      <SLbl>💡 Análisis Automático</SLbl>
      <div style={{display:"flex",flexDirection:"column",gap:8}}>
        {insights.map((ins,i)=>{const c=cmap[ins.ck]||t.text;return(
          <div key={i} className="fu" style={{position:"relative",background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",borderRadius:16,padding:"14px 16px 14px 20px",display:"flex",gap:12,alignItems:"flex-start",border:`1px solid ${t.border}`,boxShadow:t.shadow,animationDelay:`${i*55}ms`}}>
            <div style={{position:"absolute",left:0,top:10,bottom:10,width:3.5,background:c,borderRadius:2,boxShadow:`0 0 12px ${c}77`}}/>
            <span style={{fontSize:22,flexShrink:0}}>{ins.icon}</span>
            <div><div style={{fontSize:13,fontWeight:700,color:c,marginBottom:4,lineHeight:1.3}}>{ins.title}</div><div style={{fontSize:12,color:t.textSub,lineHeight:1.6}}>{ins.detail}</div></div>
          </div>
        );})}
      </div>
      {/* TOTALS */}
      <SLbl>Totales Históricos</SLbl>
      <Card glow>
        {[["Períodos",periods.length,t.text],["Ventas acumuladas",ff(totV),t.text],["Utilidad bruta",ff(totU),t.green],["Margen promedio",fp(avgM),t.gold],[p1+" acum.",ff(totP1),t.primary],[p2+" acum.",ff(totP2),t.primary]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
    </div>
  );
}

/* ══ PERÍODOS ══ */
function Periodos({periods,onSelect}){
  const t=useT();const[q,setQ]=useState("");
  const desc=[...periods].reverse();const filtered=q?desc.filter(p=>p.name.toLowerCase().includes(q.toLowerCase())):desc;
  const avgU=periods.reduce((s,p)=>s+p.utilBruta,0)/(periods.length||1);
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      <div style={{padding:"20px 0 16px"}}>
        <h2 style={{fontSize:28,fontWeight:900,margin:"0 0 4px",fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.02em"}}><GradText>Períodos</GradText></h2>
        <div style={{fontSize:13,color:t.textSub}}>{periods.length} períodos registrados</div>
      </div>
      <SearchBar value={q} onChange={setQ} placeholder="Buscar período…"/>
      <div style={{display:"flex",flexDirection:"column",gap:9}}>
        {filtered.map((p,i)=>{
          const perf=p.utilBruta>=avgU*1.1?"above":p.utilBruta<avgU*0.9?"below":"avg";
          const pc=perf==="above"?t.green:perf==="below"?t.red:t.gold;
          return(
            <Card key={p.name} onClick={()=>onSelect(p)} style={{padding:"16px 18px"}} delay={Math.min(i,15)*30}>
              <div style={{display:"flex",alignItems:"center",gap:14}}>
                <div style={{width:48,height:48,borderRadius:15,flexShrink:0,background:t.primaryGrad,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,fontWeight:800,color:"#fff",boxShadow:`0 6px 18px ${t.primary}44`,fontFamily:"'Space Grotesk',sans-serif"}}>#{p.num}</div>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{fontSize:15,fontWeight:700,color:t.text,fontFamily:"'Space Grotesk',sans-serif",marginBottom:3}}>{p.name}</div>
                  <div style={{fontSize:12,color:t.textSub}}>Ventas: {fk(p.ventas)} · Margen: {fp(p.margen)}</div>
                </div>
                <div style={{textAlign:"right",flexShrink:0}}>
                  <div style={{fontSize:18,fontWeight:800,color:pc,fontFamily:"'Space Grotesk',sans-serif"}}>{fk(p.utilBruta)}</div>
                  <div style={{fontSize:10,color:pc,fontWeight:700,marginTop:3}}>{perf==="above"?"↑ sobre media":perf==="below"?"↓ bajo media":"≈ media"}</div>
                </div>
                <span style={{color:t.textSub,fontSize:20,opacity:.45}}>›</span>
              </div>
            </Card>
          );
        })}
      </div>
    </div>
  );
}

/* ══ PERIOD DETAIL ══ */
function PeriodDetail({p,onBack,p1,p2,allPeriods}){
  const t=useT();const maxDia=Math.max(...p.dias.map(d=>d.ventas),1);
  const ranks=[t.gold,"#9CA3AF","#CD7F32"];
  const avgV=allPeriods.reduce((s,x)=>s+x.ventas,0)/allPeriods.length;
  const avgM=allPeriods.reduce((s,x)=>s+x.margen,0)/allPeriods.length;
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      <div style={{display:"flex",alignItems:"center",gap:14,padding:"18px 0 16px"}}>
        <button onClick={onBack} style={{background:t.card,backdropFilter:"blur(20px)",WebkitBackdropFilter:"blur(20px)",border:`1px solid ${t.border}`,borderRadius:14,padding:"10px 18px",color:t.primary,fontSize:14,fontWeight:700,fontFamily:"inherit",display:"flex",alignItems:"center",gap:6,transition:`all .2s ${ease}`,boxShadow:t.shadow}}>← Volver</button>
        <div>
          <h2 style={{margin:0,fontSize:20,fontWeight:800,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{p.name}</h2>
          <div style={{fontSize:11,color:t.textSub}}>Período #{p.num}</div>
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10,marginBottom:16}}>
        {[["Ventas",fk(p.ventas),t.text,p.ventas>=avgV?t.green:t.red],["Utilidad",fk(p.utilBruta),t.green,null],["Margen",fp(p.margen),p.margen>=avgM?t.green:t.gold,null]].map(([l,v,c,ind],i)=>(
          <div key={l} className="fu" style={{background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${t.border}`,borderRadius:18,padding:"15px 12px",textAlign:"center",boxShadow:t.shadow,animationDelay:`${i*50}ms`}}>
            <div style={{fontSize:9,color:t.textSub,fontWeight:700,letterSpacing:"0.09em",textTransform:"uppercase",marginBottom:8}}>{l}</div>
            <div style={{fontSize:18,fontWeight:800,color:c,fontFamily:"'Space Grotesk',sans-serif"}}>{v}{ind&&<span style={{fontSize:10,color:ind,marginLeft:3}}>{p.ventas>=avgV?"↑":"↓"}</span>}</div>
          </div>
        ))}
      </div>
      <SLbl>Financiero</SLbl>
      <Card glow>
        {[["Ventas netas",ff(p.ventas),t.text],["Costo total",ff(p.costo),t.red],["Utilidad bruta",ff(p.utilBruta),t.green],["Efectivo a llevar",ff(p.efectivo),t.text],["Inversión restante",ff(p.inversion),t.primary],["Sobrante",ff(p.sobrante),p.sobrante>=0?t.green:t.red]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
      <SLbl>Distribución de Utilidades</SLbl>
      {[[p1,p.utilP1,p.itemsP1],[p2,p.utilP2,p.itemsP2]].map(([name,util,items],i)=>(
        <Card key={name} style={{marginBottom:12}} delay={i*80}>
          <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:items.length?14:0}}>
            <div style={{width:50,height:50,borderRadius:16,background:t.primaryGrad,display:"flex",alignItems:"center",justifyContent:"center",fontSize:24,flexShrink:0,boxShadow:`0 6px 20px ${t.primary}44`}}>👤</div>
            <div>
              <div style={{fontSize:13,color:t.textSub,fontWeight:600,marginBottom:4}}>{name}</div>
              <div style={{fontSize:28,fontWeight:900,color:t.gold,fontFamily:"'Space Grotesk',sans-serif",lineHeight:1}}>{fk(util)}</div>
            </div>
          </div>
          {items.length>0&&<div style={{borderTop:`1px solid ${t.border}`,paddingTop:12,display:"flex",flexWrap:"wrap",gap:7}}>
            {items.map(it=><span key={it.nombre} style={{background:t.primaryDim,color:t.primary,borderRadius:999,padding:"5px 12px",fontSize:11,fontWeight:600,border:`1px solid ${t.primary}22`}}>{it.nombre} ×{it.cantidad}</span>)}
          </div>}
        </Card>
      ))}
      <SLbl>Pagos y Gastos</SLbl>
      <Card>
        {[["Salario dependiente",ff(p.salario)],["Seguridad",ff(p.seguridad)],["Económico",ff(p.economico)]].map(([l,v])=><SRow key={l} label={l} val={v}/>)}
      </Card>
      {p.dias.filter(d=>d.ventas>0).length>0&&<>
        <SLbl>Ventas por Día</SLbl>
        <Card>
          {p.dias.filter(d=>d.ventas>0).map(d=>(
            <div key={d.dia} style={{marginBottom:14}}>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:7}}>
                <span style={{fontSize:12,color:t.textSub,fontWeight:600}}>DÍA {d.dia}</span>
                <span style={{fontSize:14,fontWeight:700,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{fk(d.ventas)}</span>
              </div>
              <div style={{height:7,background:t.muted,borderRadius:4}}>
                <div style={{height:"100%",width:`${(d.ventas/maxDia)*100}%`,background:t.primaryGrad,borderRadius:4,boxShadow:`0 0 10px ${t.primary}77`,transition:`width .55s ${ease}`}}/>
              </div>
            </div>
          ))}
        </Card>
      </>}
      {p.top10.length>0&&<>
        <SLbl>Top 10 Productos</SLbl>
        <Card>
          {p.top10.map((prod,i)=>(
            <div key={prod.nombre} style={{display:"flex",alignItems:"center",gap:12,padding:"11px 0",borderBottom:i<p.top10.length-1?`1px solid ${t.border}`:"none"}}>
              <div style={{width:30,height:30,borderRadius:10,flexShrink:0,background:i<3?`linear-gradient(135deg,${ranks[i]},${ranks[i]}aa)`:t.muted,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,fontWeight:800,color:i<3?"#fff":t.textSub,boxShadow:i<3?`0 4px 12px ${ranks[i]}55`:"none",fontFamily:"'Space Grotesk',sans-serif"}}>{i+1}</div>
              <div style={{flex:1,fontSize:13,color:t.text,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:500}}>{prod.nombre}</div>
              <div style={{textAlign:"right",flexShrink:0}}>
                <div style={{fontSize:14,fontWeight:700,color:t.green,fontFamily:"'Space Grotesk',sans-serif"}}>{fk(prod.importe)}</div>
                <div style={{fontSize:10,color:t.textSub}}>×{prod.ventasQty}</div>
              </div>
            </div>
          ))}
        </Card>
      </>}
    </div>
  );
}

/* ══ ANÁLISIS ══ */
function Analisis({periods,p1,p2}){
  const t=useT();const[chart,setChart]=useState("ventas");
  const desc=[...periods].reverse(),LIMIT=20;
  const cd=desc.slice(0,LIMIT).reverse().map(p=>({name:p.name.length>8?`#${p.num}`:p.name,Ventas:Math.round(p.ventas),Utilidad:Math.round(p.utilBruta),Costo:Math.round(p.costo),Margen:+p.margen.toFixed(1),[p1]:Math.round(p.utilP1),[p2]:Math.round(p.utilP2)}));
  const avgM=periods.reduce((s,p)=>s+p.margen,0)/periods.length;
  const pm={};periods.forEach(p=>p.products.forEach(pr=>{if(!pm[pr.nombre])pm[pr.nombre]=0;pm[pr.nombre]+=pr.importe;}));
  const prodTop=Object.entries(pm).sort((a,b)=>b[1]-a[1]).slice(0,10);
  const tabs=[["ventas","Ventas"],["margen","Margen %"],["socios","Socios"],["productos","Productos"]];
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      <div style={{padding:"20px 0 16px"}}>
        <h2 style={{fontSize:28,fontWeight:900,margin:"0 0 4px",fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.02em"}}><GradText>Análisis</GradText></h2>
        <div style={{fontSize:13,color:t.textSub}}>Tendencias y métricas avanzadas</div>
      </div>
      <div style={{display:"flex",gap:7,marginBottom:18,overflowX:"auto",paddingBottom:4}}>
        {tabs.map(([id,lbl])=>(
          <button key={id} onClick={()=>setChart(id)}
            style={{flexShrink:0,background:chart===id?t.primaryGrad:t.card,backdropFilter:"blur(20px)",WebkitBackdropFilter:"blur(20px)",border:`1px solid ${chart===id?t.primary:t.border}`,borderRadius:999,padding:"9px 22px",color:chart===id?"#fff":t.textSub,fontSize:13,fontWeight:700,fontFamily:"inherit",boxShadow:chart===id?`0 6px 20px ${t.primary}44`:t.shadow,transition:`all .2s ${ease}`}}>{lbl}</button>
        ))}
      </div>
      {chart==="ventas"&&<Card glow style={{paddingTop:22}}>
        <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:18,fontFamily:"'Space Grotesk',sans-serif"}}>📈 Ventas, Utilidad y Costo</div>
        <ResponsiveContainer width="100%" height={230}><LineChart data={cd} margin={{top:5,right:10,bottom:5,left:0}}><CartesianGrid strokeDasharray="3 3" stroke={t.border}/><XAxis dataKey="name" tick={{fill:t.textSub,fontSize:9}}/><YAxis tick={{fill:t.textSub,fontSize:9}} tickFormatter={v=>fk(v)} width={58}/><Tooltip content={<CustomTT/>}/><Legend wrapperStyle={{fontSize:11,color:t.textSub}}/><Line type="monotone" dataKey="Ventas" stroke={t.primary} strokeWidth={2.5} dot={false} activeDot={{r:5,fill:t.primary}}/><Line type="monotone" dataKey="Utilidad" stroke={t.green} strokeWidth={2.5} dot={false} activeDot={{r:5}}/><Line type="monotone" dataKey="Costo" stroke={t.red} strokeWidth={1.5} dot={false} strokeDasharray="5 3"/></LineChart></ResponsiveContainer>
      </Card>}
      {chart==="margen"&&<Card glow style={{paddingTop:22}}>
        <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:18,fontFamily:"'Space Grotesk',sans-serif"}}>📊 Evolución del Margen</div>
        <ResponsiveContainer width="100%" height={230}><AreaChart data={cd} margin={{top:5,right:10,bottom:5,left:0}}><defs><linearGradient id="gm" x1="0" y1="0" x2="0" y2="1"><stop offset="5%" stopColor={t.primary} stopOpacity={0.3}/><stop offset="95%" stopColor={t.primary} stopOpacity={0.02}/></linearGradient></defs><CartesianGrid strokeDasharray="3 3" stroke={t.border}/><XAxis dataKey="name" tick={{fill:t.textSub,fontSize:9}}/><YAxis tick={{fill:t.textSub,fontSize:9}} tickFormatter={v=>v+"%"} width={42}/><Tooltip content={<CustomTT/>}/><ReferenceLine y={avgM} stroke={t.gold} strokeDasharray="5 3" label={{value:"Prom",fill:t.gold,fontSize:10}}/><Area type="monotone" dataKey="Margen" stroke={t.primary} fill="url(#gm)" strokeWidth={2.5}/></AreaChart></ResponsiveContainer>
        <div style={{fontSize:12,color:t.textSub,marginTop:12,textAlign:"center"}}>Promedio histórico: {fp(avgM)}</div>
      </Card>}
      {chart==="socios"&&<Card glow style={{paddingTop:22}}>
        <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:18,fontFamily:"'Space Grotesk',sans-serif"}}>👥 Utilidad por Socio</div>
        <ResponsiveContainer width="100%" height={230}><BarChart data={cd} margin={{top:5,right:10,bottom:5,left:0}}><CartesianGrid strokeDasharray="3 3" stroke={t.border}/><XAxis dataKey="name" tick={{fill:t.textSub,fontSize:9}}/><YAxis tick={{fill:t.textSub,fontSize:9}} tickFormatter={v=>fk(v)} width={58}/><Tooltip content={<CustomTT/>}/><Legend wrapperStyle={{fontSize:11}}/><Bar dataKey={p1} fill={t.primary} radius={[5,5,0,0]}/><Bar dataKey={p2} fill={t.gold} radius={[5,5,0,0]}/></BarChart></ResponsiveContainer>
      </Card>}
      {chart==="productos"&&<Card glow style={{paddingTop:22}}>
        <div style={{fontSize:15,fontWeight:700,color:t.text,marginBottom:18,fontFamily:"'Space Grotesk',sans-serif"}}>🏆 Top 10 Histórico</div>
        <ResponsiveContainer width="100%" height={260}><BarChart data={prodTop.map(([n,v])=>({name:n.length>14?n.slice(0,14)+"…":n,Ventas:v}))} layout="vertical" margin={{top:0,right:16,bottom:0,left:0}}><CartesianGrid strokeDasharray="3 3" stroke={t.border}/><XAxis type="number" tick={{fill:t.textSub,fontSize:9}} tickFormatter={v=>fk(v)}/><YAxis type="category" dataKey="name" tick={{fill:t.textSub,fontSize:9}} width={96}/><Tooltip content={<CustomTT/>}/><Bar dataKey="Ventas" fill={t.green} radius={[0,5,5,0]}/></BarChart></ResponsiveContainer>
      </Card>}
      <SLbl>Estadísticas del Negocio</SLbl>
      <Card glow>
        {[["Ventas totales",ff(periods.reduce((s,p)=>s+p.ventas,0)),t.text],["Mejor período",desc.reduce((a,b)=>a.ventas>b.ventas?a:b,desc[0]).name,t.gold],["Mayor margen",fp(Math.max(...periods.map(p=>p.margen))),t.green],["Margen promedio",fp(avgM),t.gold],["Total salarios",ff(periods.reduce((s,p)=>s+p.salario,0)),t.textSub]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
    </div>
  );
}

/* ══ INVENTARIO ══ */
function Inventario({periods}){
  const t=useT();const desc=[...periods].reverse();
  const[idx,setIdx]=useState(0),[q,setQ]=useState(""),[open,setOpen]=useState(false),[sortBy,setSortBy]=useState("nombre");
  const p=desc[idx];
  const sorted=[...(p?.products||[])].filter(pr=>!q||pr.nombre.toLowerCase().includes(q.toLowerCase())).sort((a,b)=>sortBy==="importe"?b.importe-a.importe:sortBy==="final"?b.final-a.final:a.nombre.localeCompare(b.nombre,"es"));
  const totV=p?.products.reduce((s,pr)=>s+pr.importe,0)||0,totU=p?.products.reduce((s,pr)=>s+pr.utilidad,0)||0,wS=p?.products.filter(pr=>pr.importe>0).length||0;
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      <div style={{padding:"20px 0 16px"}}>
        <h2 style={{fontSize:28,fontWeight:900,margin:0,fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.02em"}}><GradText>Inventario</GradText></h2>
      </div>
      <div style={{position:"relative",marginBottom:12}}>
        <button onClick={()=>setOpen(!open)} style={{width:"100%",background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${open?t.primary:t.border}`,borderRadius:16,padding:"14px 18px",color:t.text,fontSize:13,cursor:"pointer",textAlign:"left",display:"flex",justifyContent:"space-between",fontFamily:"inherit",transition:`all .2s ${ease}`,boxShadow:open?t.shadowHi:t.shadow}}>
          <span>📅 {p?.name}</span>
          <span style={{color:t.primary,fontSize:12,display:"inline-block",transform:open?"rotate(180deg)":"none",transition:`transform .2s ${ease}`}}>▼</span>
        </button>
        {open&&<div className="fu" style={{position:"absolute",top:"calc(100% + 8px)",left:0,right:0,background:t.cardSolid,border:`1px solid ${t.borderHi}`,borderRadius:18,zIndex:100,maxHeight:260,overflowY:"auto",boxShadow:t.shadowHi}}>
          {desc.map((per,i)=><div key={per.name} onClick={()=>{setIdx(i);setOpen(false);}} style={{padding:"13px 18px",fontSize:13,cursor:"pointer",color:i===idx?t.primary:t.text,background:i===idx?t.primaryDim:"transparent",borderBottom:i<desc.length-1?`1px solid ${t.border}`:"none",fontWeight:i===idx?700:400,transition:`background .15s ${ease}`}}>{per.name}</div>)}
        </div>}
      </div>
      <SearchBar value={q} onChange={setQ} placeholder="Buscar producto…"/>
      <div style={{display:"flex",gap:6,marginBottom:16,background:t.card,borderRadius:14,padding:5,border:`1px solid ${t.border}`}}>
        {[["nombre","A-Z"],["importe","Ventas ↓"],["final","Stock ↓"]].map(([k,l])=>(
          <button key={k} onClick={()=>setSortBy(k)} style={{flex:1,background:sortBy===k?t.primaryGrad:"none",border:"none",borderRadius:10,padding:"9px 4px",color:sortBy===k?"#fff":t.textSub,fontSize:11,fontWeight:700,fontFamily:"inherit",transition:`all .2s ${ease}`,boxShadow:sortBy===k?`0 4px 14px ${t.primary}44`:"none"}}>{l}</button>
        ))}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(4,1fr)",gap:8,marginBottom:16}}>
        {[["Prods",p?.products.length||0,t.text],["Vendidos",wS,t.green],["Ventas",fk(totV),t.gold],["Utilidad",fk(totU),t.green]].map(([l,v,c],i)=>(
          <div key={l} className="fu" style={{background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${t.border}`,borderRadius:16,padding:"13px 8px",textAlign:"center",boxShadow:t.shadow,animationDelay:`${i*40}ms`}}>
            <div style={{fontSize:9,color:t.textSub,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em",marginBottom:6}}>{l}</div>
            <div style={{fontSize:17,fontWeight:800,color:c,fontFamily:"'Space Grotesk',sans-serif"}}>{v}</div>
          </div>
        ))}
      </div>
      <div style={{display:"flex",flexDirection:"column",gap:7}}>
        {sorted.map((pr,i)=>(
          <div key={pr.nombre} className="fu" style={{background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${pr.importe>0?t.borderGlow:t.border}`,borderRadius:16,padding:"12px 16px",display:"flex",alignItems:"center",gap:12,boxShadow:pr.importe>0?`0 2px 16px ${t.primary}12`:t.shadow,animationDelay:`${Math.min(i,20)*18}ms`}}>
            <div style={{width:10,height:10,borderRadius:"50%",flexShrink:0,background:pr.importe>0?t.green:"transparent",border:`2px solid ${pr.importe>0?t.green:t.textMuted}`,boxShadow:pr.importe>0?`0 0 8px ${t.green}88`:"none"}}/>
            <div style={{flex:1,minWidth:0}}>
              <div style={{fontSize:13,fontWeight:600,color:t.text,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{pr.nombre}</div>
              <div style={{fontSize:11,color:t.textSub,marginTop:2}}>{pr.cat} · {ff(pr.precio)} · ×{pr.ventasQty}</div>
            </div>
            <div style={{textAlign:"right",flexShrink:0}}>
              <div style={{fontSize:14,fontWeight:700,color:pr.importe>0?t.green:t.textSub,fontFamily:"'Space Grotesk',sans-serif"}}>{pr.importe>0?fk(pr.importe):"$0"}</div>
              <div style={{fontSize:10,color:t.textSub,marginTop:2}}>Stock: {pr.final}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/* ══ RESUMEN ══ */
function Resumen({periods,p1,p2}){
  const t=useT();if(!periods.length)return null;
  const desc=[...periods].reverse(),tot=k=>periods.reduce((s,p)=>s+(p[k]||0),0),avg=k=>tot(k)/periods.length;
  const tV=tot("ventas"),tU=tot("utilBruta"),tC=tot("costo");
  const pm={};periods.forEach(p=>p.products.forEach(pr=>{if(!pm[pr.nombre])pm[pr.nombre]={i:0,q:0};pm[pr.nombre].i+=pr.importe;pm[pr.nombre].q+=pr.ventasQty;}));
  const top10=Object.entries(pm).sort((a,b)=>b[1].i-a[1].i).slice(0,10);
  const bP=desc.reduce((a,b)=>a.utilBruta>b.utilBruta?a:b,desc[0]),wP=desc.reduce((a,b)=>a.utilBruta<b.utilBruta?a:b,desc[0]);
  const ranks=[t.gold,"#9CA3AF","#CD7F32"];
  return(
    <div style={{padding:"0 16px 8px",maxWidth:680,margin:"0 auto"}}>
      <div style={{padding:"20px 0 16px"}}>
        <h2 style={{fontSize:28,fontWeight:900,margin:"0 0 4px",fontFamily:"'Space Grotesk',sans-serif",letterSpacing:"-0.02em"}}><GradText>Resumen</GradText></h2>
        <div style={{fontSize:13,color:t.textSub}}>{periods.length} períodos analizados</div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:10,marginBottom:22}}>
        {[["Ventas",ff(tV),t.text],["Utilidad",ff(tU),t.green],["Margen",fp(tV>0?tU/tV*100:0),t.gold]].map(([l,v,c],i)=>(
          <div key={l} className="fu" style={{background:t.card,backdropFilter:"blur(22px)",WebkitBackdropFilter:"blur(22px)",border:`1px solid ${t.border}`,borderRadius:18,padding:"18px 14px",boxShadow:t.shadow,animationDelay:`${i*60}ms`}}>
            <div style={{fontSize:10,color:t.textSub,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.08em",marginBottom:9}}>{l}</div>
            <div style={{fontSize:17,fontWeight:800,color:c,fontFamily:"'Space Grotesk',sans-serif",wordBreak:"break-all",lineHeight:1.2}}>{v}</div>
          </div>
        ))}
      </div>
      <SLbl>Totales Acumulados</SLbl>
      <Card glow>
        {[["Ventas totales",ff(tV),t.text],["Costo total",ff(tC),t.red],["Utilidad bruta",ff(tU),t.green],["Margen total",fp(tV>0?tU/tV*100:0),t.gold],[p1+" total",ff(tot("utilP1")),t.primary],[p2+" total",ff(tot("utilP2")),t.primary],["Salarios",ff(tot("salario")),t.textSub],["Seguridad",ff(tot("seguridad")),t.textSub],["Económico",ff(tot("economico")),t.textSub]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
      <SLbl>Promedios por Período</SLbl>
      <Card>
        {[["Ventas",fk(avg("ventas")),t.text],["Utilidad",fk(avg("utilBruta")),t.green],["Costo",fk(avg("costo")),t.red],["Margen",fp(periods.reduce((s,p)=>s+p.margen,0)/periods.length),t.gold],["Salario",fk(avg("salario")),t.textSub]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
      <SLbl>Períodos Destacados</SLbl>
      <Card>
        {[["🏆 Mejor utilidad",`${bP.name} (${fk(bP.utilBruta)})`,t.green],["⚠️ Menor utilidad",`${wP.name} (${fk(wP.utilBruta)})`,t.red],["📈 Mayor margen",fp(Math.max(...periods.map(p=>p.margen))),t.gold],["📉 Menor margen",fp(Math.min(...periods.map(p=>p.margen))),t.red]].map(([l,v,c])=><SRow key={l} label={l} val={v} color={c}/>)}
      </Card>
      <SLbl>Top 10 Históricos</SLbl>
      <Card>
        {top10.map(([name,d],i)=>(
          <div key={name} style={{display:"flex",alignItems:"center",gap:12,padding:"11px 0",borderBottom:i<9?`1px solid ${t.border}`:"none"}}>
            <div style={{width:30,height:30,borderRadius:10,flexShrink:0,background:i<3?`linear-gradient(135deg,${ranks[i]},${ranks[i]}aa)`:t.muted,display:"flex",alignItems:"center",justifyContent:"center",fontSize:12,fontWeight:800,color:i<3?"#fff":t.textSub,boxShadow:i<3?`0 4px 12px ${ranks[i]}55`:"none",fontFamily:"'Space Grotesk',sans-serif"}}>{i+1}</div>
            <div style={{flex:1,fontSize:13,color:t.text,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",fontWeight:500}}>{name}</div>
            <div style={{textAlign:"right"}}><div style={{fontSize:14,fontWeight:700,color:t.green,fontFamily:"'Space Grotesk',sans-serif"}}>{fk(d.i)}</div><div style={{fontSize:10,color:t.textSub}}>×{d.q}</div></div>
          </div>
        ))}
      </Card>
    </div>
  );
}

/* ══ ADMIN PANEL ══ */
function AdminPanel({currentUser,onLogout,theme,toggleTheme}){
  const t=useT();
  const[users,setUsers]=useState([]),[stats,setStats]=useState([]);
  const[modal,setModal]=useState(null),[loading,setLoading]=useState(true),[tab,setTab]=useState("users");
  const[form,setForm]=useState({username:"",password:"",role:"user",active:true});
  const[formErr,setFormErr]=useState(""),[saving,setSaving]=useState(false);
  const refresh=useCallback(async()=>{setLoading(true);try{const[us,st]=await Promise.all([UsersAPI.getAll(),StatsAPI.getAll()]);setUsers(us);setStats(st);}catch(e){console.error(e);}setLoading(false);},[]);
  useEffect(()=>{refresh();},[refresh]);
  const sMap=useMemo(()=>{const m={};stats.forEach(s=>m[s.username]=s);return m;},[stats]);
  const totalToday=stats.reduce((s,st)=>s+todayO(st.login_history),0);
  const activeToday=stats.filter(st=>todayO(st.login_history)>0).length;
  const openAdd=()=>{setForm({username:"",password:"",role:"user",active:true});setFormErr("");setModal("add");};
  const openEdit=u=>{setForm({username:u.username,password:"",role:u.role,active:u.active!==0});setFormErr("");setModal(u);};
  const saveUser=async()=>{
    if(modal==="add"&&!form.username.trim())return setFormErr("El usuario es requerido");
    if(!form.password&&modal==="add")return setFormErr("La contraseña es requerida");
    setSaving(true);setFormErr("");
    try{if(modal==="add")await UsersAPI.create({username:form.username.trim(),password:form.password,role:form.role,active:form.active});else await UsersAPI.update(modal.username,{password:form.password||undefined,role:form.role,active:form.active});setModal(null);refresh();}catch(e){setFormErr(e.message);}
    setSaving(false);
  };
  const deleteUser=async u=>{if(!confirm(`¿Eliminar a ${u.username}?`))return;try{await UsersAPI.delete(u.username);refresh();}catch(e){alert(e.message);}};
  return(
    <div style={{background:t.bg,minHeight:"100vh",color:t.text,fontFamily:"'Inter',system-ui,sans-serif",position:"relative"}}>
      <AnimBg/>
      <div style={{position:"relative",zIndex:1}}>
        <div style={{background:t.navBg,backdropFilter:"blur(24px)",WebkitBackdropFilter:"blur(24px)",borderBottom:`1px solid ${t.border}`,padding:"14px 22px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:100}}>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            <ArgallLogo size={32}/>
            <div>
              <div style={{fontSize:16,fontWeight:900,fontFamily:"'Space Grotesk',sans-serif"}}><GradText>Argall</GradText><span style={{color:t.text}}> Admin</span></div>
              <div style={{fontSize:10,color:t.textSub}}>Panel de Control</div>
            </div>
          </div>
          <div style={{display:"flex",alignItems:"center",gap:10}}>
            <ThemeBtn theme={theme} toggle={toggleTheme}/>
            <Badge color={t.gold}>👑 {currentUser.username}</Badge>
            <Btn variant="ghost" onClick={onLogout} style={{padding:"7px 14px",fontSize:12}}>Salir</Btn>
          </div>
        </div>
        <div style={{padding:"0 20px",maxWidth:720,margin:"0 auto"}}>
          <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:12,margin:"24px 0 20px"}}>
            {[["👥","Usuarios",users.length,t.primary],["🟢","Activos hoy",activeToday,t.green],["🔑","Logins hoy",totalToday,t.gold]].map(([icon,l,v,c],i)=>(
              <MetricCard key={l} label={l} value={v} icon={icon} color={c} delay={i*60}/>
            ))}
          </div>
          <div style={{display:"inline-flex",background:t.card,backdropFilter:"blur(20px)",WebkitBackdropFilter:"blur(20px)",borderRadius:16,padding:5,marginBottom:20,border:`1px solid ${t.border}`,gap:4}}>
            {[["users","👤 Gestión"],["stats","🔍 Espionaje"]].map(([id,lbl])=>(
              <button key={id} onClick={()=>setTab(id)} style={{background:tab===id?t.primaryGrad:"none",color:tab===id?"#fff":t.textSub,border:"none",borderRadius:12,padding:"10px 22px",fontSize:13,fontWeight:700,fontFamily:"inherit",boxShadow:tab===id?`0 4px 16px ${t.primary}44`:"none",transition:`all .2s ${ease}`}}>{lbl}</button>
            ))}
          </div>
          {tab==="users"&&<>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
              <span style={{fontSize:13,color:t.textSub}}>{users.length} usuarios registrados</span>
              <Btn variant="primary" onClick={openAdd} style={{padding:"10px 20px",fontSize:13}}>+ Nuevo Usuario</Btn>
            </div>
            {loading?<div style={{textAlign:"center",color:t.textSub,padding:48,fontSize:14}}>Cargando…</div>:
            users.map((u,i)=>{
              const st=sMap[u.username]||{};const isAdmin=u.role==="admin",isSelf=u.username===currentUser.username;
              return(
                <Card key={u.username} style={{marginBottom:12,padding:"18px 20px"}} delay={i*40}>
                  <div style={{display:"flex",alignItems:"center",gap:14}}>
                    <div style={{width:52,height:52,borderRadius:17,flexShrink:0,background:isAdmin?t.goldGrad:t.primaryGrad,display:"flex",alignItems:"center",justifyContent:"center",fontSize:24,boxShadow:isAdmin?t.shadowGold:t.shadowHi}}>{isAdmin?"👑":"👤"}</div>
                    <div style={{flex:1,minWidth:0}}>
                      <div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap",marginBottom:5}}>
                        <span style={{fontSize:16,fontWeight:800,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{u.username}</span>
                        <Badge color={isAdmin?t.gold:t.primary}>{isAdmin?"ADMIN":"USUARIO"}</Badge>
                        {u.active===0&&<Badge color={t.red}>INACTIVO</Badge>}
                        {isSelf&&<Badge color={t.green}>TÚ</Badge>}
                      </div>
                      <div style={{fontSize:12,color:t.textSub,marginBottom:6}}>{st.business_name?`📊 ${st.business_name}`:"Sin Excel cargado"}</div>
                      <div style={{display:"flex",gap:14,flexWrap:"wrap"}}>
                        {[`🔑 ${st.total_logins||0}`,`📅 ${todayO(st.login_history)}× hoy`,`⏱ ${tAgo(st.last_login)}`].map(s=><span key={s} style={{fontSize:11,color:t.textSub}}>{s}</span>)}
                      </div>
                    </div>
                    <div style={{display:"flex",gap:8,flexShrink:0}}>
                      <Btn variant="ghost" onClick={()=>openEdit(u)} style={{padding:"8px 14px",fontSize:12}}>✏️</Btn>
                      {!isSelf&&<Btn variant="danger" onClick={()=>deleteUser(u)} style={{padding:"8px 14px",fontSize:12}}>🗑</Btn>}
                    </div>
                  </div>
                </Card>
              );
            })}
          </>}
          {tab==="stats"&&<>
            <div style={{fontSize:13,color:t.textSub,marginBottom:16}}>Estadísticas de uso en tiempo real 👁️</div>
            {loading?<div style={{textAlign:"center",color:t.textSub,padding:48}}>Cargando…</div>:
            users.map((u,i)=>{
              const st=sMap[u.username]||{};const hist=st.login_history||[];
              const usr=users.find(x=>x.username===u.username);
              const daysActive=usr?Math.max(1,Math.ceil((Date.now()-usr.created_at)/86400000)):1;
              const dailyAvg=hist.length?(hist.reduce((s,h)=>s+h.count,0)/daysActive).toFixed(1):"0.0";
              const partners=Array.isArray(st.partners)?st.partners:[];
              return(
                <Card key={u.username} style={{marginBottom:16}} delay={i*50}>
                  <div style={{display:"flex",alignItems:"center",gap:12,marginBottom:14,paddingBottom:14,borderBottom:`1px solid ${t.border}`}}>
                    <div style={{width:44,height:44,borderRadius:14,background:u.role==="admin"?t.goldGrad:t.primaryGrad,display:"flex",alignItems:"center",justifyContent:"center",fontSize:20,boxShadow:u.role==="admin"?t.shadowGold:t.shadowHi}}>{u.role==="admin"?"👑":"👤"}</div>
                    <div style={{flex:1}}>
                      <div style={{fontSize:15,fontWeight:800,color:t.text,fontFamily:"'Space Grotesk',sans-serif"}}>{u.username}</div>
                      <div style={{fontSize:12,color:t.textSub}}>{st.business_name?`📊 ${st.business_name}`:"Sin datos aún"}</div>
                    </div>
                    {st.last_login&&<div style={{textAlign:"right"}}>
                      <div style={{fontSize:10,color:t.textSub}}>Última sesión</div>
                      <div style={{fontSize:13,fontWeight:700,color:todayO(hist)>0?t.green:t.textSub}}>{tAgo(st.last_login)}</div>
                    </div>}
                  </div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:8,marginBottom:14}}>
                    {[["Total",st.total_logins||0,t.text],["Hoy",todayO(hist),t.green],["Prom/día",dailyAvg,t.gold]].map(([l,v,c])=>(
                      <div key={l} style={{background:t.muted,borderRadius:12,padding:"10px",textAlign:"center"}}>
                        <div style={{fontSize:9,color:t.textSub,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em",marginBottom:4}}>{l}</div>
                        <div style={{fontSize:18,fontWeight:800,color:c,fontFamily:"'Space Grotesk',sans-serif"}}>{v}</div>
                      </div>
                    ))}
                  </div>
                  {hist.length>0&&<div style={{marginBottom:14}}>
                    <div style={{fontSize:10,color:t.textSub,fontWeight:700,marginBottom:8,textTransform:"uppercase",letterSpacing:"0.07em"}}>Actividad — últimos 14 días</div>
                    <div style={{display:"flex",gap:4}}>
                      {Array.from({length:14}).map((_,j)=>{
                        const d=new Date();d.setDate(d.getDate()-(13-j));const ds=d.toISOString().slice(0,10);const count=hist.find(h=>h.date===ds)?.count||0;
                        return(<div key={j} title={`${ds}: ${count}`} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",gap:3}}>
                          <div style={{width:"100%",height:26,borderRadius:6,background:count===0?t.muted:count===1?t.primary+"55":count<=3?t.primary+"99":t.primary,transition:`background .2s ${ease}`,boxShadow:count>0?`0 2px 8px ${t.primary}44`:"none"}}/>
                          <div style={{fontSize:8,color:t.textSub}}>{j%2===0?d.toLocaleDateString("es",{weekday:"short"}).slice(0,2):""}</div>
                        </div>);
                      })}
                    </div>
                  </div>}
                  {st.business_name&&<div style={{background:t.muted,borderRadius:14,padding:"14px 16px"}}>
                    <div style={{fontSize:10,color:t.textSub,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em",marginBottom:10}}>📊 Datos del Negocio</div>
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
                      {[["Períodos",st.periods_analyzed,t.text],["Último margen",fp(st.last_margen),st.last_margen>=15?t.green:st.last_margen>=10?t.gold:t.red],["Últ. ventas",fk(st.last_ventas),t.text],["Acumulado",fk(st.total_ventas_acum),t.gold]].map(([l,v,c])=>(
                        <div key={l}><div style={{fontSize:10,color:t.textSub,marginBottom:2}}>{l}</div><div style={{fontSize:15,fontWeight:700,color:c,fontFamily:"'Space Grotesk',sans-serif"}}>{v}</div></div>
                      ))}
                    </div>
                    {partners.length>0&&<div style={{fontSize:12,color:t.textSub,marginBottom:8}}>Socios: {partners.join(" & ")}</div>}
                    <div>
                      <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
                        <span style={{fontSize:11,color:t.textSub}}>Salud del negocio</span>
                        <span style={{fontSize:11,fontWeight:700,color:st.last_margen>=15?t.green:st.last_margen>=10?t.gold:t.red}}>{st.last_margen>=15?"Excelente ✅":st.last_margen>=10?"Buena 🟡":st.last_margen>0?"En riesgo ⚠️":"Sin datos"}</span>
                      </div>
                      <div style={{height:7,background:t.border,borderRadius:4}}>
                        <div style={{height:"100%",width:`${Math.min(100,st.last_margen*4)}%`,background:st.last_margen>=15?t.green:st.last_margen>=10?t.gold:t.red,borderRadius:4,transition:`width .6s ${ease}`,boxShadow:`0 0 10px ${st.last_margen>=15?t.green:st.last_margen>=10?t.gold:t.red}66`}}/>
                      </div>
                    </div>
                  </div>}
                </Card>
              );
            })}
          </>}
        </div>
      </div>
      {modal&&<Modal title={modal==="add"?"Nuevo Usuario":`Editar: ${modal.username}`} onClose={()=>setModal(null)}>
        {modal==="add"&&<Input label="Usuario" value={form.username} onChange={v=>setForm({...form,username:v})} placeholder="nombre_usuario"/>}
        <Input label={modal==="add"?"Contraseña":"Nueva contraseña (vacío = sin cambio)"} value={form.password} onChange={v=>setForm({...form,password:v})} type="text" placeholder="contraseña"/>
        <div style={{marginBottom:18}}>
          <label style={{display:"block",fontSize:11,fontWeight:700,color:t.textSub,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:10}}>Tipo de cuenta</label>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10}}>
            {[["user","👤 Usuario","Analytics"],["admin","👑 Administrador","Panel Control"]].map(([role,lbl,desc])=>(
              <div key={role} onClick={()=>setForm({...form,role})} style={{background:form.role===role?t.primaryDim:t.muted,border:`2px solid ${form.role===role?t.primary:t.border}`,borderRadius:14,padding:"12px 14px",cursor:"pointer",transition:`all .15s ${ease}`,boxShadow:form.role===role?`0 4px 16px ${t.primary}33`:"none"}}>
                <div style={{fontSize:14,fontWeight:700,color:form.role===role?t.primary:t.text}}>{lbl}</div>
                <div style={{fontSize:11,color:t.textSub,marginTop:3}}>{desc}</div>
              </div>
            ))}
          </div>
        </div>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",background:t.muted,borderRadius:14,padding:"14px 16px",marginBottom:18}}>
          <div><div style={{fontSize:14,fontWeight:600,color:t.text}}>Cuenta activa</div><div style={{fontSize:11,color:t.textSub}}>Inactivos no pueden ingresar</div></div>
          <div onClick={()=>setForm({...form,active:!form.active})} style={{width:50,height:28,borderRadius:14,background:form.active?t.green:t.textMuted,cursor:"pointer",position:"relative",transition:`background .2s ${ease}`}}>
            <div style={{position:"absolute",top:3,left:form.active?24:3,width:22,height:22,borderRadius:11,background:"white",transition:`left .2s ${ease}`,boxShadow:"0 2px 6px rgba(0,0,0,.25)"}}/>
          </div>
        </div>
        {formErr&&<div style={{background:t.redDim,border:`1px solid ${t.red}30`,borderRadius:12,padding:"11px 16px",fontSize:13,color:t.red,marginBottom:18}}>{formErr}</div>}
        <div style={{display:"flex",gap:10}}>
          <Btn variant="ghost" onClick={()=>setModal(null)} style={{flex:1}}>Cancelar</Btn>
          <Btn variant="primary" onClick={saveUser} disabled={saving} style={{flex:1}}>{saving?"Guardando…":modal==="add"?"Crear Usuario":"Guardar"}</Btn>
        </div>
      </Modal>}
    </div>
  );
}

/* ══ USER APP ══ */
function UserApp({user,onLogout,theme,toggleTheme}){
  const t=useT();
  const[state,setState]=useState(null),[tab,setTab]=useState("dashboard"),[sel,setSel]=useState(null);
  const handleLoad=useCallback(async st=>{
    setState(st);
    if(st?.data){const{periods,bizName,partner1,partner2}=st.data;const latest=[...periods].reverse()[0];
      try{await StatsAPI.updateExcel(user.username,{businessName:bizName,excelName:st.filename||"Excel",periodsAnalyzed:periods.length,lastMargen:latest?.margen||0,lastVentas:latest?.ventas||0,totalVentasAcum:periods.reduce((s,p)=>s+p.ventas,0),bestUtil:Math.max(...periods.map(p=>p.utilBruta)),partners:[partner1,partner2].filter(Boolean),firstPeriod:periods[0]?.name,lastPeriod:latest?.name});}catch{}}
  },[user.username]);
  const reset=()=>{setState(null);setTab("dashboard");setSel(null);};
  const changeTab=t2=>{setTab(t2);setSel(null);};
  const bizName=state?.data?.bizName||"";
  const renderContent=()=>{
    if(!state)return <UploadScreen onLoad={handleLoad}/>;
    if(state.loading)return <LoadingScreen progress={state.progress}/>;
    const{periods,bizName:biz,partner1,partner2}=state.data;
    return sel?(
      <PeriodDetail p={sel} onBack={()=>setSel(null)} p1={partner1} p2={partner2} allPeriods={periods}/>
    ):(
      <>
        {tab==="dashboard"&&<Dashboard periods={periods} bizName={biz} p1={partner1} p2={partner2} onPeriodClick={p=>{setSel(p);setTab("periodos");}}/>}
        {tab==="periodos"&&<Periodos periods={periods} onSelect={setSel}/>}
        {tab==="analisis"&&<Analisis periods={periods} p1={partner1} p2={partner2}/>}
        {tab==="inventario"&&<Inventario periods={periods}/>}
        {tab==="resumen"&&<Resumen periods={periods} p1={partner1} p2={partner2}/>}
      </>
    );
  };
  return(
    <div style={{background:t.bg,minHeight:"100vh",color:t.text,fontFamily:"'Inter',system-ui,sans-serif",position:"relative",paddingBottom:state?.data?76:0}}>
      <AnimBg/>
      <div style={{position:"relative",zIndex:1}}>
        <TopBar bizName={bizName} username={user.username} onReset={state?.data?reset:null} onLogout={onLogout} theme={theme} toggleTheme={toggleTheme}/>
        {renderContent()}
      </div>
      {state?.data&&<BottomNav tab={sel?"periodos":tab} setTab={changeTab}/>}
    </div>
  );
}

/* ══ ROOT ══ */
export default function App(){
  const[session,setSession]=useState(undefined);
  const[themeName,setThemeName]=useState(()=>localStorage.getItem("argall_theme")||"dark");
  const toggleTheme=()=>setThemeName(n=>{const next=n==="dark"?"light":"dark";localStorage.setItem("argall_theme",next);return next;});
  useEffect(()=>{Auth.me().then(u=>setSession(u||null));},[]);
  const theme=THEMES[themeName];
  const renderContent=()=>{
    if(session===undefined)return(
      <div style={{background:theme.bg,minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center"}}>
        <div style={{animation:"pulse 2s ease-in-out infinite",padding:18,borderRadius:26,background:theme.primaryDim,border:`1px solid ${theme.border}`}}>
          <ArgallLogo size={54}/>
        </div>
      </div>
    );
    if(!session)return <LoginScreen onLogin={setSession} theme={themeName} toggleTheme={toggleTheme}/>;
    if(session.role==="admin")return <AdminPanel currentUser={session} onLogout={()=>{Auth.logout();setSession(null);}} theme={themeName} toggleTheme={toggleTheme}/>;
    return <UserApp user={session} onLogout={()=>{Auth.logout();setSession(null);}} theme={themeName} toggleTheme={toggleTheme}/>;
  };
  return(
    <ThemeCtx.Provider value={theme}>
      <style>{GCSS}</style>
      {renderContent()}
    </ThemeCtx.Provider>
  );
}
