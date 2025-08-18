import React, { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";

// ================================================
// PWA UNIVERSAL – Autoevaluación de Riesgos (Duoc UC)
// Versión: 2.0 (genérica, configurable y exportable)
// - Catálogo de PELIGROS (solo fuentes/condiciones, no riesgos)
// - NPR = Severidad × Probabilidad × Exposición (1–5)
// - Rangos de nivel configurables (Bajo/Moderado/Alto/Crítico)
// - Sugerencias AIDEP + guía ACCEDER por peligro
// - Panel de Configuración (empresa, logo, peligros, rangos)
// - Historial con filtros y exportación CSV/XLSX/PDF
// - Validación: alerta si intentas meter RIESGOS en PELIGROS
// ================================================

// --- Utilidades ---------------------------------
function clsx(...cn) { return cn.filter(Boolean).join(" "); }
function today() { return new Date().toISOString().slice(0,10); }
const input = "w-full rounded-xl border border-slate-300 px-4 py-2 focus:outline-none focus:ring-2 focus:ring-slate-400";
const label = "text-sm font-medium text-slate-700";

// Palabras típicas de RIESGOS/daños (no deben estar en la lista de PELIGROS)
const RISK_KEYWORDS = [
  "accidente","lesión","lesiones","muerte","fatal","corte","cortes","amputación","fractura","golpe","golpes",
  "quemadura","quemaduras","intoxicación","asma","dermatitis","cáncer","sordera","hipoacusia","daño","contusión"
];

function seemsRisk(term){
  const t = term.toLowerCase();
  return RISK_KEYWORDS.some(k=> t.includes(k));
}

// Catálogo base de PELIGROS (solo fuentes/condiciones)
const PELIGROS_BASE = [
  "Partes móviles expuestas (sierras, correas, ejes)",
  "Energía eléctrica (baja/alta tensión)",
  "Trabajos en altura (bordes sin protección, andamios)",
  "Superficies resbaladizas/irregulares",
  "Manipulación manual de cargas",
  "Vehículos y tránsito interno",
  "Proyección de partículas",
  "Ruido ocupacional",
  "Vibraciones (mano‑brazo / cuerpo entero)",
  "Radiación no ionizante (UV, IR) / ionizante",
  "Temperaturas extremas (frío/calor)",
  "Sustancias químicas (gases, vapores, polvos, nieblas)",
  "Polvo de madera",
  "Agentes biológicos",
  "Espacios confinados",
  "Incendio / explosión",
  "Recipientes a presión / aire comprimido",
  "Iluminación inadecuada",
  "Ergonomía (posturas forzadas, movimientos repetitivos)",
  "Factores psicosociales organizacionales (demandas, control, apoyo)"
];

// Sugerencias por PELIGRO (AIDEP + ayuda ACCEDER)
const CONTROL_GUIDE = {
  "Partes móviles expuestas (sierras, correas, ejes)": {
    A: ["Rediseño para eliminar exposición"],
    I: ["Guardas fijas/móviles e interlocks", "Distanciamientos y barreras físicas"],
    D: ["Paro de emergencia, enclavamientos, sensores"],
    E: ["Procedimiento seguro y permisos de trabajo"],
    P: ["Capacitación específica y EPP (guantes según tarea, lentes)"]
  },
  "Energía eléctrica (baja/alta tensión)": {
    A: ["Sustitución por equipos de baja tensión cuando aplique"],
    I: ["Seccionamiento, barreras y señalización permanente"],
    D: ["Puesta a tierra, diferenciales, mantención preventiva"],
    E: ["Procedimientos y etiquetado LOTOTO"],
    P: ["Autorización de trabajo eléctrico, EPP dieléctrico"]
  },
  "Trabajos en altura (bordes sin protección, andamios)": {
    A: ["Diseño que elimine trabajo en altura (prefabricación)"],
    I: ["Barandas, líneas de vida, redes"],
    D: ["Plataformas certificadas, inspecciones"],
    E: ["Permiso de trabajo en altura"],
    P: ["Capacitación y arnés con certificación"]
  },
  "Superficies resbaladizas/irregulares": {
    A: [],
    I: ["Revestimientos antideslizantes, demarcación"],
    D: ["Drenajes, gestión de derrames"],
    E: ["Procedimientos de orden y limpieza (5S)"],
    P: ["Calzado de seguridad con suela antideslizante"]
  },
  "Manipulación manual de cargas": {
    A: ["Eliminar manipulación manual mediante ayudas mecánicas"],
    I: ["Elevadores, carros, rediseño de lay‑out"],
    D: ["Limitación de pesos y alturas de apilado"],
    E: ["Procedimientos de levantamiento seguro"],
    P: ["Ergonomía y pausas activas"]
  },
  "Vehículos y tránsito interno": {
    A: [],
    I: ["Segregación peaton‑vehículo, barreras"],
    D: ["Limitación de velocidad, mantenimiento flotilla"],
    E: ["Rutas y reglas de tránsito internas"],
    P: ["Licencias y capacitaciones"]
  },
  "Proyección de partículas": {
    A: [],
    I: ["Guardas transparentes, pantallas"],
    D: ["Colectores de polvo, extracción localizada"],
    E: ["Procedimientos de operación segura"],
    P: ["Protección ocular y facial"]
  },
  "Ruido ocupacional": {
    A: ["Sustitución por equipos menos ruidosos"],
    I: ["Encapsulamiento, cabinas, barreras acústicas"],
    D: ["Mantenimiento preventivo, aislamiento de fuentes"],
    E: ["Programa de conservación auditiva, dosimetrías"],
    P: ["EPP auditivo acorde a NRR/SNR"]
  },
  "Vibraciones (mano‑brazo / cuerpo entero)": {
    A: ["Sustitución de herramientas"],
    I: ["Empuñaduras antivibración, asientos suspendidos"],
    D: ["Mantenimiento y balanceo"],
    E: ["Rotación de tareas, pausas"],
    P: ["Guantes antivibración cuando corresponda"]
  },
  "Radiación no ionizante (UV, IR) / ionizante": {
    A: ["Eliminar exposición mediante diseño de proceso"],
    I: ["Barreras, blindajes, pantallas"],
    D: ["Señalización, dosimetría cuando aplique"],
    E: ["Procedimientos específicos"],
    P: ["EPP ocular/corporal adecuado"]
  },
  "Temperaturas extremas (frío/calor)": {
    A: [],
    I: ["Aislamientos, cortinas de aire"],
    D: ["Sombreaderos, climatización"],
    E: ["Plan de hidratación/abrigo"],
    P: ["Ropa de abrigo o térmica"]
  },
  "Sustancias químicas (gases, vapores, polvos, nieblas)": {
    A: ["Sustitución por sustancias menos peligrosas"],
    I: ["Encerramiento, ventilación/LEL control"],
    D: ["Extracción localizada, monitoreo ambiental"],
    E: ["Hojas de datos de seguridad, procedimientos"],
    P: ["Respiradores/filtros adecuados, guantes, protección ocular"]
  },
  "Polvo de madera": {
    A: ["Sustitución de procesos generadores cuando sea viable"],
    I: ["Encapsulado de fuentes, cabinas"],
    D: ["Extracción localizada, limpieza con aspiración"],
    E: ["Procedimientos y housekeeping"],
    P: ["Respirador contra partículas, protección ocular"]
  },
  "Agentes biológicos": {
    A: ["Cambio de procesos para eliminar exposición"],
    I: ["Barreras físicas, cabinas bioseguridad"],
    D: ["Desinfección, ventilación"],
    E: ["Protocolos de bioseguridad"],
    P: ["Guantes, mascarillas, protección ocular"]
  },
  "Espacios confinados": {
    A: ["Evitar ingreso mediante rediseño"],
    I: ["Aislamiento de energías, ventilación forzada"],
    D: ["Monitoreo de atmósfera, plan de rescate"],
    E: ["Permiso de trabajo, checklist previo"],
    P: ["Capacitación específica, arnés y trípode si aplica"]
  },
  "Incendio / explosión": {
    A: ["Eliminar fuentes de ignición y mezclas"],
    I: ["Sectores clasificados, barreras corta‑fuego"],
    D: ["Detección y extinción automática"],
    E: ["Plan de emergencias y simulacros"],
    P: ["Extintores adecuados, formación"]
  },
  "Recipientes a presión / aire comprimido": {
    A: [],
    I: ["Válvulas de seguridad, protecciones"],
    D: ["Inspecciones y certificaciones"],
    E: ["Procedimientos de uso y mantención"],
    P: ["Capacitación y señalización"]
  },
  "Iluminación inadecuada": {
    A: [],
    I: ["Diseño de luminarias y contrastes"],
    D: ["Mediciones de iluminancia"],
    E: ["Mantenimiento y limpieza de luminarias"],
    P: ["Capacitación en fatiga visual y pausas"]
  },
  "Ergonomía (posturas forzadas, movimientos repetitivos)": {
    A: ["Rediseño del puesto y herramientas"],
    I: ["Ajustes de altura, ayudas mecánicas"],
    D: ["Rotación de tareas"],
    E: ["Procedimientos de ergonomía"],
    P: ["Pausas activas y formación"]
  },
  "Factores psicosociales organizacionales (demandas, control, apoyo)": {
    A: ["Rediseño organizacional de cargas"],
    I: ["Claridad de roles, apoyo de jefaturas"],
    D: ["Gestión de turnos y descansos"],
    E: ["Protocolos de reporte y seguimiento"],
    P: ["Capacitación y canales de apoyo"]
  }
};

// Rangos por defecto
const DEFAULT_RANGES = [
  { name: "Bajo", from: 1, to: 20, color: "bg-green-100 text-green-800 border-green-300" },
  { name: "Moderado", from: 21, to: 50, color: "bg-yellow-100 text-yellow-800 border-yellow-300" },
  { name: "Alto", from: 51, to: 100, color: "bg-orange-100 text-orange-800 border-orange-300" },
  { name: "Crítico", from: 101, to: 125, color: "bg-red-100 text-red-800 border-red-300" },
];

function levelFor(npr, ranges){
  return ranges.find(r=> npr>=r.from && npr<=r.to) || ranges[ranges.length-1];
}

export default function App(){
  // CONFIG
  const [configOpen, setConfigOpen] = useState(false);
  const [empresa, setEmpresa] = useState( localStorage.getItem("cfg_empresa") || "" );
  const [logo, setLogo] = useState( localStorage.getItem("cfg_logo") || "" );
  const [peligros, setPeligros] = useState(()=>{
    const saved = localStorage.getItem("cfg_peligros");
    return saved ? JSON.parse(saved) : PELIGROS_BASE;
  });
  const [ranges, setRanges] = useState(()=>{
    const saved = localStorage.getItem("cfg_ranges");
    return saved ? JSON.parse(saved) : DEFAULT_RANGES;
  });

  useEffect(()=> localStorage.setItem("cfg_empresa", empresa), [empresa]);
  useEffect(()=> localStorage.setItem("cfg_logo", logo), [logo]);
  useEffect(()=> localStorage.setItem("cfg_peligros", JSON.stringify(peligros)), [peligros]);
  useEffect(()=> localStorage.setItem("cfg_ranges", JSON.stringify(ranges)), [ranges]);

  // FORM
  const [form, setForm] = useState({
    fecha: today(),
    area: "",
    tarea: "",
    peligro: PELIGROS_BASE[0],
    severidad: 1,
    probabilidad: 1,
    exposicion: 1,
    controles: {guardas:false, lockout:false, orden:false, ventilacion:false, capacitacion:false, epp:false},
    observaciones: "",
  });
  const npr = useMemo(()=> form.severidad * form.probabilidad * form.exposicion, [form]);
  const nivel = useMemo(()=> levelFor(npr, ranges), [npr, ranges]);

  // DATA
  const [items, setItems] = useState(()=>{
    const saved = localStorage.getItem("evaluaciones_prl_v2");
    return saved ? JSON.parse(saved) : [];
  });
  useEffect(()=> localStorage.setItem("evaluaciones_prl_v2", JSON.stringify(items)), [items]);

  function update(k,v){ setForm(s=> ({...s, [k]: v})); }
  function updateNum(k,v){ update(k, Math.max(1, Math.min(5, Number(v||1)))); }

  function addItem(){
    if(!form.tarea){ alert("Indica la tarea/actividad."); return; }
    const nuevo = { ...form, id: crypto.randomUUID(), npr, nivel: nivel.name, empresa };
    setItems(prev=> [nuevo, ...prev]);
    setForm(s=> ({...s, tarea:"", severidad:1, probabilidad:1, exposicion:1, observaciones:""}));
  }
  function removeItem(id){ setItems(prev=> prev.filter(x=> x.id!==id)); }

  // FILTROS
  const [filtroTexto, setFiltroTexto] = useState("");
  const [filtroNivel, setFiltroNivel] = useState("");
  const filtered = useMemo(()=> items.filter(it=>{
    const t = (it.peligro+" "+it.tarea+" "+it.area).toLowerCase();
    const okTxt = t.includes(filtroTexto.toLowerCase());
    const okLvl = !filtroNivel || it.nivel===filtroNivel;
    return okTxt && okLvl;
  }), [items, filtroTexto, filtroNivel]);

  // SUGERENCIAS AIDEP + ACCEDER
  const sugerencias = useMemo(()=>{
    const g = CONTROL_GUIDE[form.peligro] || {};
    const out = [];
    if(npr >= 51) out.push(...(g.A||[])); // Alto/Crítico → partir por A (Eliminar)
    if(npr >= 21) out.push(...(g.I||[]));
    if(npr >= 21) out.push(...(g.D||[]));
    out.push(...(g.E||[]));
    out.push(...(g.P||[]));
    // ACCEDER (guía de proceso)
    out.push("ACCEDER: Analizar proceso y caracterizar peligros");
    out.push("ACCEDER: Calificar el nivel de riesgo y establecer controles");
    out.push("ACCEDER: Difundir y ejecutar, evaluar eficacia y retroalimentar");
    // Controles marcados
    if(form.controles.guardas) out.push("Verificar integridad/ensayo de guardas y enclavamientos");
    if(form.controles.lockout) out.push("Aplicar LOTOTO antes de intervenir");
    if(form.controles.orden) out.push("5S sostenidas en el puesto de trabajo");
    if(form.controles.ventilacion) out.push("Medición de caudal y mantención de extracción");
    if(form.controles.capacitacion) out.push("Evaluar competencias post‑capacitación");
    if(form.controles.epp) out.push("Revisión de certificación y ajuste de EPP");
    return Array.from(new Set(out));
  },[form.peligro, npr, form.controles]);

  // EXPORTACIONES --------------------------------
  function exportCSV(){
    const headers = ["Fecha","Empresa","Área","Tarea","Peligro","S","P","E","NPR","Nivel","Observaciones"]; 
    const rows = filtered.map(it=> [it.fecha,it.empresa||"",it.area,it.tarea,it.peligro,it.severidad,it.probabilidad,it.exposicion,it.npr,it.nivel,(it.observaciones||"").replace(/\n/g," ")]);
    const csv = [headers.join(","), ...rows.map(r=> r.map(v=>`"${String(v).replace(/"/g,'""')}"`).join(","))].join("\n");
    const blob = new Blob([csv], {type:"text/csv;charset=utf-8;"});
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Evaluaciones_${today()}.csv`;
    a.click();
  }

  function exportXLSX(){
    const wsData = [["Fecha","Empresa","Área","Tarea","Peligro","Severidad","Probabilidad","Exposición","NPR","Nivel","Observaciones"],
      ...filtered.map(it=> [it.fecha,it.empresa||"",it.area,it.tarea,it.peligro,it.severidad,it.probabilidad,it.exposicion,it.npr,it.nivel,it.observaciones||""])
    ];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Evaluaciones");
    XLSX.writeFile(wb, `Evaluaciones_${today()}.xlsx`);
  }

  function exportPDF(){
    const doc = new jsPDF({unit:'pt', format:'a4'});
    let y = 40;
    if(logo){
      try{ doc.addImage(logo, 'PNG', 40, y, 60, 60); }catch(e){}
    }
    doc.setFontSize(14); doc.text(`Reporte de Evaluaciones de Riesgo`, 120, y+20);
    doc.setFontSize(10); doc.text(`Empresa: ${empresa || '—'}`, 120, y+40);
    doc.text(`Fecha: ${today()}`, 120, y+55);
    y = 120;

    const headers = ["Fecha","Área","Tarea","Peligro","S","P","E","NPR","Nivel"];
    const colW = [60,60,100,150,20,20,20,30,50];

    // Header
    doc.setFontSize(9);
    let x = 40; headers.forEach((h,i)=>{ doc.text(h, x, y); x += colW[i]; });
    y += 10; doc.line(40, y, 555, y); y += 8;

    filtered.forEach((it)=>{
      x = 40;
      const row = [it.fecha, it.area, it.tarea, it.peligro, String(it.severidad), String(it.probabilidad), String(it.exposicion), String(it.npr), it.nivel];
      const h = 12;
      row.forEach((cell,i)=>{ doc.text(String(cell).slice(0,40), x, y); x+=colW[i]; });
      y += h;
      if(y > 760){ doc.addPage(); y = 40; }
    });

    doc.save(`Reporte_${today()}.pdf`);
  }

  // HANDLERS CONFIG -------------------------------
  function addPeligro(term){
    const t = term.trim();
    if(!t) return;
    if(seemsRisk(t)) { alert("⚠️ Ese texto parece un RIESGO/daño. Agrega solo PELIGROS (fuentes/condiciones). Ej.: 'Partes móviles expuestas'."); return; }
    if(peligros.includes(t)) return;
    setPeligros(p=> [...p, t]);
  }
  function removePeligro(t){ setPeligros(p=> p.filter(x=> x!==t)); }

  // UI --------------------------------------------
  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <header className="sticky top-0 z-10 backdrop-blur bg-white/70 border-b">
        <div className="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            {logo && <img src={logo} alt="logo" className="w-8 h-8 rounded" />}
            <h1 className="text-lg font-bold">Autoevaluación de Riesgos – Universal (v2)</h1>
            <span className="text-xs text-slate-500">NPR=S×P×E • AIDEP/ACCEDER</span>
          </div>
          <div className="flex items-center gap-2 text-sm">
            <button onClick={()=> setConfigOpen(v=>!v)} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">Configuración</button>
            <button onClick={exportCSV} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">CSV</button>
            <button onClick={exportXLSX} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">XLSX</button>
            <button onClick={exportPDF} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">PDF</button>
          </div>
        </div>
      </header>

      {/* PANEL DE CONFIGURACIÓN */}
      {configOpen && (
        <section className="border-b bg-white">
          <div className="max-w-6xl mx-auto p-4 grid gap-6 md:grid-cols-3">
            <div className="md:col-span-1">
              <h2 className="font-semibold">Empresa y reporte</h2>
              <div className="mt-3">
                <label className={label}>Nombre de la empresa (para reportes)</label>
                <input className={input} value={empresa} onChange={e=> setEmpresa(e.target.value)} placeholder="Opcional" />
              </div>
              <div className="mt-3">
                <label className={label}>Logo (PNG/JPG)</label>
                <input className={input} type="file" accept="image/*" onChange={async (e)=>{
                  const file = e.target.files?.[0];
                  if(!file) return;
                  const reader = new FileReader();
                  reader.onload = ()=> setLogo(reader.result);
                  reader.readAsDataURL(file);
                }} />
                {logo && (
                  <div className="mt-2 flex items-center gap-2">
                    <img src={logo} className="h-10" />
                    <button onClick={()=> setLogo("")} className="text-xs text-slate-500 hover:underline">Quitar logo</button>
                  </div>
                )}
              </div>
            </div>

            <div className="md:col-span-1">
              <h2 className="font-semibold">Rangos de nivel (NPR)</h2>
              <div className="mt-2 grid grid-cols-2 gap-3 text-sm">
                {ranges.map((r,idx)=> (
                  <div key={idx} className="border rounded-xl p-3">
                    <div className="font-medium">{r.name}</div>
                    <div className="grid grid-cols-2 gap-2 mt-1">
                      <div>
                        <label className={label}>Desde</label>
                        <input className={input} type="number" value={r.from} onChange={e=> setRanges(arr=> arr.map((x,i)=> i===idx? {...x, from:Number(e.target.value)}:x))} />
                      </div>
                      <div>
                        <label className={label}>Hasta</label>
                        <input className={input} type="number" value={r.to} onChange={e=> setRanges(arr=> arr.map((x,i)=> i===idx? {...x, to:Number(e.target.value)}:x))} />
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            <div className="md:col-span-1">
              <h2 className="font-semibold">Catálogo de PELIGROS</h2>
              <div className="text-xs text-slate-600 mt-1">⚠️ Solo **peligros** (fuentes/condiciones). No pongas riesgos/daños (cortes, lesiones, etc.).</div>
              <AddHazard onAdd={addPeligro} />
              <div className="max-h-52 overflow-auto mt-2 space-y-1 pr-1">
                {peligros.map(p=> (
                  <div key={p} className="flex items-center justify-between text-sm border rounded-lg px-2 py-1.5 bg-slate-50">
                    <div>
                      <div>{p}</div>
                      {seemsRisk(p) && <div className="text-xs text-red-600">Parece RIESGO/daño. Corrige el texto.</div>}
                    </div>
                    <button onClick={()=> removePeligro(p)} className="text-xs text-slate-500 hover:underline">Quitar</button>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </section>
      )}

      {/* MAIN */}
      <main className="max-w-6xl mx-auto p-4 grid gap-6 lg:grid-cols-3">
        {/* Formulario */}
        <section className="lg:col-span-2 bg-white rounded-2xl shadow p-4 md:p-6 border">
          <h2 className="text-lg font-semibold mb-4">Nueva evaluación</h2>
          <div className="grid gap-4 md:grid-cols-2">
            <div>
              <label className={label}>Fecha</label>
              <input className={input} type="date" value={form.fecha} onChange={e=>update("fecha", e.target.value)} />
            </div>
            <div>
              <label className={label}>Área / Sección</label>
              <input className={input} placeholder="Ej.: Cepillado" value={form.area} onChange={e=>update("area", e.target.value)} />
            </div>
            <div>
              <label className={label}>Tarea / Actividad</label>
              <input className={input} placeholder="Ej.: Alimentar cepillo" value={form.tarea} onChange={e=>update("tarea", e.target.value)} />
            </div>
            <div>
              <label className={label}>Peligro</label>
              <select className={input} value={form.peligro} onChange={e=>update("peligro", e.target.value)}>
                {peligros.map(p=> <option key={p}>{p}</option>)}
              </select>
              {seemsRisk(form.peligro) && <div className="text-xs text-red-600 mt-1">⚠️ Ese texto parece RIESGO; debes seleccionar un **peligro**.</div>}
            </div>
            <div className="grid grid-cols-3 gap-3">
              <div>
                <label className={label}>Severidad (1–5)</label>
                <input className={input} type="number" min={1} max={5} value={form.severidad} onChange={e=>updateNum("severidad", e.target.value)} />
              </div>
              <div>
                <label className={label}>Probabilidad (1–5)</label>
                <input className={input} type="number" min={1} max={5} value={form.probabilidad} onChange={e=>updateNum("probabilidad", e.target.value)} />
              </div>
              <div>
                <label className={label}>Exposición (1–5)</label>
                <input className={input} type="number" min={1} max={5} value={form.exposicion} onChange={e=>updateNum("exposicion", e.target.value)} />
              </div>
            </div>
            <div className="md:col-span-2">
              <label className={label}>Controles existentes</label>
              <div className="grid grid-cols-2 md:grid-cols-3 gap-2 mt-1 text-sm">
                {Object.entries({guardas:"Guardas/Protecciones", lockout:"Bloqueo/LOTOTO", orden:"Orden y limpieza (5S)", ventilacion:"Ventilación/Extracción", capacitacion:"Capacitación", epp:"EPP"}).map(([k,label])=> (
                  <label key={k} className="flex items-center gap-2">
                    <input type="checkbox" checked={form.controles[k]} onChange={e=> setForm(s=> ({...s, controles:{...s.controles, [k]: e.target.checked}}))} />
                    {label}
                  </label>
                ))}
              </div>
            </div>
            <div className="md:col-span-2">
              <label className={label}>Observaciones</label>
              <textarea className={clsx(input, "min-h-[80px]")} placeholder="Hallazgos, evidencias, etc." value={form.observaciones} onChange={e=>update("observaciones", e.target.value)} />
            </div>
          </div>

          <div className="mt-5 flex items-center justify-between flex-wrap gap-2">
            <div className={clsx("inline-flex items-center gap-2 rounded-2xl border px-3 py-1.5", nivel.color)}>
              <span className="text-sm font-semibold">Nivel: {nivel.name}</span>
              <span className="text-xs opacity-80">NPR: {npr}</span>
            </div>
            <button onClick={addItem} className="rounded-2xl bg-slate-900 text-white px-4 py-2 shadow hover:bg-slate-800">Guardar evaluación</button>
          </div>

          <div className="mt-6">
            <h3 className="font-semibold mb-2">Sugerencias AIDEP + ACCEDER</h3>
            <ul className="list-disc ml-5 text-sm space-y-1">
              {sugerencias.map((s,i)=> <li key={i}>{s}</li>)}
            </ul>
          </div>
        </section>

        {/* Listado */}
        <section className="bg-white rounded-2xl shadow p-4 md:p-6 border">
          <h2 className="text-lg font-semibold mb-4">Historial</h2>

          <div className="flex items-center gap-2 mb-3 text-sm">
            <input className={clsx(input, "!py-1.5")} placeholder="Buscar por área/tarea/peligro" value={filtroTexto} onChange={e=> setFiltroTexto(e.target.value)} />
            <select className={clsx(input, "!py-1.5 max-w-[180px]")} value={filtroNivel} onChange={e=> setFiltroNivel(e.target.value)}>
              <option value="">Todos los niveles</option>
              {ranges.map(r=> <option key={r.name} value={r.name}>{r.name}</option>)}
            </select>
            <button onClick={()=>{ if(confirm('¿Borrar todo el historial filtrado?')) setItems(prev=> prev.filter(x=> !filtered.includes(x))); }} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">Borrar filtrados</button>
          </div>

          <div className="space-y-3 max-h-[70vh] overflow-auto pr-1">
            {filtered.map(it=> (
              <article key={it.id} className="border rounded-xl p-3 hover:shadow-sm">
                <div className="flex items-center justify-between">
                  <div className="font-medium">{it.peligro} • {it.tarea || 'Sin tarea'}</div>
                  <button onClick={()=>removeItem(it.id)} className="text-xs text-slate-500 hover:underline">Eliminar</button>
                </div>
                <div className="text-xs text-slate-600">{it.fecha} – {it.empresa || '—'} / {it.area || '—'}</div>
                <div className="mt-1 text-xs">S:{it.severidad} P:{it.probabilidad} E:{it.exposicion} → <span className="font-semibold">NPR {it.npr}</span> ({it.nivel})</div>
                {it.observaciones && <div className="mt-1 text-sm">📝 {it.observaciones}</div>}
              </article>
            ))}
            {filtered.length===0 && <p className="text-sm text-slate-500">No hay evaluaciones para el filtro actual.</p>}
          </div>
        </section>
      </main>

      <footer className="max-w-6xl mx-auto px-4 pb-8 text-xs text-slate-500">
        <div className="mt-4">Prototipo académico. Ajusta a tu metodología institucional (AIDEP/ACCEDER) y normativa chilena (p. ej., DS 594, Ley 16.744). Este catálogo mantiene **Peligros** separados de **Riesgos** (resultados/daños). La app te avisará si detecta palabras típicas de riesgos en el catálogo de peligros.</div>
      </footer>
    </div>
  );
}

function AddHazard({onAdd}){
  const [val, setVal] = useState("");
  return (
    <div className="mt-2 flex items-center gap-2">
      <input className={input} placeholder="Agregar PELIGRO (ej.: Partes móviles expuestas)" value={val} onChange={e=> setVal(e.target.value)} />
      <button onClick={()=> { onAdd(val); setVal(""); }} className="rounded-xl border px-3 py-1.5 bg-white hover:bg-slate-50">Agregar</button>
    </div>
  );
}
