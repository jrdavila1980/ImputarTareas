import { useState, useEffect, useMemo } from "react";
import {
  RAMAS, EMPRESAS_INIT, DEPT_TASKS, DEPTS, INITIAL_USERS, ROLE_LABELS, ROLE_COLORS, STATUS_COLORS,
  TODAY, WEEK_AGO, QUICK_MINS, PROYECTOS_INIT, ALL_STATUSES,
  secToHMS, hToSec, secToH, fmtH, weekStart,
  buildInitialProyectos, buildEmpresasMeta, buildEquitativePcts,
  sload, ssave, getRamasForUser, getEmpresasForUser, getSubordinateIds, getResponsableName,
  type AppUser, type Proyecto, type TimeEntry, type RecentEntry,
} from "@/lib/tempo-data";
import BulkUserImport from "@/components/BulkUserImport";
import * as XLSX from "xlsx";

function exportReportToExcel(
  filtered: TimeEntry[],
  chartData: { label: string; value: number }[],
  tabLabel: string,
  tabKey: string,
  dateFrom: string,
  dateTo: string
) {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Summary by current grouping
  const summaryRows = chartData.map(d => ({ [tabLabel]: d.label, "Horas": Math.round(d.value * 100) / 100, "Tiempo": fmtH(d.value) }));
  const ws1 = XLSX.utils.json_to_sheet(summaryRows);
  XLSX.utils.book_append_sheet(wb, ws1, `Resumen por ${tabLabel}`);

  // Sheet 2: Detailed entries
  const detailRows = filtered.map(e => ({
    Fecha: e.date,
    Empleado: e.userName,
    Departamento: e.dept,
    Rama: e.rama,
    Empresa: e.empresa,
    Proyecto: typeof e.proyecto === "object" ? e.proyecto.name : e.proyecto || "—",
    Tarea: e.task,
    Horas: Math.round(e.hours * 100) / 100,
    Notas: e.notes || "",
  }));
  const ws2 = XLSX.utils.json_to_sheet(detailRows);
  XLSX.utils.book_append_sheet(wb, ws2, "Detalle");

  XLSX.writeFile(wb, `Informe_${tabLabel}_${dateFrom}_${dateTo}.xlsx`);
}

// ── Small UI pieces ──

function Chip({ label, color }: { label: string; color?: string }) {
  return <span className={`text-xs font-medium px-2 py-0.5 rounded-full ${color || "bg-muted text-muted-foreground"}`}>{label}</span>;
}

function BackBtn({ label, onClick }: { label: string; onClick: () => void }) {
  return <button onClick={onClick} className="text-xs text-primary mb-1 flex items-center gap-1">← {label || "Atrás"}</button>;
}

function NavBtn({ icon, label, active, onClick }: { icon: string; label: string; active: boolean; onClick: () => void }) {
  return (
    <button onClick={onClick} className={`flex flex-col items-center gap-0.5 px-3 py-1 rounded-xl transition ${active ? "text-primary" : "text-muted-foreground hover:text-foreground"}`}>
      <span className="text-lg">{icon}</span><span className="text-xs font-medium">{label}</span>
    </button>
  );
}

function Steps({ current, steps }: { current: number; steps: string[] }) {
  return (
    <div className="flex items-center px-4 py-3 bg-card border-b gap-1">
      {steps.map((s, i) => (
        <div key={i} className="flex items-center gap-1 flex-1">
          <div className={`w-6 h-6 rounded-full flex items-center justify-center text-xs font-bold flex-shrink-0 ${i < current ? "bg-primary text-primary-foreground" : i === current ? "bg-primary text-primary-foreground ring-4 ring-primary/20" : "bg-muted text-muted-foreground"}`}>{i < current ? "✓" : i + 1}</div>
          <span className={`text-xs font-medium hidden sm:block truncate ${i === current ? "text-primary" : i < current ? "text-primary/60" : "text-muted-foreground/40"}`}>{s}</span>
          {i < steps.length - 1 && <div className={`flex-1 h-0.5 ml-1 ${i < current ? "bg-primary/40" : "bg-muted"}`} />}
        </div>
      ))}
    </div>
  );
}

function EntryCard({ e, showUser, canDelete, onDelete }: { e: TimeEntry; showUser: boolean; canDelete: boolean; onDelete: (id: number) => void }) {
  const pName = e.proyecto && typeof e.proyecto === "object" ? e.proyecto.name : (String(e.proyecto) || "—");
  return (
    <div className={`flex items-start justify-between p-3 rounded-xl ${e.bulk ? "bg-[hsl(var(--tempo-bulk-bg))] border border-[hsl(var(--tempo-bulk-border))]" : "bg-muted/50"}`}>
      <div className="min-w-0">
        <div className="flex items-center gap-1.5 flex-wrap">
          <p className="text-sm font-medium text-foreground">{e.task || "—"}</p>
          {e.bulk && <span className="text-xs bg-success/10 text-success px-1.5 py-0.5 rounded-full font-medium">masiva</span>}
        </div>
        <p className="text-xs text-muted-foreground truncate">{pName} · {e.empresa || "—"}</p>
        {e.bulk && <p className="text-xs text-success">{fmtH(e.bulkTotal || 0)} ÷ {e.bulkCount} proy. = {secToHMS(Math.round(hToSec(e.hours)))} c/u</p>}
        <p className="text-xs text-muted-foreground/60 truncate">{e.rama || ""}{showUser ? ` · ${e.userName || ""}` : ""}{showUser && e.date ? ` · ${e.date}` : ""}</p>
        {e.notes && <p className="text-xs text-muted-foreground/60 truncate">{e.notes}</p>}
      </div>
      <div className="flex items-center gap-2 ml-2 flex-shrink-0">
        <span className="text-sm font-bold tabular-nums text-foreground">{fmtH(e.hours || 0)}</span>
        {canDelete && <button onClick={() => onDelete(e.id)} className="text-muted-foreground/30 hover:text-destructive text-xl leading-none">×</button>}
      </div>
    </div>
  );
}

function BarChart({ data, colorClass }: { data: { label: string; value: number }[]; colorClass?: string }) {
  const max = Math.max(...data.map(d => d.value), 0.01);
  return (
    <div className="space-y-2">
      {data.slice(0, 10).map((d, i) => (
        <div key={i} className="flex items-center gap-2">
          <span className="text-xs text-muted-foreground w-28 truncate flex-shrink-0">{d.label}</span>
          <div className="flex-1 h-5 bg-muted rounded-full overflow-hidden"><div className={`h-full ${colorClass || "bg-primary"} rounded-full`} style={{ width: `${d.value / max * 100}%` }} /></div>
          <span className="text-xs font-bold tabular-nums text-foreground w-14 text-right flex-shrink-0">{fmtH(d.value)}</span>
        </div>
      ))}
    </div>
  );
}

// ── Login ──

function LoginScreen({ users, onLogin }: { users: AppUser[]; onLogin: (u: AppUser) => void }) {
  const [code, setCode] = useState("");
  const [pass, setPass] = useState("");
  const [err, setErr] = useState("");
  function handle() {
    const u = users.find(x => x.code === code.trim() && x.password === pass);
    if (u) { setErr(""); onLogin(u); } else setErr("Código o contraseña incorrectos");
  }
  return (
    <div className="min-h-screen bg-gradient-to-br from-primary to-primary/80 flex flex-col items-center justify-center p-6">
      <div className="w-full max-w-sm">
        <div className="text-center mb-8">
          <div className="w-16 h-16 bg-card rounded-2xl flex items-center justify-center mx-auto mb-4 shadow-lg"><span className="text-3xl">⏱</span></div>
          <h1 className="text-2xl font-bold text-primary-foreground">Tempo</h1>
          <p className="text-primary-foreground/60 text-sm mt-1">Imputación de horas del grupo</p>
        </div>
        <div className="bg-card rounded-2xl p-6 shadow-xl space-y-4">
          <div><label className="text-xs font-semibold text-muted-foreground uppercase">Código</label><input value={code} onChange={e => setCode(e.target.value)} placeholder="EMP001" className="w-full mt-1 border rounded-lg px-4 py-3 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" onKeyDown={e => e.key === "Enter" && handle()} /></div>
          <div><label className="text-xs font-semibold text-muted-foreground uppercase">Contraseña</label><input type="password" value={pass} onChange={e => setPass(e.target.value)} placeholder="••••" className="w-full mt-1 border rounded-lg px-4 py-3 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" onKeyDown={e => e.key === "Enter" && handle()} /></div>
          {err && <p className="text-xs text-destructive text-center">{err}</p>}
          <button onClick={handle} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">Entrar</button>
          <div className="border-t pt-3">
            <p className="text-xs text-muted-foreground text-center mb-2">Usuarios de demo</p>
            <div className="grid grid-cols-2 gap-1.5">
              {users.map(u => (
                <button key={u.id} onClick={() => onLogin(u)} className="text-left px-3 py-2 rounded-lg bg-muted/50 hover:bg-primary/5 transition">
                  <p className="text-xs font-medium text-foreground truncate">{u.name}</p>
                  <p className="text-xs text-muted-foreground">{u.code} · <Chip label={ROLE_LABELS[u.role]} color={ROLE_COLORS[u.role]} /></p>
                </button>
              ))}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ── TimePicker ──

function TimePicker({ value, onChange }: { value: number; onChange: (v: number) => void }) {
  const [mode, setMode] = useState("quick");
  const [manH, setManH] = useState("0");
  const [manM, setManM] = useState("0");
  const [manS, setManS] = useState("0");
  const selMin = Math.round(hToSec(value || 0) / 60);

  function applyManual() {
    const sec = (parseInt(manH || "0") * 3600) + (parseInt(manM || "0") * 60) + parseInt(manS || "0");
    if (sec > 0) onChange(secToH(sec));
  }

  return (
    <div className="bg-card rounded-xl border p-4 space-y-3">
      <div className="flex items-center justify-between">
        <p className="text-xs font-semibold text-muted-foreground uppercase">Tiempo dedicado</p>
        <div className="flex gap-1">
          <button onClick={() => setMode("quick")} className={`px-3 py-1 rounded-md text-xs font-medium transition ${mode === "quick" ? "bg-foreground text-background" : "bg-muted text-muted-foreground"}`}>Rápido</button>
          <button onClick={() => setMode("manual")} className={`px-3 py-1 rounded-md text-xs font-medium transition ${mode === "manual" ? "bg-foreground text-background" : "bg-muted text-muted-foreground"}`}>Manual</button>
        </div>
      </div>
      {mode === "quick" && (
        <div className="grid grid-cols-5 gap-1.5">
          {QUICK_MINS.map(m => (
            <button key={m} onClick={() => onChange(secToH(m * 60))} className={`py-2.5 rounded-lg border text-xs font-bold transition ${selMin === m ? "bg-primary text-primary-foreground border-primary" : "bg-background text-foreground border-border hover:border-primary/40"}`}>{m}m</button>
          ))}
        </div>
      )}
      {mode === "manual" && (
        <div className="space-y-2">
          <div className="flex items-center gap-2">
            {[["Horas", manH, setManH, "23"], ["Minutos", manM, setManM, "59"], ["Segundos", manS, setManS, "59"]].map(([label, val, setter, max], idx) => (
              <div key={label as string} className="flex-1 text-center">
                {idx > 0 && <span className="text-muted-foreground text-xl">:</span>}
                <label className="text-xs text-muted-foreground">{label as string}</label>
                <input type="number" min="0" max={max as string} value={val as string} onChange={e => (setter as (v: string) => void)(e.target.value)} className="w-full mt-1 border rounded-lg px-3 py-2 text-center text-sm font-bold bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
              </div>
            ))}
          </div>
          <button onClick={applyManual} className="w-full bg-foreground text-background rounded-lg py-2 text-sm font-bold hover:opacity-90 transition">Aplicar</button>
        </div>
      )}
      <p className="text-center text-3xl font-bold tabular-nums text-primary">{value > 0 ? fmtH(value) : "—"}</p>
    </div>
  );
}

// ── EmpresaList ──

function EmpresaList({ empresas, proyectos, empresasMeta, onSelect, onSelectBulk, canBulk }: {
  empresas: string[]; proyectos: Record<string, Proyecto[]>; empresasMeta: Record<string, { active: boolean }>;
  onSelect: (e: string) => void; onSelectBulk: (e: string) => void; canBulk: boolean;
}) {
  const [q, setQ] = useState("");
  const filtered = q ? empresas.filter(e => e.toLowerCase().includes(q.toLowerCase())) : empresas;
  return (
    <div className="space-y-3">
      <div className="relative">
        <input value={q} onChange={e => setQ(e.target.value)} placeholder="🔍 Buscar empresa..." className="w-full border rounded-lg px-4 py-3 text-sm bg-card focus:outline-none focus:ring-2 focus:ring-primary" />
        {q && <button onClick={() => setQ("")} className="absolute right-3 top-3 text-muted-foreground/40 hover:text-foreground text-lg leading-none">×</button>}
      </div>
      <div className="space-y-2 max-h-72 overflow-y-auto">
        {filtered.length === 0 && <p className="text-sm text-muted-foreground text-center py-4">Sin resultados</p>}
        {filtered.map((e, i) => {
          const meta = empresasMeta[e] || { active: true };
          const ap = (proyectos[e] || []).filter(p => p.active !== false).length;
          return (
            <div key={i} className="flex items-center gap-2">
              <button onClick={() => onSelect(e)} disabled={!meta.active} className={`flex-1 text-left px-4 py-3 rounded-lg border transition ${meta.active ? "bg-card hover:border-primary/40 hover:bg-primary/5" : "bg-muted/50 opacity-50 cursor-not-allowed"}`}>
                <div className="flex items-center justify-between">
                  <span className={`text-sm font-medium ${meta.active ? "text-foreground" : "text-muted-foreground"}`}>{e}</span>
                  <div className="flex items-center gap-2">
                    {!meta.active && <span className="text-xs bg-destructive/10 text-destructive px-1.5 py-0.5 rounded-full">inactiva</span>}
                    <span className="text-xs text-muted-foreground">{ap} proy.</span>
                  </div>
                </div>
              </button>
              {canBulk && meta.active && <button onClick={() => onSelectBulk(e)} className="flex-shrink-0 px-3 py-3 rounded-lg bg-success hover:bg-success/90 text-success-foreground text-xs font-bold transition">⚡</button>}
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ── ProyectoPicker ──

function ProyectoPicker({ proyectos, selEmpresa, onSelect }: { proyectos: Record<string, Proyecto[]>; selEmpresa: string; onSelect: (p: Proyecto) => void }) {
  const [q, setQ] = useState("");
  const items = (proyectos[selEmpresa] || []).filter(p => p.active !== false && p.status !== "no adjudicada");
  const filtered = q ? items.filter(p => p.name.toLowerCase().includes(q.toLowerCase()) || p.id.toLowerCase().includes(q.toLowerCase())) : items;
  return (
    <div className="space-y-3">
      <div className="relative">
        <input value={q} onChange={e => setQ(e.target.value)} placeholder="🔍 Buscar proyecto..." className="w-full border rounded-lg px-4 py-3 text-sm bg-card focus:outline-none focus:ring-2 focus:ring-primary" />
        {q && <button onClick={() => setQ("")} className="absolute right-3 top-3 text-muted-foreground/40 text-lg">×</button>}
      </div>
      <div className="space-y-2 max-h-72 overflow-y-auto">
        {filtered.length === 0 && <p className="text-sm text-muted-foreground text-center py-4">Sin resultados</p>}
        {filtered.map((p, i) => (
          <button key={i} onClick={() => onSelect(p)} className="w-full text-left px-4 py-3 rounded-lg border bg-card hover:border-primary/40 hover:bg-primary/5 transition">
            <div className="flex items-center justify-between">
              <div><p className="text-sm font-medium text-foreground">{p.name}</p><p className="text-xs text-muted-foreground">{p.id}</p></div>
              <span className={`text-xs px-2 py-0.5 rounded-full font-medium ${STATUS_COLORS[p.status] || ""}`}>{p.status}</span>
            </div>
          </button>
        ))}
      </div>
    </div>
  );
}

// ── Step components ──

function StepRama({ curUser, empresas, selTask, setSelRama, setStep }: {
  curUser: AppUser; empresas: Record<string, string[]>; selTask: string;
  setSelRama: (r: string) => void; setStep: (s: number) => void;
}) {
  const ramas = getRamasForUser(curUser, empresas);
  useEffect(() => { if (ramas.length === 1) { setSelRama(ramas[0]); setStep(2); } }, []);
  if (ramas.length === 1) return null;
  return (
    <div className="space-y-3">
      <div><BackBtn label={selTask} onClick={() => setStep(0)} /><h2 className="font-bold text-foreground text-lg">Selecciona la rama</h2></div>
      <div className="space-y-2">
        {ramas.map(r => (
          <button key={r} onClick={() => { setSelRama(r); setStep(2); }} className="w-full flex items-center justify-between px-4 py-4 rounded-lg border bg-card hover:border-primary/40 hover:bg-primary/5 transition">
            <span className="font-medium text-foreground">{r}</span>
            <span className="text-xs text-muted-foreground">{getEmpresasForUser(curUser, r, empresas).length} empresas</span>
          </button>
        ))}
      </div>
    </div>
  );
}

function StepEmpresa({ curUser, empresas, empresasMeta, proyectos, selRama, recents, timeStep, setSelEmpresa, setBulkMode, setSelProy, setStep }: {
  curUser: AppUser; empresas: Record<string, string[]>; empresasMeta: Record<string, { active: boolean }>;
  proyectos: Record<string, Proyecto[]>; selRama: string; recents: RecentEntry[]; timeStep: number;
  setSelEmpresa: (e: string) => void; setBulkMode: (b: boolean) => void; setSelProy: (p: Proyecto) => void; setStep: (s: number) => void;
}) {
  const emps = getEmpresasForUser(curUser, selRama, empresas).filter(e => empresasMeta[e]?.active !== false);
  useEffect(() => { if (emps.length === 1) { setSelEmpresa(emps[0]); setBulkMode(false); setStep(3); } }, []);
  if (emps.length === 1) return null;
  const ramaRecents = recents.filter(r => r.rama === selRama && empresasMeta[r.empresa]?.active !== false);
  return (
    <div className="space-y-3">
      <div>
        <BackBtn label={selRama} onClick={() => setStep(1)} />
        <h2 className="font-bold text-foreground text-lg">Selecciona la empresa</h2>
        {curUser.bulkImput && <p className="text-xs text-success mt-1">⚡ Pulsa el botón verde para imputar a todos los proyectos activos</p>}
      </div>
      {ramaRecents.length > 0 && (
        <div className="bg-primary/5 border border-primary/10 rounded-xl p-3 space-y-2">
          <p className="text-xs font-semibold text-primary uppercase">⚡ Acceso rápido</p>
          {ramaRecents.map(r => {
            const pn = r.proyecto && typeof r.proyecto === "object" ? r.proyecto.name : "—";
            return (
              <button key={r.key} onClick={() => { setSelEmpresa(r.empresa); setSelProy(r.proyecto); setBulkMode(false); setStep(timeStep); }} className="w-full flex items-center justify-between p-2.5 rounded-lg bg-card hover:bg-primary/10 border border-primary/10 hover:border-primary/30 transition text-left">
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-foreground truncate">{pn}</p>
                  <p className="text-xs text-muted-foreground truncate">{r.empresa}</p>
                </div>
                <span className="text-primary text-lg ml-2 flex-shrink-0">→</span>
              </button>
            );
          })}
        </div>
      )}
      <EmpresaList
        empresas={getEmpresasForUser(curUser, selRama, empresas)}
        proyectos={proyectos} empresasMeta={empresasMeta} canBulk={curUser.bulkImput}
        onSelect={e => { setSelEmpresa(e); setBulkMode(false); setStep(3); }}
        onSelectBulk={e => { setSelEmpresa(e); setBulkMode(true); setStep(3); }}
      />
    </div>
  );
}

// ── PctEditor ──

function PctEditor({ empresas, proyectos, empresasMeta, pcts, onSavePcts }: {
  empresas: Record<string, string[]>; proyectos: Record<string, Proyecto[]>;
  empresasMeta: Record<string, { active: boolean }>; pcts: { ramas: Record<string, Record<string, number>>; empresas: Record<string, Record<string, number>> };
  onSavePcts: (p: any) => void;
}) {
  const [selRama, setSelRama] = useState(RAMAS[0]);
  const [selEmp, setSelEmp] = useState<string | null>(null);
  const [localPcts, setLocalPcts] = useState<Record<string, any>>({});
  const [dirty, setDirty] = useState(false);
  const [saved, setSaved] = useState(false);
  const activeEmps = useMemo(() => (empresas[selRama] || []).filter(e => empresasMeta[e]?.active !== false), [selRama, empresas, empresasMeta]);
  const activeProys = useMemo(() => selEmp ? (proyectos[selEmp] || []).filter(p => p.active !== false) : [], [selEmp, proyectos]);
  const items = useMemo(() => selEmp ? activeProys.map(p => ({ key: p.id, label: p.name })) : activeEmps.map(e => ({ key: e, label: e })), [selEmp, activeProys, activeEmps]);

  useEffect(() => {
    let init: Record<string, number> = {};
    if (selEmp) {
      const s = pcts?.empresas?.[selEmp];
      init = s || buildEquitativePcts(proyectos[selEmp] || []);
    } else {
      const s = pcts?.ramas?.[selRama];
      if (s) { init = s; } else {
        const n = activeEmps.length;
        if (n > 0) { const p = parseFloat((100 / n).toFixed(4)); activeEmps.forEach((e, i) => { init[e] = i === n - 1 ? parseFloat((100 - p * (n - 1)).toFixed(4)) : p; }); }
      }
    }
    setLocalPcts({ ...init }); setDirty(false); setSaved(false);
  }, [selRama, selEmp]);

  const total = Object.values(localPcts).reduce((s: number, v) => s + (parseFloat(String(v)) || 0), 0 as number);
  const ok = Math.abs(total - 100) < 0.1;
  function chg(k: string, v: string) { setLocalPcts(p => ({ ...p, [k]: v })); setDirty(true); setSaved(false); }
  function eq() { const n = items.length; if (!n) return; const p = parseFloat((100 / n).toFixed(4)); const m: Record<string, number> = {}; items.forEach((it, i) => { m[it.key] = i === n - 1 ? parseFloat((100 - p * (n - 1)).toFixed(4)) : p; }); setLocalPcts(m); setDirty(true); setSaved(false); }
  function save() { if (!ok) return; const p: Record<string, number> = {}; Object.entries(localPcts).forEach(([k, v]) => { p[k] = parseFloat(String(v)) || 0; }); const np = selEmp ? { ...pcts, empresas: { ...(pcts?.empresas || {}), [selEmp]: p } } : { ...pcts, ramas: { ...(pcts?.ramas || {}), [selRama]: p } }; onSavePcts(np); setDirty(false); setSaved(true); setTimeout(() => setSaved(false), 2000); }

  return (
    <div className="space-y-4">
      <div className="bg-primary/5 border border-primary/10 rounded-lg p-3 text-xs text-primary"><p className="font-semibold mb-1">¿Cómo funciona?</p><p>Asigna qué % del tiempo corresponde a cada empresa (por rama) o a cada proyecto (por empresa) en imputaciones masivas. La suma debe ser 100%.</p></div>
      <div><label className="text-xs font-semibold text-muted-foreground uppercase">Rama</label><div className="grid grid-cols-3 gap-1.5 mt-1.5">{RAMAS.map(r => <button key={r} onClick={() => { setSelRama(r); setSelEmp(null); }} className={`py-2 px-2 rounded-lg border text-xs font-medium transition ${selRama === r && !selEmp ? "bg-foreground text-background" : "bg-card text-foreground border-border hover:border-foreground/30"}`}>{r}</button>)}</div></div>
      <div className="flex gap-2">
        <button onClick={() => setSelEmp(null)} className={`flex-1 py-2 rounded-lg border text-xs font-semibold transition ${!selEmp ? "bg-primary text-primary-foreground" : "bg-card text-muted-foreground border-border"}`}>% entre empresas</button>
        <button onClick={() => setSelEmp(activeEmps[0] || null)} disabled={!activeEmps.length} className={`flex-1 py-2 rounded-lg border text-xs font-semibold transition ${selEmp ? "bg-success text-success-foreground" : "bg-card text-muted-foreground border-border"} disabled:opacity-40`}>% entre proyectos</button>
      </div>
      {selEmp && <div><label className="text-xs font-semibold text-muted-foreground uppercase">Empresa</label><select value={selEmp} onChange={e => setSelEmp(e.target.value)} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary">{activeEmps.map(e => <option key={e}>{e}</option>)}</select></div>}
      {items.length === 0 && <p className="text-sm text-muted-foreground text-center py-4">No hay {selEmp ? "proyectos activos" : "empresas activas"} aquí.</p>}
      {items.length > 0 && (
        <div className="space-y-3">
          <div className="space-y-2 max-h-72 overflow-y-auto">
            {items.map(it => (
              <div key={it.key} className="flex items-center gap-3 bg-card rounded-lg border px-3 py-2.5">
                <span className="text-xs text-foreground flex-1 truncate">{it.label}</span>
                <div className="flex items-center gap-1.5 flex-shrink-0">
                  <input type="number" min="0" max="100" step="0.01" value={localPcts[it.key] ?? ""} onChange={e => chg(it.key, e.target.value)} className="w-20 border rounded-md px-2 py-1.5 text-sm text-center font-bold tabular-nums bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
                  <span className="text-xs text-muted-foreground">%</span>
                </div>
              </div>
            ))}
          </div>
          <div className={`flex items-center justify-between px-4 py-2.5 rounded-lg border text-sm font-bold ${ok ? "bg-success/10 border-success/30 text-success" : "bg-destructive/10 border-destructive/30 text-destructive"}`}>
            <span>Total</span><span className="tabular-nums">{parseFloat(total.toFixed(4))}% {ok ? "✓" : `(faltan ${parseFloat((100 - total).toFixed(4))}%)`}</span>
          </div>
          <div className="flex gap-2">
            <button onClick={eq} className="flex-1 py-2.5 rounded-lg border text-xs font-semibold text-muted-foreground bg-card hover:bg-muted transition">↔ Igualar</button>
            <button onClick={save} disabled={!ok || !dirty} className="flex-1 py-2.5 rounded-lg text-xs font-bold text-primary-foreground bg-primary hover:bg-primary/90 transition disabled:opacity-40">{saved ? "¡Guardado ✓" : "Guardar"}</button>
          </div>
        </div>
      )}
    </div>
  );
}

// ── ReportingView ──

function ReportingView({ entries, user, allUsers }: { entries: TimeEntry[]; user: AppUser; allUsers: AppUser[] }) {
  const [tab, setTab] = useState("rama");
  const [dateFrom, setDateFrom] = useState(WEEK_AGO);
  const [dateTo, setDateTo] = useState(TODAY);
  const [filterUser, setFilterUser] = useState("all");
  const [filterRama, setFilterRama] = useState("all");
  const [filterDept, setFilterDept] = useState("all");
  const [filterStatus, setFilterStatus] = useState("all");
  const [viewMode, setViewMode] = useState("chart");
  const visibleRamas = user.access.type === "rama" ? (user.access.ramas || []) : RAMAS;
  const subordinateIds = getSubordinateIds(user.id, allUsers);
  const isResponsableOnly = user.role === "responsable";
  const deptOptions = useMemo(() => [...new Set(entries.map(e => (e.dept || "").trim()).filter(Boolean))].sort(), [entries]);

  const filtered = useMemo(() => entries.filter(e => {
    if (e.date < dateFrom || e.date > dateTo) return false;
    if (filterUser !== "all" && String(e.userId) !== filterUser) return false;
    if (filterRama !== "all" && e.rama !== filterRama) return false;
    if (filterDept !== "all" && (e.dept || "").trim() !== filterDept.trim()) return false;
    if (filterStatus !== "all") {
      const pStatus = e.proyecto && typeof e.proyecto === "object" ? e.proyecto.status : "";
      if (pStatus !== filterStatus) return false;
    }
    if (user.access.type === "rama" && !visibleRamas.includes(e.rama)) return false;
    if (isResponsableOnly && e.userId !== user.id && !subordinateIds.includes(e.userId)) return false;
    return true;
  }), [entries, dateFrom, dateTo, filterUser, filterRama, filterDept, filterStatus, visibleRamas, isResponsableOnly, subordinateIds]);

  const totalH = filtered.reduce((s, e) => s + e.hours, 0);
  function groupBy(key: string) {
    const map: Record<string, number> = {};
    filtered.forEach(e => {
      let k: string;
      if (key === "proyecto") k = (e.proyecto && typeof e.proyecto === "object" ? e.proyecto.name : String(e.proyecto)) || "—";
      else if (key === "status") k = (e.proyecto && typeof e.proyecto === "object" ? e.proyecto.status : "") || "—";
      else k = (e as any)[key] || "—";
      map[k] = (map[k] || 0) + e.hours;
    });
    return Object.entries(map).sort((a, b) => b[1] - a[1]).map(([label, value]) => ({ label, value }));
  }
  const tabs = [{ id: "rama", label: "Rama", color: "bg-primary" }, { id: "empresa", label: "Empresa", color: "bg-primary" }, { id: "proyecto", label: "Proyecto", color: "bg-success" }, { id: "status", label: "Estado", color: "bg-warning" }, { id: "task", label: "Tarea", color: "bg-warning" }, { id: "userName", label: "Empleado", color: "bg-destructive" }, { id: "dept", label: "Dpto.", color: "bg-primary" }];
  const curTab = tabs.find(t => t.id === tab) || tabs[0];
  const chartData = groupBy(tab);

  return (
    <div className="p-4 space-y-4">
      <h2 className="font-bold text-foreground text-lg">Reporting</h2>
      <div className="bg-card rounded-xl border p-4 space-y-3">
        <p className="text-xs font-semibold text-muted-foreground uppercase">Filtros</p>
        <div className="grid grid-cols-2 gap-2">
          <div><label className="text-xs text-muted-foreground">Desde</label><input type="date" value={dateFrom} onChange={e => setDateFrom(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
          <div><label className="text-xs text-muted-foreground">Hasta</label><input type="date" value={dateTo} onChange={e => setDateTo(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
          <div><label className="text-xs text-muted-foreground">Empleado</label><select value={filterUser} onChange={e => setFilterUser(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="all">Todos</option>{(isResponsableOnly ? allUsers.filter(u => subordinateIds.includes(u.id) || u.id === user.id) : allUsers).map(u => <option key={u.id} value={String(u.id)}>{u.name}</option>)}</select></div>
          <div><label className="text-xs text-muted-foreground">Rama</label><select value={filterRama} onChange={e => setFilterRama(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="all">Todas</option>{visibleRamas.map(r => <option key={r}>{r}</option>)}</select></div>
          <div><label className="text-xs text-muted-foreground">Departamento</label><select value={filterDept} onChange={e => setFilterDept(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="all">Todos</option>{deptOptions.map(d => <option key={d} value={d}>{d}</option>)}</select></div>
          <div><label className="text-xs text-muted-foreground">Estado proyecto</label><select value={filterStatus} onChange={e => setFilterStatus(e.target.value)} className="w-full mt-0.5 border rounded-md px-2 py-1.5 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="all">Todos</option>{ALL_STATUSES.map(s => <option key={s} value={s}>{s}</option>)}</select></div>
        </div>
      </div>
      <div className="grid grid-cols-3 gap-2">
        {([["Total", fmtH(totalH)], ["Registros", String(filtered.length)], ["Empleados", String(new Set(filtered.map(e => e.userId)).size)]] as [string, string][]).map(([l, v]) => (
          <div key={l} className="bg-card rounded-xl border p-3 text-center"><p className="text-xl font-bold tabular-nums text-foreground">{v}</p><p className="text-xs text-muted-foreground">{l}</p></div>
        ))}
      </div>
      <div className="bg-card rounded-xl border p-4 space-y-4">
        <div className="flex gap-1.5 flex-wrap">
          {tabs.map(t => <button key={t.id} onClick={() => setTab(t.id)} className={`px-3 py-1.5 rounded-md text-xs font-medium transition ${tab === t.id ? "bg-foreground text-background" : "bg-muted text-muted-foreground hover:bg-muted/80"}`}>{t.label}</button>)}
          <div className="ml-auto flex gap-1.5">
            <button onClick={() => { exportReportToExcel(filtered, chartData, curTab.label, tab, dateFrom, dateTo); }} className="px-3 py-1.5 rounded-md text-xs font-medium bg-primary text-primary-foreground hover:bg-primary/90 transition">📥 Excel</button>
            <button onClick={() => setViewMode(v => v === "chart" ? "table" : "chart")} className="px-3 py-1.5 rounded-md text-xs font-medium bg-muted text-muted-foreground hover:bg-muted/80 transition">{viewMode === "chart" ? "📋 Tabla" : "📊 Gráfico"}</button>
          </div>
        </div>
        {chartData.length === 0 ? <p className="text-sm text-muted-foreground text-center py-6">Sin datos</p>
          : viewMode === "chart" ? <BarChart data={chartData} colorClass={curTab.color} />
            : <div className="space-y-1 max-h-64 overflow-y-auto">
              <div className="grid grid-cols-2 gap-2 px-2 py-1"><span className="text-xs font-semibold text-muted-foreground">{curTab.label}</span><span className="text-xs font-semibold text-muted-foreground text-right">Tiempo</span></div>
              {chartData.map((d, i) => <div key={i} className={`grid grid-cols-2 gap-2 px-2 py-2 rounded-md ${i % 2 === 0 ? "bg-muted/50" : ""}`}><span className="text-xs text-foreground truncate">{d.label}</span><span className="text-xs font-bold tabular-nums text-foreground text-right">{fmtH(d.value)}</span></div>)}
            </div>}
      </div>
    </div>
  );
}

// ── UserEditor ──

function UserEditor({ editUser, onSave, onCancel, allEmpresas, allUsers, allProyectos, isNew }: {
  editUser: AppUser; onSave: (u: AppUser) => void; onCancel: () => void; allEmpresas: Record<string, string[]>; allUsers: AppUser[]; allProyectos: Record<string, Proyecto[]>; isNew?: boolean;
}) {
  const [u, setU] = useState({ ...editUser });
  const [accessType, setAccessType] = useState(editUser.access.type);
  const [selRamas, setSelRamas] = useState(editUser.access.ramas || []);
  const [selEmps, setSelEmps] = useState(editUser.access.empresas || []);
  const [selProys, setSelProys] = useState<string[]>(editUser.allowedProyectos || []);
  const [empSearch, setEmpSearch] = useState("");
  const [proySearch, setProySearch] = useState("");
  const [showProys, setShowProys] = useState(false);
  const [selEmpRamas, setSelEmpRamas] = useState<string[]>([]);
  const allEmpsList = Object.values(allEmpresas).flat();
  const empsForRamaFilter = selEmpRamas.length > 0 ? selEmpRamas.flatMap(r => allEmpresas[r] || []) : allEmpsList;
  const filteredEmps = empSearch ? empsForRamaFilter.filter(e => e.toLowerCase().includes(empSearch.toLowerCase())) : empsForRamaFilter;
  const possibleResponsables = allUsers.filter(x => x.id !== editUser.id && ["admin", "rrhh", "rama", "responsable"].includes(x.role));
  
  // Get available projects based on access type
  const availableProys = useMemo(() => {
    let emps: string[] = [];
    if (accessType === "all") emps = allEmpsList;
    else if (accessType === "rama") emps = selRamas.flatMap(r => allEmpresas[r] || []);
    else emps = selEmps;
    return emps.flatMap(emp => (allProyectos[emp] || []).map(p => ({ ...p, empresa: emp })));
  }, [accessType, selRamas, selEmps, allProyectos, allEmpresas, allEmpsList]);
  const filteredProys2 = proySearch ? availableProys.filter(p => p.name.toLowerCase().includes(proySearch.toLowerCase()) || p.empresa.toLowerCase().includes(proySearch.toLowerCase())) : availableProys;

  function toggleRama(r: string) { setSelRamas(p => p.includes(r) ? p.filter(x => x !== r) : [...p, r]); }
  function toggleEmp(e: string) { setSelEmps(p => p.includes(e) ? p.filter(x => x !== e) : [...p, e]); }
  function toggleProy(id: string) { setSelProys(p => p.includes(id) ? p.filter(x => x !== id) : [...p, id]); }
  function selectAllProys() { setSelProys(availableProys.map(p => p.id)); }
  function clearAllProys() { setSelProys([]); }
  function handleSave() {
    if (!u.name.trim() || !u.code.trim() || !u.password.trim()) return;
    const access: any = accessType === "all" ? { type: "all" } : accessType === "rama" ? { type: "rama", ramas: selRamas } : { type: "empresas", empresas: selEmps };
    onSave({ ...u, access, allowedProyectos: selProys.length > 0 ? selProys : undefined });
  }
  return (
    <div className="fixed inset-0 bg-foreground/50 z-50 flex items-end sm:items-center justify-center">
      <div className="bg-card w-full max-w-md max-h-[90vh] overflow-y-auto rounded-t-2xl sm:rounded-2xl p-5 space-y-4">
        <div className="flex items-center justify-between"><h3 className="font-bold text-foreground text-lg">{isNew ? "Nuevo usuario" : "Editar usuario"}</h3><button onClick={onCancel} className="text-muted-foreground hover:text-foreground text-xl">×</button></div>
        <div className="space-y-4">
          <div><label className="text-xs font-semibold text-muted-foreground uppercase">Nombre</label><input value={u.name} onChange={e => setU(p => ({ ...p, name: e.target.value }))} placeholder="Nombre completo" className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
          <div><label className="text-xs font-semibold text-muted-foreground uppercase">Empresa</label><select value={u.empresa} onChange={e => setU(p => ({ ...p, empresa: e.target.value }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="">Seleccionar...</option>{allEmpsList.map(emp => <option key={emp} value={emp}>{emp}</option>)}</select></div>
          <div className="grid grid-cols-2 gap-3">
            <div><label className="text-xs text-muted-foreground">Código</label><input value={u.code} onChange={e => setU(p => ({ ...p, code: e.target.value }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
            <div><label className="text-xs text-muted-foreground">Contraseña</label><input value={u.password} onChange={e => setU(p => ({ ...p, password: e.target.value }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
          </div>
          <div className="grid grid-cols-2 gap-3">
            <div><label className="text-xs text-muted-foreground">Rol</label><select value={u.role} onChange={e => setU(p => ({ ...p, role: e.target.value as any }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary">{Object.entries(ROLE_LABELS).map(([k, v]) => <option key={k} value={k}>{v}</option>)}</select></div>
            <div><label className="text-xs text-muted-foreground">Departamento</label><select value={u.dept} onChange={e => setU(p => ({ ...p, dept: e.target.value }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary">{DEPTS.map(d => <option key={d}>{d}</option>)}</select></div>
          </div>
          <div>
            <label className="text-xs font-semibold text-muted-foreground uppercase">Responsable</label>
            <select value={u.responsableId || ""} onChange={e => setU(p => ({ ...p, responsableId: e.target.value ? Number(e.target.value) : undefined }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary">
              <option value="">Sin responsable</option>
              {possibleResponsables.map(r => <option key={r.id} value={r.id}>{r.name} ({ROLE_LABELS[r.role]})</option>)}
            </select>
          </div>
          <div className="flex items-center justify-between p-3 bg-muted/50 rounded-lg">
            <div><p className="text-sm font-medium text-foreground">📊 Ver resumen Hoy/Semana</p><p className="text-xs text-muted-foreground">Muestra las tarjetas de horas diarias y semanales</p></div>
            <button onClick={() => setU(p => ({ ...p, showDashboard: !p.showDashboard }))} className={`w-12 h-6 rounded-full transition-colors relative ${u.showDashboard ? "bg-primary" : "bg-muted"}`}><div className={`w-5 h-5 bg-card rounded-full shadow absolute top-0.5 transition-all ${u.showDashboard ? "left-6" : "left-0.5"}`} /></button>
          </div>
          <div className="flex items-center justify-between p-3 bg-muted/50 rounded-lg">
            <div><p className="text-sm font-medium text-foreground">⚡ Imputación masiva</p><p className="text-xs text-muted-foreground">Permite imputar a todos los proyectos activos</p></div>
            <button onClick={() => setU(p => ({ ...p, bulkImput: !p.bulkImput }))} className={`w-12 h-6 rounded-full transition-colors relative ${u.bulkImput ? "bg-success" : "bg-muted"}`}><div className={`w-5 h-5 bg-card rounded-full shadow absolute top-0.5 transition-all ${u.bulkImput ? "left-6" : "left-0.5"}`} /></button>
          </div>
          <div>
            <label className="text-xs font-semibold text-muted-foreground uppercase">Nivel de acceso</label>
            <div className="grid grid-cols-3 gap-2 mt-2">
              {([["all", "Todo el grupo"], ["rama", "Por ramas"], ["empresas", "Por empresas"]] as [string, string][]).map(([k, l]) => (
                <button key={k} onClick={() => setAccessType(k as any)} className={`py-2 px-2 rounded-lg border text-xs font-medium transition ${accessType === k ? "bg-primary text-primary-foreground border-primary" : "bg-card text-foreground border-border hover:border-primary/30"}`}>{l}</button>
              ))}
            </div>
          </div>
          {accessType === "rama" && <div><label className="text-xs font-semibold text-muted-foreground uppercase">Ramas</label><div className="grid grid-cols-2 gap-2 mt-2">{RAMAS.map(r => <button key={r} onClick={() => toggleRama(r)} className={`py-2 px-3 rounded-lg border text-xs font-medium transition text-left ${selRamas.includes(r) ? "bg-primary text-primary-foreground border-primary" : "bg-card text-foreground border-border hover:border-primary/30"}`}>{r}</button>)}</div></div>}
          {accessType === "empresas" && (
            <div>
              <label className="text-xs font-semibold text-muted-foreground uppercase mb-1">Filtrar por rama</label>
              <div className="flex flex-wrap gap-1.5 mt-1 mb-3">
                {RAMAS.map(r => (
                  <button key={r} onClick={() => setSelEmpRamas(p => p.includes(r) ? p.filter(x => x !== r) : [...p, r])} className={`px-2.5 py-1 rounded-full text-xs font-medium transition ${selEmpRamas.includes(r) ? "bg-primary text-primary-foreground" : "bg-muted/50 text-muted-foreground hover:bg-muted"}`}>{r}</button>
                ))}
                {selEmpRamas.length > 0 && <button onClick={() => setSelEmpRamas([])} className="px-2 py-1 rounded-full text-xs text-muted-foreground hover:text-foreground">✕ Limpiar</button>}
              </div>
              <label className="text-xs font-semibold text-muted-foreground uppercase">Empresas ({selEmps.length})</label>
              <input value={empSearch} onChange={e => setEmpSearch(e.target.value)} placeholder="🔍 Buscar..." className="w-full mt-2 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
              <div className="mt-2 space-y-1 max-h-48 overflow-y-auto">{filteredEmps.map(e => <button key={e} onClick={() => toggleEmp(e)} className={`w-full text-left px-3 py-2 rounded-lg text-xs font-medium transition ${selEmps.includes(e) ? "bg-primary/10 text-primary border border-primary/20" : "bg-muted/50 text-foreground hover:bg-muted"}`}>{selEmps.includes(e) ? "✓ " : ""}{e}</button>)}</div>
            </div>
          )}
          {/* Project assignment */}
          <div>
            <div className="flex items-center justify-between">
              <label className="text-xs font-semibold text-muted-foreground uppercase">Proyectos asignados ({selProys.length}/{availableProys.length})</label>
              <button onClick={() => setShowProys(v => !v)} className="text-xs text-primary">{showProys ? "▲ Ocultar" : "▼ Mostrar"}</button>
            </div>
            <p className="text-xs text-muted-foreground mt-0.5">{selProys.length === 0 ? "Todos los proyectos disponibles" : `${selProys.length} proyecto(s) seleccionado(s)`}</p>
            {showProys && (
              <div className="mt-2 space-y-2">
                <div className="flex gap-2">
                  <button onClick={selectAllProys} className="text-xs text-primary px-2 py-1 rounded-md bg-primary/5 hover:bg-primary/10">Seleccionar todos</button>
                  <button onClick={clearAllProys} className="text-xs text-muted-foreground px-2 py-1 rounded-md bg-muted/50 hover:bg-muted">Limpiar</button>
                </div>
                <input value={proySearch} onChange={e => setProySearch(e.target.value)} placeholder="🔍 Buscar proyecto..." className="w-full border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
                <div className="space-y-1 max-h-48 overflow-y-auto">
                  {filteredProys2.map(p => (
                    <button key={p.id} onClick={() => toggleProy(p.id)} className={`w-full text-left px-3 py-2 rounded-lg text-xs font-medium transition ${selProys.includes(p.id) ? "bg-primary/10 text-primary border border-primary/20" : "bg-muted/50 text-foreground hover:bg-muted"}`}>
                      {selProys.includes(p.id) ? "✓ " : ""}{p.name} <span className="text-muted-foreground">· {p.empresa}</span>
                    </button>
                  ))}
                  {filteredProys2.length === 0 && <p className="text-xs text-muted-foreground text-center py-2">Sin proyectos disponibles</p>}
                </div>
              </div>
            )}
          </div>
          <button onClick={handleSave} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">{isNew ? "Crear usuario" : "Guardar cambios"}</button>
        </div>
      </div>
    </div>
  );
}

// ── CatalogManager ──

function CatalogManager({ empresas, proyectos, empresasMeta, users, onSaveEmpresa, onSaveProyecto, onDeleteEmpresa, onDeleteProyecto, onToggleEmpresa, onToggleProyecto, onChangeStatus, onEditEmpresa, onEditProyecto }: {
  empresas: Record<string, string[]>; proyectos: Record<string, Proyecto[]>; empresasMeta: Record<string, { active: boolean }>; users: AppUser[];
  onSaveEmpresa: (e: { name: string; rama: string }) => void; onSaveProyecto: (p: { name: string; empresa: string; status: string; assignedDepts?: string[]; assignedUserIds?: number[] }) => void;
  onDeleteEmpresa: (name: string, rama: string) => void; onDeleteProyecto: (id: string, empresa: string) => void;
  onToggleEmpresa: (name: string) => void; onToggleProyecto: (id: string, empresa: string) => void;
  onChangeStatus: (id: string, empresa: string, status: string) => void;
  onEditEmpresa: (oldName: string, newName: string, rama: string) => void;
  onEditProyecto: (id: string, empresa: string, newName: string) => void;
}) {
  const [tab, setTab] = useState("empresas");
  const [showNewEmp, setShowNewEmp] = useState(false);
  const [showNewProy, setShowNewProy] = useState(false);
  const [newEmp, setNewEmp] = useState({ name: "", rama: RAMAS[0] });
  const [newProy, setNewProy] = useState({ name: "", empresa: "", status: "adjudicada" });
  const [assignDepts, setAssignDepts] = useState<string[]>([]);
  const [assignUserIds, setAssignUserIds] = useState<number[]>([]);
  const [showAssign, setShowAssign] = useState(false);
  const [userSearch, setUserSearch] = useState("");
  const usersForEmpresa = useMemo(() => newProy.empresa ? users.filter(u => u.access.type === "empresas" && (u.access.empresas || []).includes(newProy.empresa)) : [], [newProy.empresa, users]);
  const filteredAssignUsers = useMemo(() => {
    if (!userSearch.trim()) return usersForEmpresa.slice(0, 20);
    const q = userSearch.toLowerCase();
    return usersForEmpresa.filter(u => u.name.toLowerCase().includes(q) || u.code.toLowerCase().includes(q) || u.dept.toLowerCase().includes(q)).slice(0, 20);
  }, [usersForEmpresa, userSearch]);
  const [empSearch, setEmpSearch] = useState("");
  const [proySearch, setProySearch] = useState("");
  const [expandedEmp, setExpandedEmp] = useState<string | null>(null);
  const [editingEmp, setEditingEmp] = useState<{ name: string; rama: string; newName: string } | null>(null);
  const [editingProy, setEditingProy] = useState<{ id: string; empresa: string; newName: string } | null>(null);
  const allEmps = Object.entries(empresas).flatMap(([rama, emps]) => emps.map(e => ({ name: e, rama })));
  const filteredEmps = empSearch ? allEmps.filter(e => e.name.toLowerCase().includes(empSearch.toLowerCase())) : allEmps;
  const allProys = Object.entries(proyectos).flatMap(([emp, proys]) => proys.map(p => ({ ...p, empresa: emp })));
  const filteredProys = proySearch ? allProys.filter(p => p.name.toLowerCase().includes(proySearch.toLowerCase()) || p.empresa.toLowerCase().includes(proySearch.toLowerCase()) || p.id.toLowerCase().includes(proySearch.toLowerCase())) : allProys;
  const empOptions = allEmps.map(e => e.name);

  return (
    <div className="space-y-4">
      <div className="flex gap-2">
        {([["empresas", "🏢 Empresas"], ["proyectos", "📋 Proyectos"]] as [string, string][]).map(([t, l]) => (
          <button key={t} onClick={() => setTab(t)} className={`px-4 py-2 rounded-lg text-sm font-medium transition ${tab === t ? "bg-foreground text-background" : "bg-card border text-muted-foreground hover:border-foreground/30"}`}>{l}</button>
        ))}
      </div>
      {tab === "empresas" && (
        <div className="space-y-3">
          <button onClick={() => setShowNewEmp(v => !v)} className="w-full py-3 rounded-xl border-2 border-dashed border-primary/30 text-primary text-sm font-semibold hover:bg-primary/5 transition">+ Nueva empresa</button>
          {showNewEmp && (
            <div className="bg-card rounded-xl border p-4 space-y-3">
              <div><label className="text-xs text-muted-foreground">Nombre</label><input value={newEmp.name} onChange={e => setNewEmp(p => ({ ...p, name: e.target.value }))} placeholder="Nombre..." className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
              <div><label className="text-xs text-muted-foreground">Rama</label><select value={newEmp.rama} onChange={e => setNewEmp(p => ({ ...p, rama: e.target.value }))} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary">{RAMAS.map(r => <option key={r}>{r}</option>)}</select></div>
              <div className="flex gap-2">
                <button onClick={() => { if (newEmp.name.trim()) { onSaveEmpresa(newEmp); setNewEmp({ name: "", rama: RAMAS[0] }); setShowNewEmp(false); } }} className="flex-1 bg-primary text-primary-foreground rounded-lg py-2 text-sm font-bold hover:bg-primary/90 transition">Guardar</button>
                <button onClick={() => setShowNewEmp(false)} className="px-4 py-2 rounded-lg border text-sm text-muted-foreground hover:bg-muted/50">Cancelar</button>
              </div>
            </div>
          )}
          <div className="relative"><input value={empSearch} onChange={e => setEmpSearch(e.target.value)} placeholder="🔍 Buscar empresa..." className="w-full border rounded-lg px-4 py-2.5 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" />{empSearch && <button onClick={() => setEmpSearch("")} className="absolute right-3 top-2.5 text-muted-foreground/40 hover:text-foreground">×</button>}</div>
          <p className="text-xs text-muted-foreground">{filteredEmps.length} empresas</p>
          <div className="space-y-2 max-h-96 overflow-y-auto">
            {filteredEmps.map((e, i) => {
              const meta = empresasMeta[e.name] || { active: true };
              return (
                <div key={i} className="bg-card rounded-lg border p-3">
                  <div className="flex items-center justify-between">
                    <div className="flex-1 min-w-0">
                      {editingEmp && editingEmp.name === e.name ? (
                        <div className="flex items-center gap-2">
                          <input value={editingEmp.newName} onChange={ev => setEditingEmp(p => p ? { ...p, newName: ev.target.value } : p)} className="flex-1 border rounded-lg px-2 py-1 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" autoFocus />
                          <button onClick={() => { if (editingEmp.newName.trim()) { onEditEmpresa(editingEmp.name, editingEmp.newName.trim(), editingEmp.rama); setEditingEmp(null); } }} className="text-xs text-success font-semibold">✓</button>
                          <button onClick={() => setEditingEmp(null)} className="text-xs text-muted-foreground">✕</button>
                        </div>
                      ) : (
                        <><p className={`text-sm font-medium ${meta.active ? "text-foreground" : "text-muted-foreground"}`}>{e.name}</p><p className="text-xs text-muted-foreground">{e.rama} · {(proyectos[e.name] || []).length} proyectos</p></>
                      )}
                    </div>
                    <div className="flex items-center gap-2 ml-2">
                      <button onClick={() => setEditingEmp({ name: e.name, rama: e.rama, newName: e.name })} className="text-xs text-primary px-2 py-1 rounded-md bg-primary/5 hover:bg-primary/10">✏️</button>
                      <button onClick={() => onToggleEmpresa(e.name)} className={`text-xs px-2 py-1 rounded-md font-medium transition ${meta.active ? "bg-success/10 text-success hover:bg-destructive/10 hover:text-destructive" : "bg-destructive/10 text-destructive hover:bg-success/10 hover:text-success"}`}>{meta.active ? "Activa" : "Inactiva"}</button>
                      <button onClick={() => setExpandedEmp(expandedEmp === e.name ? null : e.name)} className="text-xs text-primary px-2 py-1 rounded-md bg-primary/5">{expandedEmp === e.name ? "▲" : "▼"}</button>
                      <button onClick={() => onDeleteEmpresa(e.name, e.rama)} className="text-xs text-destructive px-2 py-1 rounded-md bg-destructive/5">✕</button>
                    </div>
                  </div>
                  {expandedEmp === e.name && (
                    <div className="mt-2 pt-2 border-t space-y-1">
                      {(proyectos[e.name] || []).map(p => (
                        <div key={p.id} className="flex items-center justify-between py-1.5">
                          <div className="flex-1 min-w-0">
                            {editingProy && editingProy.id === p.id ? (
                              <div className="flex items-center gap-2">
                                <input value={editingProy.newName} onChange={ev => setEditingProy(pr => pr ? { ...pr, newName: ev.target.value } : pr)} className="flex-1 border rounded-lg px-2 py-1 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary" autoFocus />
                                <button onClick={() => { if (editingProy.newName.trim()) { onEditProyecto(editingProy.id, editingProy.empresa, editingProy.newName.trim()); setEditingProy(null); } }} className="text-xs text-success font-semibold">✓</button>
                                <button onClick={() => setEditingProy(null)} className="text-xs text-muted-foreground">✕</button>
                              </div>
                            ) : (
                              <><p className={`text-xs font-medium ${p.active !== false ? "text-foreground" : "text-muted-foreground"}`}>{p.name}</p><p className="text-xs text-muted-foreground">{p.id}</p></>
                            )}
                          </div>
                          <div className="flex items-center gap-2 ml-2">
                            <button onClick={() => setEditingProy({ id: p.id, empresa: e.name, newName: p.name })} className="text-xs text-primary px-1 py-0.5 rounded-md bg-primary/5 hover:bg-primary/10">✏️</button>
                            <select value={p.status} onChange={ev => onChangeStatus(p.id, e.name, ev.target.value)} className="text-xs border rounded-md px-1.5 py-0.5 bg-background focus:outline-none focus:ring-2 focus:ring-primary">{ALL_STATUSES.map(s => <option key={s}>{s}</option>)}</select>
                            <button onClick={() => onToggleProyecto(p.id, e.name)} className={`text-xs px-2 py-0.5 rounded-md font-medium transition ${p.active !== false ? "bg-success/10 text-success hover:bg-destructive/10 hover:text-destructive" : "bg-destructive/10 text-destructive hover:bg-success/10 hover:text-success"}`}>{p.active !== false ? "Activo" : "Inactivo"}</button>
                            <button onClick={() => onDeleteProyecto(p.id, e.name)} className="text-muted-foreground/40 hover:text-destructive text-lg leading-none">×</button>
                          </div>
                        </div>
                      ))}
                      {(proyectos[e.name] || []).length === 0 && <p className="text-xs text-muted-foreground/40 py-1">Sin proyectos</p>}
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}
      {tab === "proyectos" && (
        <div className="space-y-3">
          <button onClick={() => setShowNewProy(v => !v)} className="w-full py-3 rounded-xl border-2 border-dashed border-success/30 text-success text-sm font-semibold hover:bg-success/5 transition">+ Nuevo proyecto / obra</button>
          {showNewProy && (
            <div className="bg-card rounded-xl border p-4 space-y-3">
              <div><label className="text-xs text-muted-foreground">Nombre</label><input value={newProy.name} onChange={e => setNewProy(p => ({ ...p, name: e.target.value }))} placeholder="Nombre del proyecto..." className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" /></div>
              <div><label className="text-xs text-muted-foreground">Empresa</label><select value={newProy.empresa} onChange={e => { setNewProy(p => ({ ...p, empresa: e.target.value })); setAssignDepts([]); setAssignUserIds([]); }} className="w-full mt-1 border rounded-lg px-3 py-2 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary"><option value="">Selecciona empresa...</option>{empOptions.map(e => <option key={e}>{e}</option>)}</select></div>
              <div><label className="text-xs text-muted-foreground">Estado</label><div className="flex flex-wrap gap-2 mt-1">{ALL_STATUSES.map(s => <button key={s} onClick={() => setNewProy(p => ({ ...p, status: s }))} className={`px-3 py-2 rounded-lg border text-xs font-medium transition ${newProy.status === s ? "bg-primary text-primary-foreground border-primary" : "bg-muted/50 text-muted-foreground border-border hover:border-primary/30"}`}>{s}</button>)}</div></div>
              {newProy.empresa && (
                <div className="space-y-2">
                  <button onClick={() => setShowAssign(v => !v)} className="text-xs text-primary font-medium hover:underline">
                    {showAssign ? "▾ Ocultar asignación" : "▸ Asignar a departamentos / usuarios (opcional)"}
                  </button>
                  {showAssign && (
                    <div className="space-y-3 bg-muted/30 rounded-lg p-3">
                      <div>
                        <label className="text-xs text-muted-foreground font-medium">Departamentos</label>
                        <div className="flex flex-wrap gap-1.5 mt-1">
                          {DEPTS.map(d => (
                            <button key={d} onClick={() => setAssignDepts(prev => prev.includes(d) ? prev.filter(x => x !== d) : [...prev, d])}
                              className={`px-2.5 py-1 rounded-md text-xs font-medium border transition ${assignDepts.includes(d) ? "bg-primary text-primary-foreground border-primary" : "bg-background text-muted-foreground border-border hover:border-primary/30"}`}>{d}</button>
                          ))}
                        </div>
                      </div>
                      <div>
                        <label className="text-xs text-muted-foreground font-medium">Usuarios ({usersForEmpresa.length} con acceso a {newProy.empresa})</label>
                        {assignUserIds.length > 0 && (
                          <div className="flex flex-wrap gap-1 mt-1">
                            {assignUserIds.map(uid => { const u = users.find(x => x.id === uid); return u ? (
                              <span key={uid} className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-medium bg-primary text-primary-foreground">
                                {u.name} <button onClick={() => setAssignUserIds(prev => prev.filter(x => x !== uid))} className="hover:opacity-70">×</button>
                              </span>
                            ) : null; })}
                          </div>
                        )}
                        <div className="relative mt-1">
                          <input value={userSearch} onChange={e => setUserSearch(e.target.value)} placeholder="🔍 Buscar usuario por nombre, código o departamento..." className="w-full border rounded-lg px-3 py-2 text-xs bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
                          {userSearch && <button onClick={() => setUserSearch("")} className="absolute right-2 top-2 text-muted-foreground/40 hover:text-foreground text-xs">×</button>}
                        </div>
                        {(userSearch.trim() || assignUserIds.length === 0) && filteredAssignUsers.length > 0 && (
                          <div className="mt-1 max-h-36 overflow-y-auto border rounded-lg bg-background divide-y divide-border">
                            {filteredAssignUsers.map(u => (
                              <button key={u.id} onClick={() => setAssignUserIds(prev => prev.includes(u.id) ? prev.filter(x => x !== u.id) : [...prev, u.id])}
                                className={`w-full text-left px-3 py-1.5 text-xs hover:bg-muted/50 transition flex items-center justify-between ${assignUserIds.includes(u.id) ? "bg-primary/5" : ""}`}>
                                <span>{u.name} <span className="text-muted-foreground">· {u.code} · {u.dept}</span></span>
                                {assignUserIds.includes(u.id) && <span className="text-primary font-bold">✓</span>}
                              </button>
                            ))}
                            {usersForEmpresa.length > 20 && !userSearch.trim() && <p className="px-3 py-1.5 text-xs text-muted-foreground/60">Escribe para buscar entre todos los usuarios...</p>}
                          </div>
                        )}
                        {userSearch.trim() && filteredAssignUsers.length === 0 && <p className="text-xs text-muted-foreground/60 mt-1">No se encontraron usuarios</p>}
                      </div>
                      <p className="text-xs text-muted-foreground/60">ℹ️ Los usuarios con acceso total o por rama verán el proyecto automáticamente. Los usuarios sin restricción de proyectos en esta empresa también lo verán.</p>
                    </div>
                  )}
                </div>
              )}
              <div className="flex gap-2">
                <button onClick={() => { if (newProy.name.trim() && newProy.empresa) { onSaveProyecto({ ...newProy, assignedDepts: assignDepts.length > 0 ? assignDepts : undefined, assignedUserIds: assignUserIds.length > 0 ? assignUserIds : undefined }); setNewProy({ name: "", empresa: "", status: "adjudicada" }); setAssignDepts([]); setAssignUserIds([]); setShowAssign(false); setShowNewProy(false); } }} className="flex-1 bg-success text-success-foreground rounded-lg py-2 text-sm font-bold hover:bg-success/90 transition">Guardar</button>
                <button onClick={() => { setShowNewProy(false); setShowAssign(false); }} className="px-4 py-2 rounded-lg border text-sm text-muted-foreground hover:bg-muted/50">Cancelar</button>
              </div>
            </div>
          )}
          <div className="relative"><input value={proySearch} onChange={e => setProySearch(e.target.value)} placeholder="🔍 Buscar proyecto o empresa..." className="w-full border rounded-lg px-4 py-2.5 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" />{proySearch && <button onClick={() => setProySearch("")} className="absolute right-3 top-2.5 text-muted-foreground/40 hover:text-foreground">×</button>}</div>
          <p className="text-xs text-muted-foreground">{filteredProys.length} proyectos</p>
          <div className="space-y-2 max-h-96 overflow-y-auto">
            {filteredProys.map((p, i) => (
              <div key={i} className={`bg-card rounded-lg border p-3 flex items-start justify-between ${p.active === false ? "opacity-60" : ""}`}>
                <div className="flex-1 min-w-0">
                  {editingProy && editingProy.id === p.id ? (
                    <div className="flex items-center gap-2">
                      <input value={editingProy.newName} onChange={ev => setEditingProy(pr => pr ? { ...pr, newName: ev.target.value } : pr)} className="flex-1 border rounded-lg px-2 py-1 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" autoFocus />
                      <button onClick={() => { if (editingProy.newName.trim()) { onEditProyecto(editingProy.id, editingProy.empresa, editingProy.newName.trim()); setEditingProy(null); } }} className="text-xs text-success font-semibold">✓</button>
                      <button onClick={() => setEditingProy(null)} className="text-xs text-muted-foreground">✕</button>
                    </div>
                  ) : (
                    <>
                      <p className="text-sm font-medium text-foreground">{p.name}</p>
                      <p className="text-xs text-muted-foreground">{p.id} · {p.empresa}</p>
                    </>
                  )}
                  <div className="flex items-center gap-2 mt-1">
                    <button onClick={() => setEditingProy({ id: p.id, empresa: p.empresa, newName: p.name })} className="text-xs text-primary px-2 py-0.5 rounded-md bg-primary/5 hover:bg-primary/10">✏️</button>
                    <select value={p.status} onChange={ev => onChangeStatus(p.id, p.empresa, ev.target.value)} className="text-xs border rounded-md px-1.5 py-0.5 bg-background focus:outline-none focus:ring-2 focus:ring-primary">{ALL_STATUSES.map(s => <option key={s}>{s}</option>)}</select>
                    <button onClick={() => onToggleProyecto(p.id, p.empresa)} className={`text-xs px-2 py-0.5 rounded-md font-medium transition ${p.active !== false ? "bg-success/10 text-success hover:bg-destructive/10 hover:text-destructive" : "bg-destructive/10 text-destructive hover:bg-success/10 hover:text-success"}`}>{p.active !== false ? "Activo" : "Inactivo"}</button>
                  </div>
                </div>
                <button onClick={() => onDeleteProyecto(p.id, p.empresa)} className="text-muted-foreground/40 hover:text-destructive text-xl leading-none ml-2">×</button>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

// ── HomeScreen ──

function HomeScreen({ isViewer, isResponsableOnly, subordinateIds, todayH, weekH, entries, todayMine, userId, onDelete, showDashboard }: {
  isViewer: boolean; isResponsableOnly: boolean; subordinateIds: number[]; todayH: number; weekH: number; entries: TimeEntry[]; todayMine: TimeEntry[];
  userId: number; onDelete: (id: number) => void; showDashboard: boolean;
}) {
  const todayEntries = entries.filter(e => e.date === TODAY);
  const visibleEntries = isResponsableOnly ? entries.filter(e => subordinateIds.includes(e.userId) || e.userId === userId) : entries;
  const visibleToday = visibleEntries.filter(e => e.date === TODAY);
  const show = isViewer ? visibleEntries.slice(0, 8) : todayMine;
  return (
    <div className="p-4 space-y-4">
      {showDashboard && (
        <div className="grid grid-cols-2 gap-3">
          {([["Hoy", todayH, 8, "bg-primary"], ["Semana", weekH, 40, "bg-success"]] as [string, number, number, string][]).map(([l, v, m, c]) => (
            <div key={l} className="bg-card rounded-xl p-4 border">
              <p className="text-xs text-muted-foreground">{l}</p>
              <p className="text-2xl font-bold tabular-nums text-foreground">{fmtH(v)}</p>
              <div className="mt-2 h-1.5 bg-muted rounded-full overflow-hidden"><div className={`h-full ${c} rounded-full`} style={{ width: `${Math.min(100, v / m * 100)}%` }} /></div>
              <p className="text-xs text-muted-foreground mt-1">de {fmtH(m)}</p>
            </div>
          ))}
        </div>
      )}
      {isViewer && (
        <div className="bg-card rounded-xl border p-4">
          <p className="text-xs font-semibold text-muted-foreground uppercase mb-3">📊 Resumen grupo hoy</p>
          <div className="grid grid-cols-3 gap-3 text-center">
          {([["Registros", String(visibleToday.length)], ["Tiempo", fmtH(visibleToday.reduce((s, e) => s + e.hours, 0))], ["Empleados", String(new Set(visibleToday.map(e => e.userId)).size)]] as [string, string][]).map(([l, v]) => (
              <div key={l}><p className="text-xl font-bold tabular-nums text-foreground">{v}</p><p className="text-xs text-muted-foreground">{l}</p></div>
            ))}
          </div>
        </div>
      )}
      <div className="bg-card rounded-xl border p-4">
        <p className="text-xs font-semibold text-muted-foreground uppercase mb-3">{isViewer ? "Últimas imputaciones" : "Tareas de hoy"}</p>
        {show.length === 0
          ? <p className="text-sm text-muted-foreground text-center py-4">Sin imputaciones</p>
          : <div className="space-y-2">{show.map(e => <EntryCard key={e.id} e={e} showUser={isViewer} canDelete={e.userId === userId} onDelete={onDelete} />)}</div>
        }
      </div>
    </div>
  );
}

// ── HistorialScreen ──

function HistorialScreen({ isViewer, isResponsableOnly, subordinateIds, entries, myEntries, userId, onDelete }: {
  isViewer: boolean; isResponsableOnly: boolean; subordinateIds: number[]; entries: TimeEntry[]; myEntries: TimeEntry[]; userId: number; onDelete: (id: number) => void;
}) {
  const visibleEntries = isResponsableOnly ? entries.filter(e => subordinateIds.includes(e.userId) || e.userId === userId) : entries;
  const show = isViewer ? visibleEntries : myEntries;
  const byDate: Record<string, TimeEntry[]> = {};
  show.forEach(e => { if (!byDate[e.date]) byDate[e.date] = []; byDate[e.date].push(e); });
  const sorted = Object.entries(byDate).sort((a, b) => b[0].localeCompare(a[0]));
  return (
    <div className="p-4 space-y-3">
      <h2 className="font-bold text-foreground text-lg">Historial</h2>
      {show.length === 0
        ? <p className="text-sm text-muted-foreground text-center py-8">Sin imputaciones</p>
        : sorted.map(([date, es]) => (
          <div key={date} className="bg-card rounded-xl border p-4">
            <div className="flex justify-between items-center mb-3">
              <p className="text-xs font-semibold text-muted-foreground">{date === TODAY ? "Hoy" : date}</p>
              <Chip label={fmtH(es.reduce((s, e) => s + e.hours, 0))} />
            </div>
            <div className="space-y-2">{es.map(e => <EntryCard key={e.id} e={e} showUser={isViewer} canDelete={e.userId === userId} onDelete={onDelete} />)}</div>
          </div>
        ))
      }
    </div>
  );
}

// ═══════════════════════════════════════════════
// ── MAIN PAGE COMPONENT ──
// ═══════════════════════════════════════════════

const TempoApp = () => {
  const [user, setUser] = useState<AppUser | null>(null);
  const [users, setUsers] = useState<AppUser[]>(() => sload<AppUser[]>("users_data") || INITIAL_USERS);
  const [empresas, setEmpresas] = useState<Record<string, string[]>>(() => sload<Record<string, string[]>>("empresas_data") || EMPRESAS_INIT);
  const [proyectos, setProyectos] = useState<Record<string, Proyecto[]>>(() => {
    const emp = sload<Record<string, string[]>>("empresas_data") || EMPRESAS_INIT;
    const migrationKey = "proyectos_migrated_v2";
    if (!localStorage.getItem(migrationKey)) {
      // Clear old default project data and regenerate with correct statuses
      localStorage.removeItem("proyectos_data");
      localStorage.setItem(migrationKey, "1");
      const fresh = buildInitialProyectos(emp);
      ssave("proyectos_data", fresh);
      return fresh;
    }
    return sload<Record<string, Proyecto[]>>("proyectos_data") || buildInitialProyectos(emp);
  });
  const [empresasMeta, setEmpresasMeta] = useState<Record<string, { active: boolean }>>(() => {
    const emp = sload<Record<string, string[]>>("empresas_data") || EMPRESAS_INIT;
    return sload<Record<string, { active: boolean }>>("empresas_meta") || buildEmpresasMeta(emp);
  });
  const [pcts, setPcts] = useState<{ ramas: Record<string, Record<string, number>>; empresas: Record<string, Record<string, number>> }>(() => sload<any>("pcts_data") || { ramas: {}, empresas: {} });
  const [entries, setEntries] = useState<TimeEntry[]>([]);
  const [recents, setRecents] = useState<RecentEntry[]>([]);
  const [screen, setScreen] = useState("home");
  const [toast, setToast] = useState<{ msg: string; type: string } | null>(null);
  const [editingUser, setEditingUser] = useState<AppUser | null>(null);
  const [adminTab, setAdminTab] = useState("users");
  const [showBulkImport, setShowBulkImport] = useState(false);
  const [step, setStep] = useState(0);
  const [selDate, setSelDate] = useState(TODAY);
  const [selTask, setSelTask] = useState("");
  const [selRama, setSelRama] = useState<string | null>(null);
  const [selEmpresa, setSelEmpresa] = useState<string | null>(null);
  const [selProy, setSelProy] = useState<Proyecto | null>(null);
  const [selHours, setSelHours] = useState(0);
  const [notes, setNotes] = useState("");
  const [bulkMode, setBulkMode] = useState(false);
  const [multiSelRamaMode, setMultiSelRamaMode] = useState(false);
  const [selectedRamas, setSelectedRamas] = useState<string[]>([]);
  const [multiSelEmpMode, setMultiSelEmpMode] = useState(false);
  const [multiSelProyMode, setMultiSelProyMode] = useState(false);
  const [selectedEmpresas, setSelectedEmpresas] = useState<string[]>([]);
  const [selectedProyectos, setSelectedProyectos] = useState<{ proyecto: Proyecto; empresa: string; rama: string }[]>([]);

  useEffect(() => {
    // Clear old entries on first load
    ssave("entries_all", []);
  }, []);

  useEffect(() => {
    if (user) {
      const r = sload<RecentEntry[]>(`recents_${user.id}`) || [];
      setRecents(r);
      setSelTask((DEPT_TASKS[user.dept] || DEPT_TASKS.GENERAL)[0] || "");
    }
  }, [user]);

  function showToast(msg: string, type?: string) { setToast({ msg, type: type || "ok" }); setTimeout(() => setToast(null), 2500); }

  function startAdd() {
    setStep(0); setSelRama(null); setSelEmpresa(null); setSelProy(null); setSelHours(0); setNotes(""); setBulkMode(false); setSelDate(TODAY);
    setMultiSelRamaMode(false); setSelectedRamas([]); setMultiSelEmpMode(false); setMultiSelProyMode(false); setSelectedEmpresas([]); setSelectedProyectos([]);
    if (user) setSelTask((DEPT_TASKS[user.dept] || DEPT_TASKS.GENERAL)[0] || "");
    setStep(0); setScreen("add");
  }

  function computeBulkEntries(empresa: string, rama: string, task: string, hours: number, date: string, notesVal: string) {
    const proys = (proyectos[empresa] || []).filter(p => p.active !== false);
    if (!proys.length) return [];
    const sp = pcts?.empresas?.[empresa];
    const ts = hToSec(hours);
    return proys.map((p, i) => {
      const sec = sp && sp[p.id] != null ? ts * (sp[p.id] / 100) : ts / proys.length;
      const pctVal = sp && sp[p.id] != null ? sp[p.id] : 100 / proys.length;
      return { id: Date.now() + i, userId: user!.id, userName: user!.name, dept: user!.dept, date, rama, empresa, proyecto: p, task, hours: secToH(sec), notes: notesVal, bulk: true, bulkTotal: hours, bulkCount: proys.length, pct: pctVal } as TimeEntry;
    });
  }

  function saveEntry() {
    if (!user || !selTask || selHours <= 0) return;

    // Multi-select empresas mode: use selected projects from those empresas
    if (multiSelEmpMode && selectedProyectos.length > 0) {
      const perProy = selHours / selectedProyectos.length;
      const newEs: TimeEntry[] = selectedProyectos.map((pp, i) => ({
        id: Date.now() + i, userId: user.id, userName: user.name, dept: user.dept, date: selDate,
        rama: pp.rama, empresa: pp.empresa, proyecto: pp.proyecto, task: selTask, hours: perProy,
        notes, bulk: true, bulkTotal: selHours, bulkCount: selectedProyectos.length,
      }));
      const all = [...newEs, ...entries];
      setEntries(all); ssave("entries_all", all);
      showToast(`✓ ${newEs.length} proyectos guardados (${selectedEmpresas.length} empresas)`);
      setScreen("home"); return;
    }

    // Multi-select projects mode: divide time across selected projects
    if (multiSelProyMode && selectedProyectos.length > 0) {
      const perProy = selHours / selectedProyectos.length;
      const newEs: TimeEntry[] = selectedProyectos.map((pp, i) => ({
        id: Date.now() + i, userId: user.id, userName: user.name, dept: user.dept, date: selDate,
        rama: pp.rama, empresa: pp.empresa, proyecto: pp.proyecto, task: selTask, hours: perProy,
        notes, bulk: true, bulkTotal: selHours, bulkCount: selectedProyectos.length,
      }));
      const all = [...newEs, ...entries];
      setEntries(all); ssave("entries_all", all);
      showToast(`✓ ${newEs.length} proyectos guardados`);
      setScreen("home"); return;
    }

    if (!selRama || !selEmpresa) return;

    if (bulkMode) {
      const newEs = computeBulkEntries(selEmpresa, selRama, selTask, selHours, selDate, notes);
      if (!newEs.length) return;
      const all = [...newEs, ...entries];
      setEntries(all); ssave("entries_all", all);
      showToast(`✓ ${newEs.length} proyectos guardados`);
    } else {
      if (!selProy) return;
      const entry: TimeEntry = { id: Date.now(), userId: user.id, userName: user.name, dept: user.dept, date: selDate, rama: selRama, empresa: selEmpresa, proyecto: selProy, task: selTask, hours: selHours, notes, bulk: false };
      const all = [entry, ...entries];
      setEntries(all); ssave("entries_all", all);
      const key = `${selRama}||${selEmpresa}||${selProy.id}`;
      const rMap: Record<string, RecentEntry> = {};
      recents.forEach(r => { rMap[r.key] = r; });
      rMap[key] = { key, rama: selRama, empresa: selEmpresa, proyecto: selProy, count: ((rMap[key] && rMap[key].count) || 0) + 1 };
      const nr = Object.values(rMap).sort((a, b) => b.count - a.count).slice(0, 5);
      setRecents(nr); ssave(`recents_${user.id}`, nr);
      showToast("Imputación guardada ✓");
    }
    setScreen("home");
  }

  function deleteEntry(id: number) { const upd = entries.filter(e => e.id !== id); setEntries(upd); ssave("entries_all", upd); showToast("Eliminada", "warn"); }
  function saveUser(u: AppUser) {
    const exists = users.find(x => x.id === u.id);
    const upd = exists ? users.map(x => x.id === u.id ? u : x) : [...users, u];
    setUsers(upd); ssave("users_data", upd);
    if (user && user.id === u.id) setUser(u);
    setEditingUser(null);
    showToast(exists ? "Usuario actualizado ✓" : "Usuario creado ✓");
  }
  function bulkImportUsers(newUsers: AppUser[]) {
    const upd = [...users, ...newUsers];
    setUsers(upd); ssave("users_data", upd);
    setShowBulkImport(false);
    showToast(`${newUsers.length} usuarios importados ✓`);
  }
  function saveEmpresa({ name, rama }: { name: string; rama: string }) { if (!name.trim()) return; const upd = { ...empresas, [rama]: [...(empresas[rama] || []), name] }; const mu = { ...empresasMeta, [name]: { active: true } }; setEmpresas(upd); setEmpresasMeta(mu); ssave("empresas_data", upd); ssave("empresas_meta", mu); showToast(`"${name}" creada ✓`); }
  function deleteEmpresa(name: string, rama: string) { const upd = { ...empresas, [rama]: (empresas[rama] || []).filter(e => e !== name) }; setEmpresas(upd); ssave("empresas_data", upd); showToast("Empresa eliminada", "warn"); }
  function saveProyecto({ name, empresa, status, assignedDepts, assignedUserIds }: { name: string; empresa: string; status: string; assignedDepts?: string[]; assignedUserIds?: number[] }) {
    if (!name.trim() || !empresa) return;
    const rama = Object.entries(empresas).find(([_, emps]) => emps.includes(empresa))?.[0] || "";
    const code = rama.slice(0, 3).toUpperCase();
    const newId = `${code}-${String(Date.now()).slice(-4)}`;
    const upd = { ...proyectos, [empresa]: [...(proyectos[empresa] || []), { id: newId, name, status, active: true }] };
    setProyectos(upd); ssave("proyectos_data", upd);
    // Auto-assign to users who have allowedProyectos for this empresa (add new project to their list)
    // Also assign to users in selected depts or explicitly selected users
    let updUsers = [...users];
    let changed = false;
    updUsers = updUsers.map(u => {
      const hasEmpresa = u.access.type === "empresas" && (u.access.empresas || []).includes(empresa);
      if (!hasEmpresa) return u;
      // If user has no allowedProyectos restriction, they see all projects automatically — no change needed
      if (!u.allowedProyectos || u.allowedProyectos.length === 0) return u;
      // User has restricted projects: auto-add if they already have ALL existing projects of this empresa
      const existingEmpProyIds = (proyectos[empresa] || []).map(p => p.id);
      const hasAll = existingEmpProyIds.every(pid => u.allowedProyectos!.includes(pid));
      // Or if user matches assigned dept/userId
      const matchesDept = assignedDepts && assignedDepts.includes(u.dept);
      const matchesUser = assignedUserIds && assignedUserIds.includes(u.id);
      if (hasAll || matchesDept || matchesUser) {
        changed = true;
        return { ...u, allowedProyectos: [...u.allowedProyectos, newId] };
      }
      return u;
    });
    if (changed) { setUsers(updUsers); ssave("users_data", updUsers); }
    showToast(`"${name}" creado ✓`);
  }
  function deleteProyecto(id: string, empresa: string) { const upd = { ...proyectos, [empresa]: (proyectos[empresa] || []).filter(p => p.id !== id) }; setProyectos(upd); ssave("proyectos_data", upd); showToast("Proyecto eliminado", "warn"); }
  function toggleEmpresa(name: string) { const upd = { ...empresasMeta, [name]: { ...(empresasMeta[name] || {}), active: !(empresasMeta[name]?.active !== false) } }; setEmpresasMeta(upd); ssave("empresas_meta", upd); }
  function toggleProyecto(id: string, empresa: string) { const upd = { ...proyectos, [empresa]: (proyectos[empresa] || []).map(p => p.id === id ? { ...p, active: p.active === false } : p) }; setProyectos(upd); ssave("proyectos_data", upd); }
  function editEmpresa(oldName: string, newName: string, rama: string) {
    if (!newName.trim()) return;
    if (oldName === newName) { showToast("Sin cambios"); return; }
    const upd = { ...empresas, [rama]: (empresas[rama] || []).map(e => e === oldName ? newName : e) };
    setEmpresas(upd); ssave("empresas_data", upd);
    const mu = { ...empresasMeta }; mu[newName] = mu[oldName] || { active: true }; delete mu[oldName]; setEmpresasMeta(mu); ssave("empresas_meta", mu);
    const up = { ...proyectos }; if (up[oldName]) { up[newName] = up[oldName]; delete up[oldName]; } setProyectos(up); ssave("proyectos_data", up);
    const ue = users.map(u => ({ ...u, empresa: u.empresa === oldName ? newName : u.empresa, access: { ...u.access, empresas: u.access.empresas?.map(e => e === oldName ? newName : e) } }));
    setUsers(ue); ssave("users_data", ue);
    if (user && user.empresa === oldName) setUser({ ...user, empresa: newName });
    showToast("Empresa renombrada ✓");
  }
  function editProyecto(id: string, empresa: string, newName: string) {
    if (!newName.trim()) return;
    const upd = { ...proyectos, [empresa]: (proyectos[empresa] || []).map(p => p.id === id ? { ...p, name: newName } : p) };
    setProyectos(upd); ssave("proyectos_data", upd);
    showToast("Proyecto renombrado ✓");
  }
  function changeStatus(id: string, empresa: string, status: string) {
    const upd = { ...proyectos, [empresa]: (proyectos[empresa] || []).map(p => p.id === id ? { ...p, status } : p) };
    setProyectos(upd); ssave("proyectos_data", upd);
    // Propagate status change to existing time entries so reports reflect the update
    const updatedEntries = entries.map(e => {
      if (e.proyecto && typeof e.proyecto === "object" && e.proyecto.id === id) {
        return { ...e, proyecto: { ...e.proyecto, status } };
      }
      return e;
    });
    setEntries(updatedEntries); ssave("entries_data", updatedEntries);
    showToast("Estado actualizado ✓");
  }
  function savePcts(newPcts: any) { setPcts(newPcts); ssave("pcts_data", newPcts); showToast("Porcentajes guardados ✓"); }

  const myEntries = entries.filter(e => e.userId === (user && user.id));
  const todayMine = myEntries.filter(e => e.date === TODAY);
  const todayH = todayMine.reduce((s, e) => s + e.hours, 0);
  const weekH = myEntries.filter(e => e.date >= weekStart()).reduce((s, e) => s + e.hours, 0);
  const missing = Math.max(0, 8 - todayH);
  const isViewer = user ? ["admin", "rrhh", "rama", "responsable"].includes(user.role) : false;
  const subordinateIds = user ? getSubordinateIds(user.id, users) : [];
  const isResponsableOnly = user?.role === "responsable";
  const bulkN = (proyectos[selEmpresa || ""] || []).filter(p => p.active !== false).length;
  const isMultiMode = multiSelRamaMode || multiSelEmpMode || multiSelProyMode;
  const multiTotalProys = selectedProyectos.length;
  const wizardSteps = bulkMode ? ["Tarea", "Rama", "Empresa", "Tiempo"]
    : multiSelRamaMode ? ["Tarea", "Ramas", "Empresas", "Proyectos", "Tiempo"]
    : multiSelEmpMode ? ["Tarea", "Rama", "Empresas", "Proyectos", "Tiempo"]
    : multiSelProyMode ? ["Tarea", "Rama", "Empresa", "Proyectos", "Tiempo"]
    : ["Tarea", "Rama", "Empresa", "Proyecto", "Tiempo"];
  const timeStep = bulkMode ? 3 : 4;
  // Check if user has multi access
  const userHasMultiRamas = user ? getRamasForUser(user, empresas).length > 1 : false;
  const userHasMultiEmpresas = user ? (user.access.type === "all" || user.access.type === "rama" || ((user.access.empresas || []).length > 1)) : false;
  const userHasMultiProyectos = selEmpresa ? (proyectos[selEmpresa] || []).filter(p => p.active !== false).length > 1 : false;

  const bulkPreview = useMemo(() => {
    if (!selEmpresa || !selHours || selHours <= 0) return [];
    const proys = (proyectos[selEmpresa] || []).filter(p => p.active !== false);
    const sp = pcts?.empresas?.[selEmpresa];
    const ts = hToSec(selHours);
    return proys.map(p => {
      const sec = sp && sp[p.id] != null ? ts * (sp[p.id] / 100) : ts / proys.length;
      const pctVal = sp && sp[p.id] != null ? sp[p.id] : 100 / proys.length;
      return { name: p.name, id: p.id, sec, pct: pctVal };
    });
  }, [selEmpresa, selHours, proyectos, pcts]);

  if (!user) return <LoginScreen users={users} onLogin={u => { setUser(u); setScreen("home"); }} />;

  const navItems = [
    { id: "home", icon: "🏠", label: "Inicio" },
    { id: "add", icon: "＋", label: "Imputar", action: startAdd },
    { id: "historial", icon: "📋", label: "Historial" },
    ...(isViewer ? [{ id: "reporting", icon: "📊", label: "Informes" }] : []),
    ...(user.role === "admin" ? [{ id: "admin", icon: "⚙️", label: "Admin" }] : []),
  ];

  return (
    <div className="min-h-screen bg-background flex flex-col max-w-md mx-auto relative">
      {showBulkImport && <BulkUserImport existingUsers={users} empresas={empresas} proyectos={proyectos} onImport={bulkImportUsers} onClose={() => setShowBulkImport(false)} />}
      {editingUser && <UserEditor editUser={editingUser} onSave={saveUser} onCancel={() => setEditingUser(null)} allEmpresas={empresas} allUsers={users} allProyectos={proyectos} isNew={!users.find(x => x.id === editingUser.id)} />}
      {toast && <div className={`fixed top-4 left-1/2 -translate-x-1/2 z-40 px-4 py-2 rounded-lg text-sm font-semibold shadow-lg ${toast.type === "warn" ? "bg-warning text-warning-foreground" : "bg-foreground text-background"}`}>{toast.msg}</div>}

      <div className="bg-card border-b px-4 py-3 flex items-center justify-between sticky top-0 z-10">
        <div>
          <div className="flex items-center gap-2"><p className="font-semibold text-foreground text-sm">{user.name}</p><Chip label={ROLE_LABELS[user.role]} color={ROLE_COLORS[user.role]} /></div>
          <p className="text-xs text-muted-foreground">{user.code ? `${user.code} · ` : ""}{user.dept}</p>
        </div>
        <div className="flex gap-2 items-center">
          {missing > 0 && screen === "home" && <Chip label={`⚠ Faltan ${fmtH(missing)}`} color="bg-destructive/10 text-destructive" />}
          <button onClick={() => setUser(null)} className="text-xs text-muted-foreground hover:text-foreground">Salir</button>
        </div>
      </div>

      <div className="flex-1 overflow-y-auto pb-24">
        {screen === "home" && <HomeScreen isViewer={isViewer} isResponsableOnly={isResponsableOnly} subordinateIds={subordinateIds} todayH={todayH} weekH={weekH} entries={entries} todayMine={todayMine} userId={user.id} onDelete={deleteEntry} showDashboard={user.showDashboard !== false} />}

        {screen === "add" && (
          <div>
            <Steps current={step} steps={wizardSteps} />
            <div className="p-4 space-y-4">
              <div className="bg-card rounded-lg border px-4 py-3 flex items-center justify-between">
                <span className="text-sm font-medium text-foreground">📅 Fecha de imputación</span>
                <input type="date" value={selDate} onChange={e => setSelDate(e.target.value)} className="border rounded-md px-2 py-1 text-sm bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
              </div>
              {step === 0 && (
                <div className="space-y-3">
                  <h2 className="font-bold text-foreground text-lg">Selecciona la tarea</h2>
                  <div className="grid grid-cols-2 gap-2">
                    {(DEPT_TASKS[user.dept] || DEPT_TASKS.GENERAL).map(t => (
                      <button key={t} onClick={() => { setSelTask(t); setStep(1); }} className={`text-left px-3 py-3 rounded-lg border text-xs font-medium transition ${selTask === t ? "bg-primary text-primary-foreground border-primary" : "bg-card text-foreground border-border hover:border-primary/30 hover:bg-primary/5"}`}>{t}</button>
                    ))}
                  </div>
                </div>
              )}
              {step === 1 && (
                <>
                  {userHasMultiRamas && (
                    <div className="flex items-center justify-between p-3 bg-card rounded-lg border">
                      <div><p className="text-sm font-medium text-foreground">📋 Selección múltiple</p><p className="text-xs text-muted-foreground">Selecciona varias ramas y divide el tiempo</p></div>
                      <button onClick={() => { setMultiSelRamaMode(v => !v); setSelectedRamas([]); setMultiSelEmpMode(false); setSelectedEmpresas([]); }} className={`w-12 h-6 rounded-full transition-colors relative ${multiSelRamaMode ? "bg-primary" : "bg-muted"}`}><div className={`w-5 h-5 bg-card rounded-full shadow absolute top-0.5 transition-all ${multiSelRamaMode ? "left-6" : "left-0.5"}`} /></button>
                    </div>
                  )}
                  {multiSelRamaMode ? (
                    <div className="space-y-3">
                      <div><BackBtn label={selTask} onClick={() => setStep(0)} /><h2 className="font-bold text-foreground text-lg">Selecciona ramas</h2><p className="text-xs text-muted-foreground">{selectedRamas.length} seleccionada(s)</p></div>
                      <div className="space-y-2">
                        {getRamasForUser(user, empresas).map(r => {
                          const sel = selectedRamas.includes(r);
                          const empCount = getEmpresasForUser(user, r, empresas).filter(e => empresasMeta[e]?.active !== false).length;
                          return (
                            <button key={r} onClick={() => setSelectedRamas(prev => sel ? prev.filter(x => x !== r) : [...prev, r])} className={`w-full flex items-center justify-between px-4 py-4 rounded-lg border transition ${sel ? "bg-primary/10 border-primary/30 text-primary" : "bg-card border-border hover:border-primary/40 hover:bg-primary/5"}`}>
                              <span className="font-medium">{sel ? "✓ " : ""}{r}</span>
                              <span className="text-xs text-muted-foreground">{empCount} empresas</span>
                            </button>
                          );
                        })}
                      </div>
                      {selectedRamas.length > 0 && (
                        <button onClick={() => { setSelectedEmpresas([]); setSelectedProyectos([]); setMultiSelEmpMode(true); setStep(2); }} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">
                          Continuar con {selectedRamas.length} rama(s) →
                        </button>
                      )}
                    </div>
                  ) : (
                    <StepRama curUser={user} empresas={empresas} selTask={selTask} setSelRama={setSelRama} setStep={setStep} />
                  )}
                </>
              )}
              {step === 2 && (selRama || multiSelRamaMode) && (
                <>
                  {/* Multi-select toggle for empresas (only when NOT coming from multi-rama) */}
                  {!multiSelRamaMode && userHasMultiEmpresas && !bulkMode && (
                    <div className="flex items-center justify-between p-3 bg-card rounded-lg border">
                      <div><p className="text-sm font-medium text-foreground">📋 Selección múltiple</p><p className="text-xs text-muted-foreground">Selecciona varias empresas y divide el tiempo</p></div>
                      <button onClick={() => { setMultiSelEmpMode(v => !v); setSelectedEmpresas([]); }} className={`w-12 h-6 rounded-full transition-colors relative ${multiSelEmpMode ? "bg-primary" : "bg-muted"}`}><div className={`w-5 h-5 bg-card rounded-full shadow absolute top-0.5 transition-all ${multiSelEmpMode ? "left-6" : "left-0.5"}`} /></button>
                    </div>
                  )}
                  {(multiSelEmpMode || multiSelRamaMode) ? (
                    <div className="space-y-3">
                      <div><BackBtn label={multiSelRamaMode ? `${selectedRamas.length} rama(s)` : (selRama || "")} onClick={() => setStep(1)} /><h2 className="font-bold text-foreground text-lg">Selecciona empresas</h2><p className="text-xs text-muted-foreground">{selectedEmpresas.length} seleccionada(s)</p></div>
                      <div className="space-y-2 max-h-72 overflow-y-auto">
                        {(multiSelRamaMode ? selectedRamas : [selRama!]).flatMap(r => getEmpresasForUser(user, r, empresas)).filter(e => empresasMeta[e]?.active !== false).map(e => {
                          const sel = selectedEmpresas.includes(e);
                          const ap = (proyectos[e] || []).filter(p => p.active !== false).length;
                          return (
                            <button key={e} onClick={() => setSelectedEmpresas(prev => sel ? prev.filter(x => x !== e) : [...prev, e])} className={`w-full text-left px-4 py-3 rounded-lg border transition ${sel ? "bg-primary/10 border-primary/30 text-primary" : "bg-card border-border hover:border-primary/40"}`}>
                              <div className="flex items-center justify-between">
                                <span className="text-sm font-medium">{sel ? "✓ " : ""}{e}</span>
                                <span className="text-xs text-muted-foreground">{ap} proy.</span>
                              </div>
                            </button>
                          );
                        })}
                      </div>
                      {selectedEmpresas.length > 0 && (
                        <button onClick={() => { setSelectedProyectos([]); setStep(3); }} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">
                          Continuar con {selectedEmpresas.length} empresa(s) →
                        </button>
                      )}
                    </div>
                  ) : (
                    <StepEmpresa curUser={user} empresas={empresas} empresasMeta={empresasMeta} proyectos={proyectos} selRama={selRama!} recents={recents} timeStep={timeStep} setSelEmpresa={setSelEmpresa} setBulkMode={setBulkMode} setSelProy={setSelProy as any} setStep={setStep} />
                  )}
                </>
              )}
              {step === 3 && !bulkMode && (
                <div className="space-y-3">
                  <div>
                    <BackBtn label={multiSelEmpMode ? `${selectedEmpresas.length} empresas` : (selEmpresa || "Empresa")} onClick={() => setStep(2)} />
                    <h2 className="font-bold text-foreground text-lg">Selecciona {multiSelEmpMode || multiSelProyMode ? "los proyectos" : "el proyecto"}</h2>
                  </div>
                  {/* Multi-select toggle for projects (only when single empresa) */}
                  {!multiSelEmpMode && userHasMultiProyectos && (
                    <div className="flex items-center justify-between p-3 bg-card rounded-lg border">
                      <div><p className="text-sm font-medium text-foreground">📋 Selección múltiple</p><p className="text-xs text-muted-foreground">Selecciona varios proyectos y divide el tiempo</p></div>
                      <button onClick={() => { setMultiSelProyMode(v => !v); setSelectedProyectos([]); }} className={`w-12 h-6 rounded-full transition-colors relative ${multiSelProyMode ? "bg-primary" : "bg-muted"}`}><div className={`w-5 h-5 bg-card rounded-full shadow absolute top-0.5 transition-all ${multiSelProyMode ? "left-6" : "left-0.5"}`} /></button>
                    </div>
                  )}
                  {(multiSelEmpMode || multiSelProyMode) ? (
                    <div className="space-y-2">
                      <p className="text-xs text-muted-foreground">{selectedProyectos.length} proyecto(s) seleccionado(s)</p>
                      {multiSelEmpMode && selectedEmpresas.length > 1 && (
                        <div className="flex gap-2">
                          <button onClick={() => {
                            const all: { proyecto: Proyecto; empresa: string; rama: string }[] = [];
                            selectedEmpresas.forEach(emp => {
                              const rama = Object.entries(empresas).find(([_, emps]) => emps.includes(emp))?.[0] || selRama || "";
                              (proyectos[emp] || []).filter(p => p.active !== false).forEach(p => all.push({ proyecto: p, empresa: emp, rama }));
                            });
                            setSelectedProyectos(all);
                          }} className="text-xs text-primary px-2 py-1 rounded-md bg-primary/5 hover:bg-primary/10">Seleccionar todos</button>
                          <button onClick={() => setSelectedProyectos([])} className="text-xs text-muted-foreground px-2 py-1 rounded-md bg-muted/50 hover:bg-muted">Limpiar</button>
                        </div>
                      )}
                      <div className="space-y-2 max-h-72 overflow-y-auto">
                        {(multiSelEmpMode ? selectedEmpresas : [selEmpresa || ""]).map(emp => {
                          const rama = Object.entries(empresas).find(([_, emps]) => emps.includes(emp))?.[0] || selRama || "";
                          const empProys = (proyectos[emp] || []).filter(p => p.active !== false);
                          if (!empProys.length) return null;
                          return (
                            <div key={emp}>
                              {multiSelEmpMode && <p className="text-xs font-semibold text-muted-foreground uppercase mt-2 mb-1">🏢 {emp}</p>}
                              {empProys.map(p => {
                                const sel = selectedProyectos.some(sp => sp.proyecto.id === p.id && sp.empresa === emp);
                                return (
                                  <button key={`${emp}-${p.id}`} onClick={() => setSelectedProyectos(prev => sel ? prev.filter(x => !(x.proyecto.id === p.id && x.empresa === emp)) : [...prev, { proyecto: p, empresa: emp, rama }])} className={`w-full text-left px-4 py-3 rounded-lg border transition mb-1 ${sel ? "bg-primary/10 border-primary/30" : "bg-card border-border hover:border-primary/40"}`}>
                                    <div className="flex items-center justify-between">
                                      <div><p className={`text-sm font-medium ${sel ? "text-primary" : "text-foreground"}`}>{sel ? "✓ " : ""}{p.name}</p><p className="text-xs text-muted-foreground">{p.id}</p></div>
                                      <span className={`text-xs px-2 py-0.5 rounded-full font-medium ${STATUS_COLORS[p.status] || ""}`}>{p.status}</span>
                                    </div>
                                  </button>
                                );
                              })}
                            </div>
                          );
                        })}
                      </div>
                      {selectedProyectos.length > 0 && (
                        <button onClick={() => setStep(4)} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">
                          Continuar con {selectedProyectos.length} proyecto(s) →
                        </button>
                      )}
                    </div>
                  ) : (
                    <ProyectoPicker proyectos={user.allowedProyectos && user.allowedProyectos.length > 0 ? Object.fromEntries(Object.entries(proyectos).map(([emp, ps]) => [emp, ps.filter(p => user.allowedProyectos!.includes(p.id))])) : proyectos} selEmpresa={selEmpresa || ""} onSelect={p => { setSelProy(p); setStep(4); }} />
                  )}
                </div>
              )}
              {step === timeStep && (
                <div className="space-y-4">
                  <div>
                    <BackBtn label={multiSelEmpMode ? `${selectedEmpresas.length} empresas` : multiSelProyMode ? `${selectedProyectos.length} proyectos` : bulkMode ? (selEmpresa || "Empresa") : (selProy?.name || "Proyecto")} onClick={() => setStep(multiSelEmpMode ? 2 : multiSelProyMode ? 3 : bulkMode ? 2 : 3)} />
                    <h2 className="font-bold text-foreground text-lg">Tiempo dedicado</h2>
                    {bulkMode && <p className="text-sm text-success font-medium mt-1">Se repartirá entre {bulkN} proyectos según los % configurados</p>}
                    {multiSelEmpMode && <p className="text-sm text-primary font-medium mt-1">Se repartirá equitativamente entre {multiTotalProys} proyectos de {selectedEmpresas.length} empresa(s)</p>}
                    {multiSelProyMode && <p className="text-sm text-primary font-medium mt-1">Se repartirá equitativamente entre {selectedProyectos.length} proyectos → {selHours > 0 ? fmtH(selHours / selectedProyectos.length) : "—"} c/u</p>}
                  </div>
                  <TimePicker value={selHours} onChange={setSelHours} />
                  {bulkMode && selHours > 0 && bulkPreview.length > 0 && (
                    <div className="bg-[hsl(var(--tempo-bulk-bg))] border border-[hsl(var(--tempo-bulk-border))] rounded-lg p-3 space-y-2">
                      <p className="text-xs font-semibold text-[hsl(var(--tempo-bulk-fg))] uppercase">Distribución por proyecto</p>
                      {bulkPreview.map(p => (
                        <div key={p.id} className="flex items-center justify-between text-xs">
                          <span className="text-foreground truncate flex-1">{p.name}</span>
                          <span className="text-success font-semibold tabular-nums ml-2 flex-shrink-0">{parseFloat(p.pct.toFixed(2))}% → {secToHMS(Math.floor(p.sec))}</span>
                        </div>
                      ))}
                    </div>
                  )}
                  {(multiSelEmpMode || multiSelProyMode) && selHours > 0 && selectedProyectos.length > 0 && (
                    <div className="bg-primary/5 border border-primary/10 rounded-lg p-3 space-y-2">
                      <p className="text-xs font-semibold text-primary uppercase">Distribución equitativa ({selectedProyectos.length} proyectos)</p>
                      {selectedProyectos.map(pp => (
                        <div key={`${pp.empresa}-${pp.proyecto.id}`} className="flex items-center justify-between text-xs">
                          <span className="text-foreground truncate flex-1">{pp.proyecto.name}{multiSelEmpMode && <span className="text-muted-foreground"> · {pp.empresa.split(" ")[0]}</span>}</span>
                          <span className="text-primary font-semibold tabular-nums ml-2 flex-shrink-0">{fmtH(selHours / selectedProyectos.length)}</span>
                        </div>
                      ))}
                    </div>
                  )}
                  <div className="bg-card rounded-xl border p-4">
                    <p className="text-xs font-semibold text-muted-foreground uppercase mb-2">Notas (opcional)</p>
                    <textarea rows={2} value={notes} onChange={e => setNotes(e.target.value)} placeholder="Breve descripción..." className="w-full border rounded-lg px-3 py-2 text-sm resize-none bg-background focus:outline-none focus:ring-2 focus:ring-primary" />
                  </div>
                  <div className={`rounded-xl p-4 border space-y-1.5 text-sm ${bulkMode ? "bg-[hsl(var(--tempo-bulk-bg))] border-[hsl(var(--tempo-bulk-border))]" : "bg-primary/5 border-primary/10"}`}>
                    <p className={`font-semibold text-xs uppercase mb-2 ${bulkMode ? "text-[hsl(var(--tempo-bulk-fg))]" : "text-primary"}`}>{bulkMode ? "⚡ Resumen masiva" : isMultiMode ? "📋 Resumen multi-selección" : "Resumen"}</p>
                    {[["Fecha", selDate], ["Tarea", selTask], ["Rama", selRama],
                      multiSelEmpMode ? ["Empresas", `${selectedEmpresas.length} seleccionadas`] : ["Empresa", selEmpresa],
                      bulkMode ? ["Proyectos", `${bulkN} activos`] : multiSelEmpMode ? ["Proyectos", `${multiTotalProys} (equitativo)`] : multiSelProyMode ? ["Proyectos", `${selectedProyectos.length} (equitativo)`] : ["Proyecto", selProy?.name],
                      ["Tiempo total", fmtH(selHours)],
                      ...(isMultiMode && selHours > 0 ? [["Tiempo/proyecto", fmtH(selHours / (multiTotalProys || 1))]] : []),
                    ].filter(Boolean).map(entry => {
                      const [l, v] = entry as [string, string | undefined];
                      return (
                        <div key={l} className="flex justify-between gap-2"><span className="text-muted-foreground flex-shrink-0">{l}</span><span className="font-medium text-foreground text-right truncate">{v || "—"}</span></div>
                      );
                    })}
                  </div>
                  <button onClick={saveEntry} disabled={selHours <= 0} className={`w-full text-sm font-bold rounded-lg py-4 transition disabled:opacity-40 ${bulkMode ? "bg-success text-success-foreground hover:bg-success/90" : "bg-primary text-primary-foreground hover:bg-primary/90"}`}>
                    {bulkMode ? `⚡ Guardar ${bulkN} imputaciones` : isMultiMode ? `📋 Guardar ${multiTotalProys} imputaciones` : "Guardar imputación ✓"}
                  </button>
                </div>
              )}
            </div>
          </div>
        )}

        {screen === "historial" && <HistorialScreen isViewer={isViewer} isResponsableOnly={isResponsableOnly} subordinateIds={subordinateIds} entries={entries} myEntries={myEntries} userId={user.id} onDelete={deleteEntry} />}
        {screen === "reporting" && isViewer && <ReportingView entries={entries} user={user} allUsers={users} />}

        {screen === "admin" && user.role === "admin" && (
          <div className="p-4 space-y-4">
            <h2 className="font-bold text-foreground text-lg">Administración</h2>
            <div className="flex gap-2 overflow-x-auto pb-1">
              {([["users", "👥 Usuarios"], ["catalog", "🏢 Catálogo"], ["pcts", "% Distribución"]] as [string, string][]).map(([t, l]) => (
                <button key={t} onClick={() => setAdminTab(t)} className={`px-4 py-2 rounded-lg text-sm font-medium whitespace-nowrap transition flex-shrink-0 ${adminTab === t ? "bg-foreground text-background" : "bg-card border text-muted-foreground hover:border-foreground/30"}`}>{l}</button>
              ))}
            </div>
            {adminTab === "users" && (
              <div className="space-y-3">
                <div className="grid grid-cols-2 gap-2">
                  <button onClick={() => setEditingUser({ id: Date.now(), name: "", code: `EMP${String(users.length + 1).padStart(3, "0")}`, empresa: "", role: "empleado", dept: "GENERAL", password: "1234", bulkImput: false, showDashboard: false, access: { type: "empresas", empresas: [] } })} className="bg-primary/10 text-primary border border-primary/20 rounded-xl py-3 text-sm font-semibold hover:bg-primary/20 transition">＋ Nuevo usuario</button>
                  <button onClick={() => setShowBulkImport(true)} className="bg-success/10 text-success border border-success/20 rounded-xl py-3 text-sm font-semibold hover:bg-success/20 transition">📥 Carga masiva</button>
                </div>
                <div className="bg-card rounded-xl border p-3">
                  <p className="text-xs font-semibold text-muted-foreground uppercase mb-2">📊 Dashboard Hoy/Semana — Control global</p>
                  <div className="grid grid-cols-2 gap-2">
                    <button onClick={() => { const upd = users.map(u => ({ ...u, showDashboard: true })); setUsers(upd); ssave("users_data", upd); if (user) setUser({ ...user, showDashboard: true }); showToast("Dashboard activado para todos ✓"); }} className="py-2 rounded-lg text-xs font-semibold bg-primary/10 text-primary border border-primary/20 hover:bg-primary/20 transition">✓ Activar a todos</button>
                    <button onClick={() => { const upd = users.map(u => ({ ...u, showDashboard: false })); setUsers(upd); ssave("users_data", upd); if (user) setUser({ ...user, showDashboard: false }); showToast("Dashboard desactivado para todos"); }} className="py-2 rounded-lg text-xs font-semibold bg-destructive/10 text-destructive border border-destructive/20 hover:bg-destructive/20 transition">✕ Desactivar a todos</button>
                  </div>
                </div>
                {users.map(u => (
                  <div key={u.id} className="bg-card rounded-xl border p-4 flex items-center justify-between">
                    <div>
                      <div className="flex items-center gap-2 flex-wrap">
                        <p className="text-sm font-semibold text-foreground">{u.name}</p>
                        <Chip label={ROLE_LABELS[u.role]} color={ROLE_COLORS[u.role]} />
                        {u.bulkImput && <span className="text-xs bg-success/10 text-success px-1.5 py-0.5 rounded-full">⚡ masiva</span>}
                        {u.showDashboard && <span className="text-xs bg-primary/10 text-primary px-1.5 py-0.5 rounded-full">📊 dashboard</span>}
                      </div>
                      <p className="text-xs text-muted-foreground mt-0.5">{u.code} · {u.dept} · {u.empresa}</p>
                      {u.responsableId && <p className="text-xs text-primary/70 mt-0.5">👤 Resp: {getResponsableName(u.responsableId, users)}</p>}
                      <p className="text-xs text-muted-foreground/50 mt-0.5">{u.access.type === "all" ? "Acceso total" : u.access.type === "rama" ? `Ramas: ${(u.access.ramas || []).join(", ")}` : `${(u.access.empresas || []).length} empresa(s)`}{u.allowedProyectos && u.allowedProyectos.length > 0 ? ` · ${u.allowedProyectos.length} proyecto(s)` : ""}</p>
                    </div>
                    <div className="ml-3 flex-shrink-0 flex flex-col gap-1">
                      <button onClick={() => setEditingUser(u)} className="text-xs text-primary bg-primary/5 hover:bg-primary/10 px-3 py-1.5 rounded-lg transition">Editar</button>
                      <button onClick={() => setEditingUser({ ...u, id: Date.now(), name: `${u.name} (copia)`, code: `EMP${String(users.length + 1).padStart(3, "0")}`, password: "1234" })} className="text-xs text-muted-foreground bg-muted/50 hover:bg-muted px-3 py-1.5 rounded-lg transition">Clonar</button>
                    </div>
                  </div>
                ))}
              </div>
            )}
            {adminTab === "catalog" && (
              <CatalogManager empresas={empresas} proyectos={proyectos} empresasMeta={empresasMeta} users={users}
                onSaveEmpresa={saveEmpresa} onSaveProyecto={saveProyecto}
                onDeleteEmpresa={deleteEmpresa} onDeleteProyecto={deleteProyecto}
                onToggleEmpresa={toggleEmpresa} onToggleProyecto={toggleProyecto} onChangeStatus={changeStatus}
                onEditEmpresa={editEmpresa} onEditProyecto={editProyecto} />
            )}
            {adminTab === "pcts" && <PctEditor empresas={empresas} proyectos={proyectos} empresasMeta={empresasMeta} pcts={pcts} onSavePcts={savePcts} />}
          </div>
        )}
      </div>

      <div className="fixed bottom-0 left-1/2 -translate-x-1/2 w-full max-w-md bg-card border-t px-2 py-2 flex items-center justify-around z-10">
        {navItems.map(item => (
          <NavBtn key={item.id} icon={item.icon} label={item.label} active={screen === item.id} onClick={'action' in item && item.action ? item.action : () => setScreen(item.id)} />
        ))}
      </div>
    </div>
  );
};

export default TempoApp;
