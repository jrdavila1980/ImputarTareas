// ── Constants and initial data for the time tracking app ──

export const RAMAS = ["Construcción", "Promoción", "Recursos", "Concesiones", "Corporación"];

export const EMPRESAS_INIT: Record<string, string[]> = {
  "Construcción": ["Constructora Norte S.A.", "Edificaciones Sur S.L.", "Obras y Reformas Centro S.A.", "Montajes Industriales S.L.", "Estructuras del Mediterráneo S.A.", "Contratas Reunidas S.L.", "Ingeniería Civil S.A.", "Rehabilitaciones Urbanas S.L.", "Construcciones del Valle S.A.", "Prefabricados del Sur S.L."],
  "Promoción": ["Promotora Residencial S.A.", "Desarrollos Urbanos S.L.", "Viviendas del Mediterráneo S.A.", "Inmuebles Premium S.L.", "Gestión Inmobiliaria Norte S.A.", "Residencial Costera S.L.", "Promociones del Centro S.A.", "Viviendas Asequibles S.L.", "Desarrollos Turísticos S.A.", "Urbanizaciones Integrales S.L."],
  "Recursos": ["Áridos y Materiales S.A.", "Logística de Obra S.L.", "Maquinaria y Equipos S.A.", "Alquiler de Maquinaria S.L.", "Suministros Industriales S.A.", "Transportes Especiales S.L.", "Gestión de Residuos S.A.", "Energía y Medioambiente S.L.", "Canteras del Norte S.A.", "Hormigones y Morteros S.L."],
  "Concesiones": ["Concesiones Viales S.A.", "Gestión de Infraestructuras S.L.", "Servicios Públicos Concesionados S.A.", "Autopistas del Sur S.L.", "Parking y Movilidad S.A.", "Infraestructuras Ferroviarias S.L.", "Gestión Aeroportuaria S.A.", "Puertos y Logística S.L.", "Concesiones Sanitarias S.A.", "Infraestructuras Educativas S.L."],
  "Corporación": ["Holding Corporativo S.A.", "Servicios Centrales S.L.", "Inversiones del Grupo S.A.", "Gestión Patrimonial S.L.", "Asesoría Legal del Grupo S.A.", "Financiera Corporativa S.L.", "Seguros y Riesgos S.A.", "Tecnología del Grupo S.L.", "Comunicación Corporativa S.A.", "Fundación del Grupo S.L."],
};

export const PROY_PREFIXES: Record<string, string[]> = {
  "Construcción": ["Edificio", "Nave Industrial", "Complejo", "Reforma", "Estructura"],
  "Promoción": ["Residencial", "Urbanización", "Torre", "Parque", "Villa"],
  "Recursos": ["Planta", "Cantera", "Almacén", "Centro Logístico", "Depósito"],
  "Concesiones": ["Autopista", "Parking", "Estación", "Terminal", "Vía"],
  "Corporación": ["Proyecto", "Plan", "Iniciativa", "Programa", "Sistema"],
};

export const PROY_SUFIXES = ["Las Encinas", "Azul", "Norte", "Sur", "Central", "Verde", "Alto", "Costa", "Valle", "Plaza", "Parque", "Torre", "Río", "Mar", "Montaña", "Cielo", "Sol", "Luna", "Estrella", "Horizonte"];
export const PROY_STATUSES = ["adjudicada", "adjudicada", "adjudicada", "adjudicada", "adjudicada"];
export const ALL_STATUSES = ["en estudio", "adjudicada", "no adjudicada"];

export const DEPT_TASKS: Record<string, string[]> = {
  COMERCIAL: ["Atención a clientes", "Visitas obra/showroom", "Gestión CRM/leads", "Llamadas y seguimiento", "Preparación documentación", "Elaboración de ofertas", "Seguimiento postventa", "Reunión interna", "Formación", "Tareas administrativas"],
  TÉCNICO: ["Redacción proyecto básico", "Proyecto de ejecución", "Gestión licencias", "Dirección de obra", "Visitas a obra", "Control de calidad", "Cambios de cliente", "Coordinación industriales", "Gestión entrega", "Informes técnicos", "Reunión interna", "Formación"],
  ADMINISTRACIÓN: ["Contabilidad/facturas", "Tesorería y pagos", "Gestión bancaria", "Control costes", "Presupuestos", "Cierre mensual", "Auditoría", "Reunión interna", "Formación", "Tareas administrativas"],
  RRHH: ["Selección", "Onboarding", "Gestión nóminas", "Control horario", "Relaciones laborales", "Formación interna", "Evaluación desempeño", "Reunión interna", "Tareas administrativas"],
  ESTUDIOS: ["Análisis de viabilidad", "Estudio geotécnico", "Preparación de oferta", "Visita técnica", "Mediciones y presupuesto", "Documentación técnica", "Estudio de mercado", "Análisis normativo", "Reunión interna", "Seguimiento licitación", "Revisión de pliego", "Coordinación con industriales"],
  EXPANSIÓN: ["Análisis de suelo", "Estudio urbanístico", "Preparación concurso", "Visita a parcela", "Due diligence", "Negociación", "Estudio financiero", "Documentación legal", "Reunión interna", "Seguimiento concurso", "Análisis competencia", "Valoración de activos"],
  INFORMÁTICA: ["Soporte técnico", "Administración sistemas", "Gestión SAGE 200", "Desarrollo/integraciones", "Ciberseguridad", "Transformación digital", "Reunión interna", "Formación"],
  DIRECCIÓN: ["Planificación estratégica", "Decisiones inversión", "Seguimiento proyectos", "Reuniones inversores", "Relaciones institucionales", "Coordinación interdept.", "Reporting dirección", "Tareas administrativas"],
  GENERAL: ["Reunión general", "Formación obligatoria", "Tareas administrativas", "Coordinación interna"],
};

export const DEPTS = ["COMERCIAL", "TÉCNICO", "ADMINISTRACIÓN", "RRHH", "ESTUDIOS", "EXPANSIÓN", "INFORMÁTICA", "DIRECCIÓN", "GENERAL"];

export interface UserAccess {
  type: "all" | "rama" | "empresas";
  ramas?: string[];
  empresas?: string[];
}

export interface AppUser {
  id: number;
  name: string;
  code: string;
  empresa: string;
  role: "admin" | "rrhh" | "rama" | "responsable" | "empleado";
  dept: string;
  password: string;
  bulkImput: boolean;
  showDashboard: boolean; // whether the user can see the Hoy/Semana summary cards
  access: UserAccess;
  allowedProyectos?: string[]; // project IDs the user can access (empty/undefined = all in their empresas)
  responsableId?: number;
}

export interface Proyecto {
  id: string;
  name: string;
  status: string;
  active: boolean;
}

export interface TimeEntry {
  id: number;
  userId: number;
  userName: string;
  dept: string;
  date: string;
  rama: string;
  empresa: string;
  proyecto: Proyecto | string;
  task: string;
  hours: number;
  notes: string;
  bulk: boolean;
  bulkTotal?: number;
  bulkCount?: number;
  pct?: number;
}

export interface RecentEntry {
  key: string;
  rama: string;
  empresa: string;
  proyecto: Proyecto;
  count: number;
}

export const INITIAL_USERS: AppUser[] = [
  { id: 1, name: "Roberto Díaz", code: "EMP001", empresa: "Holding Corporativo S.A.", role: "admin", dept: "DIRECCIÓN", password: "1234", bulkImput: true, showDashboard: true, access: { type: "all" } },
  { id: 2, name: "Carmen Vega", code: "EMP002", empresa: "Servicios Centrales S.L.", role: "rrhh", dept: "RRHH", password: "1234", bulkImput: false, showDashboard: true, access: { type: "all" } },
  { id: 3, name: "Javier Mora", code: "EMP003", empresa: "Constructora Norte S.A.", role: "responsable", dept: "TÉCNICO", password: "1234", bulkImput: true, showDashboard: true, access: { type: "rama", ramas: ["Construcción", "Promoción"] } },
  { id: 4, name: "Isabel Fuentes", code: "EMP004", empresa: "Logística de Obra S.L.", role: "responsable", dept: "DIRECCIÓN", password: "1234", bulkImput: true, showDashboard: true, access: { type: "rama", ramas: ["Recursos"] } },
  { id: 5, name: "Ana García", code: "EMP005", empresa: "Promotora Residencial S.A.", role: "empleado", dept: "COMERCIAL", password: "1234", bulkImput: false, showDashboard: false, access: { type: "empresas", empresas: ["Promotora Residencial S.A.", "Desarrollos Urbanos S.L."] }, responsableId: 3 },
  { id: 6, name: "Carlos M.", code: "EMP006", empresa: "Constructora Norte S.A.", role: "empleado", dept: "TÉCNICO", password: "1234", bulkImput: false, showDashboard: false, access: { type: "empresas", empresas: ["Constructora Norte S.A."] }, responsableId: 3 },
  { id: 7, name: "Laura Sánchez", code: "EMP007", empresa: "Holding Corporativo S.A.", role: "empleado", dept: "RRHH", password: "1234", bulkImput: false, showDashboard: false, access: { type: "empresas", empresas: ["Holding Corporativo S.A."] }, responsableId: 4 },
  { id: 8, name: "Pedro Ruiz", code: "EMP008", empresa: "Constructora Norte S.A.", role: "empleado", dept: "INFORMÁTICA", password: "1234", bulkImput: true, showDashboard: false, access: { type: "empresas", empresas: ["Constructora Norte S.A.", "Gestión de Infraestructuras S.L."] }, responsableId: 3 },
];

export const ROLE_LABELS: Record<string, string> = { admin: "Administrador", rrhh: "RRHH", rama: "Resp. Rama", responsable: "Responsable", empleado: "Empleado" };
export const ROLE_COLORS: Record<string, string> = {
  admin: "bg-[hsl(var(--tempo-chip-admin-bg))] text-[hsl(var(--tempo-chip-admin-fg))]",
  rrhh: "bg-[hsl(var(--tempo-chip-rrhh-bg))] text-[hsl(var(--tempo-chip-rrhh-fg))]",
  rama: "bg-[hsl(var(--tempo-chip-rama-bg))] text-[hsl(var(--tempo-chip-rama-fg))]",
  responsable: "bg-[hsl(var(--tempo-chip-rama-bg))] text-[hsl(var(--tempo-chip-rama-fg))]",
  empleado: "bg-[hsl(var(--tempo-chip-empleado-bg))] text-[hsl(var(--tempo-chip-empleado-fg))]",
};
export const STATUS_COLORS: Record<string, string> = {
  "en curso": "bg-[hsl(var(--tempo-status-running-bg))] text-[hsl(var(--tempo-status-running-fg))]",
  preventa: "bg-[hsl(var(--tempo-status-preventa-bg))] text-[hsl(var(--tempo-status-preventa-fg))]",
  entregado: "bg-[hsl(var(--tempo-status-entregado-bg))] text-[hsl(var(--tempo-status-entregado-fg))]",
  "en estudio": "bg-[hsl(var(--tempo-status-estudio-bg))] text-[hsl(var(--tempo-status-estudio-fg))]",
  adjudicada: "bg-[hsl(var(--tempo-status-adjudicado-bg))] text-[hsl(var(--tempo-status-adjudicado-fg))]",
  "no adjudicada": "bg-[hsl(var(--tempo-status-noadjudicado-bg))] text-[hsl(var(--tempo-status-noadjudicado-fg))]",
};

export const TODAY = new Date().toISOString().split("T")[0];
export const WEEK_AGO = new Date(Date.now() - 7 * 86400000).toISOString().split("T")[0];
export const QUICK_MINS = [5, 10, 15, 20, 30, 45, 60, 90, 120, 150, 180, 210, 240, 300, 360, 420, 480];

// ── Utility functions ──

export function secToHMS(s: number): string {
  const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), sc = s % 60;
  if (h && m && sc) return `${h}h ${m}m ${sc}s`;
  if (h && m) return `${h}h ${m}m`;
  if (h && sc) return `${h}h ${sc}s`;
  if (h) return `${h}h`;
  if (m && sc) return `${m}m ${sc}s`;
  if (m) return `${m}m`;
  return `${sc}s`;
}

export function hToSec(h: number): number { return Math.round((h || 0) * 3600); }
export function secToH(s: number): number { return s / 3600; }
export function fmtH(h: number): string { return (!h || isNaN(h) || h <= 0) ? "0m" : secToHMS(hToSec(h)); }

export function weekStart(): string {
  const d = new Date();
  d.setDate(d.getDate() - d.getDay() + 1);
  return d.toISOString().split("T")[0];
}

export function buildInitialProyectos(emp: Record<string, string[]>): Record<string, Proyecto[]> {
  let pi = 0;
  const res: Record<string, Proyecto[]> = {};
  Object.entries(emp).forEach(([rama, emps]) => {
    emps.forEach(e => {
      const pfx = PROY_PREFIXES[rama] || ["Proyecto"], code = rama.slice(0, 3).toUpperCase();
      res[e] = Array.from({ length: 12 }, (_, j) => ({
        id: `${code}-${String(pi + j + 1).padStart(3, "0")}`,
        name: `${pfx[j % pfx.length]} ${PROY_SUFIXES[(pi + j) % PROY_SUFIXES.length]} ${Math.floor(j / 5) + 1}`,
        status: PROY_STATUSES[(pi + j) % PROY_STATUSES.length],
        active: true,
      }));
      pi += 12;
    });
  });
  return res;
}

export function buildEmpresasMeta(emp: Record<string, string[]>): Record<string, { active: boolean }> {
  const m: Record<string, { active: boolean }> = {};
  Object.values(emp).flat().forEach(e => { m[e] = { active: true }; });
  return m;
}

export function buildEquitativePcts(proys: Proyecto[]): Record<string, number> {
  const active = proys.filter(p => p.active !== false);
  if (!active.length) return {};
  const pct = parseFloat((100 / active.length).toFixed(4));
  const map: Record<string, number> = {};
  active.forEach((p, i) => {
    map[p.id] = i === active.length - 1 ? parseFloat((100 - pct * (active.length - 1)).toFixed(4)) : pct;
  });
  return map;
}

export const PROYECTOS_INIT = buildInitialProyectos(EMPRESAS_INIT);

// ── Storage helpers (localStorage) ──

export function sload<T>(k: string): T | null {
  try {
    const v = localStorage.getItem(k);
    return v ? JSON.parse(v) as T : null;
  } catch {
    return null;
  }
}

export function ssave(k: string, v: unknown): void {
  try {
    localStorage.setItem(k, JSON.stringify(v));
  } catch { /* ignore */ }
}

// ── Access helpers ──

export function getRamasForUser(u: AppUser, emp: Record<string, string[]>): string[] {
  if (!u) return [];
  if (u.access.type === "all") return RAMAS;
  if (u.access.type === "rama") return u.access.ramas || [];
  return RAMAS.filter(r => (emp[r] || []).some(e => (u.access.empresas || []).includes(e)));
}

export function getEmpresasForUser(u: AppUser, rama: string, emp: Record<string, string[]>): string[] {
  if (!u || !rama) return [];
  const all = emp[rama] || [];
  if (u.access.type === "all") return all;
  if (u.access.type === "rama") return (u.access.ramas || []).includes(rama) ? all : [];
  return all.filter(e => (u.access.empresas || []).includes(e));
}

export function getSubordinateIds(userId: number, allUsers: AppUser[]): number[] {
  return allUsers.filter(u => u.responsableId === userId).map(u => u.id);
}

export function getResponsableName(responsableId: number | undefined, allUsers: AppUser[]): string {
  if (!responsableId) return "—";
  const r = allUsers.find(u => u.id === responsableId);
  return r ? r.name : "—";
}
