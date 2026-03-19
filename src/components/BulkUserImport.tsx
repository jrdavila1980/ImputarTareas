import { useState, useMemo } from "react";
import * as XLSX from "xlsx";
import {
  RAMAS, DEPTS, ROLE_LABELS,
  type AppUser, type Proyecto,
} from "@/lib/tempo-data";

interface BulkImportProps {
  existingUsers: AppUser[];
  empresas: Record<string, string[]>;
  proyectos: Record<string, Proyecto[]>;
  onImport: (users: AppUser[]) => void;
  onClose: () => void;
}

interface ParsedRow {
  nombre: string;
  codigo: string;
  empresa: string;
  departamento: string;
  rol: string;
  password: string;
  responsableCodigo?: string;
  // Auto-computed
  rama?: string;
  error?: string;
}

const ROLE_MAP: Record<string, string> = {
  admin: "admin", administrador: "admin",
  rrhh: "rrhh",
  rama: "rama", "resp. rama": "rama",
  responsable: "responsable",
  empleado: "empleado",
};

const TEMPLATE_HEADERS = ["nombre", "codigo", "empresa", "departamento", "rol", "password", "responsable_codigo"];

function findRamaForEmpresa(empresa: string, empresas: Record<string, string[]>): string | null {
  for (const [rama, emps] of Object.entries(empresas)) {
    if (emps.includes(empresa)) return rama;
  }
  return null;
}

export default function BulkUserImport({ existingUsers, empresas, proyectos, onImport, onClose }: BulkImportProps) {
  const [rows, setRows] = useState<ParsedRow[]>([]);
  const [step, setStep] = useState<"upload" | "preview" | "done">("upload");
  const [fileName, setFileName] = useState("");

  const allEmps = useMemo(() => Object.values(empresas).flat(), [empresas]);

  function parseFile(file: File) {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const wb = XLSX.read(data, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json<Record<string, string>>(sheet, { defval: "" });

        const parsed: ParsedRow[] = json.map((row) => {
          const nombre = (row["nombre"] || row["Nombre"] || "").trim();
          const codigo = (row["codigo"] || row["Codigo"] || row["Código"] || row["código"] || "").trim();
          const empresa = (row["empresa"] || row["Empresa"] || "").trim();
          const departamento = (row["departamento"] || row["Departamento"] || row["dept"] || "GENERAL").trim().toUpperCase();
          const rolRaw = (row["rol"] || row["Rol"] || "empleado").trim().toLowerCase();
          const password = (row["password"] || row["Password"] || row["contraseña"] || "1234").trim();
          const responsableCodigo = (row["responsable_codigo"] || row["Responsable_codigo"] || row["responsable"] || "").trim();

          const rol = ROLE_MAP[rolRaw] || "empleado";
          const rama = findRamaForEmpresa(empresa, empresas);

          let error = "";
          if (!nombre) error = "Falta nombre";
          else if (!codigo) error = "Falta código";
          else if (!empresa) error = "Falta empresa";
          else if (!allEmps.includes(empresa)) error = `Empresa "${empresa}" no existe`;
          else if (!DEPTS.includes(departamento) && departamento !== "GENERAL") error = `Depto "${departamento}" no válido`;
          else if (existingUsers.some(u => u.code === codigo)) error = `Código "${codigo}" ya existe`;
          else if (responsableCodigo && !existingUsers.some(u => u.code === responsableCodigo) && !json.some(r => (r["codigo"] || r["Codigo"] || r["Código"] || r["código"] || "").trim() === responsableCodigo)) error = `Responsable "${responsableCodigo}" no encontrado`;

          // Check duplicates within the file
          const dupes = json.filter(r => (r["codigo"] || r["Codigo"] || r["Código"] || r["código"] || "").trim() === codigo);
          if (!error && dupes.length > 1) error = `Código "${codigo}" duplicado en archivo`;

          return { nombre, codigo, empresa, departamento, rol, password, responsableCodigo: responsableCodigo || undefined, rama: rama || undefined, error };
        });

        setRows(parsed);
        setFileName(file.name);
        setStep("preview");
      } catch {
        setRows([]);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function handleDrop(e: React.DragEvent) {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) parseFile(file);
  }

  function handleFileInput(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (file) parseFile(file);
  }

  function downloadTemplate() {
    const ws = XLSX.utils.aoa_to_sheet([
      TEMPLATE_HEADERS,
      ["Ana García", "EMP100", "Constructora Norte S.A.", "COMERCIAL", "empleado", "1234", "EMP003"],
      ["Pedro López", "EMP101", "Promotora Residencial S.A.", "TÉCNICO", "empleado", "1234", ""],
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Usuarios");
    XLSX.writeFile(wb, "plantilla_usuarios.xlsx");
  }

  const validRows = rows.filter(r => !r.error);
  const errorRows = rows.filter(r => r.error);

  function doImport() {
    const baseId = Date.now();
    // Build all new users first, then resolve responsable IDs
    const allCodes = [...existingUsers.map(u => ({ code: u.code, id: u.id }))];
    
    const newUsers: AppUser[] = validRows.map((r, i) => {
      const id = baseId + i;
      allCodes.push({ code: r.codigo, id });
      
      // Auto-assign empresas access: just their own company
      const accessEmpresas = [r.empresa];
      
      // Auto-assign all projects from their company
      const companyProjects = (proyectos[r.empresa] || []).filter(p => p.active !== false).map(p => p.id);

      return {
        id,
        name: r.nombre,
        code: r.codigo,
        empresa: r.empresa,
        role: r.rol as AppUser["role"],
        dept: r.departamento,
        password: r.password,
        bulkImput: false,
        showDashboard: false,
        access: { type: "empresas" as const, empresas: accessEmpresas },
        allowedProyectos: companyProjects,
        responsableId: undefined,
      };
    });

    // Resolve responsable IDs
    newUsers.forEach((u, i) => {
      const respCode = validRows[i].responsableCodigo;
      if (respCode) {
        const found = allCodes.find(c => c.code === respCode);
        if (found) u.responsableId = found.id;
      }
    });

    onImport(newUsers);
    setStep("done");
  }

  return (
    <div className="fixed inset-0 bg-foreground/50 z-50 flex items-end sm:items-center justify-center">
      <div className="bg-card w-full max-w-lg max-h-[90vh] overflow-y-auto rounded-t-2xl sm:rounded-2xl p-5 space-y-4">
        <div className="flex items-center justify-between">
          <h3 className="font-bold text-foreground text-lg">📥 Carga masiva de usuarios</h3>
          <button onClick={onClose} className="text-muted-foreground hover:text-foreground text-xl">×</button>
        </div>

        {step === "upload" && (
          <div className="space-y-4">
            <p className="text-sm text-muted-foreground">
              Sube un archivo <strong>CSV</strong> o <strong>Excel (.xlsx)</strong> con las columnas: nombre, codigo, empresa, departamento, rol, password, responsable_codigo (opcional).
            </p>
            <p className="text-xs text-muted-foreground">
              La <strong>rama</strong> se asigna automáticamente según la empresa. Los <strong>proyectos</strong> se asignan según la empresa del usuario.
            </p>
            <button onClick={downloadTemplate} className="w-full bg-primary/10 text-primary border border-primary/20 rounded-xl py-3 text-sm font-semibold hover:bg-primary/20 transition">
              📄 Descargar plantilla Excel
            </button>

            <div
              onDrop={handleDrop}
              onDragOver={e => e.preventDefault()}
              className="border-2 border-dashed border-border rounded-xl p-8 text-center hover:border-primary/40 transition cursor-pointer"
              onClick={() => document.getElementById("bulk-file-input")?.click()}
            >
              <p className="text-3xl mb-2">📁</p>
              <p className="text-sm text-muted-foreground">Arrastra tu archivo aquí o haz clic para seleccionar</p>
              <p className="text-xs text-muted-foreground/60 mt-1">CSV, XLSX</p>
              <input id="bulk-file-input" type="file" accept=".csv,.xlsx,.xls" onChange={handleFileInput} className="hidden" />
            </div>
          </div>
        )}

        {step === "preview" && (
          <div className="space-y-4">
            <div className="flex items-center gap-3">
              <p className="text-sm text-muted-foreground flex-1">📄 {fileName}</p>
              <button onClick={() => setStep("upload")} className="text-xs text-primary">Cambiar archivo</button>
            </div>

            <div className="grid grid-cols-3 gap-2">
              <div className="bg-card rounded-xl border p-3 text-center">
                <p className="text-xl font-bold tabular-nums text-foreground">{rows.length}</p>
                <p className="text-xs text-muted-foreground">Total</p>
              </div>
              <div className="bg-success/10 rounded-xl border border-success/20 p-3 text-center">
                <p className="text-xl font-bold tabular-nums text-success">{validRows.length}</p>
                <p className="text-xs text-success">Válidos</p>
              </div>
              <div className={`rounded-xl border p-3 text-center ${errorRows.length > 0 ? "bg-destructive/10 border-destructive/20" : "bg-card"}`}>
                <p className={`text-xl font-bold tabular-nums ${errorRows.length > 0 ? "text-destructive" : "text-foreground"}`}>{errorRows.length}</p>
                <p className={`text-xs ${errorRows.length > 0 ? "text-destructive" : "text-muted-foreground"}`}>Errores</p>
              </div>
            </div>

            {errorRows.length > 0 && (
              <div className="bg-destructive/5 border border-destructive/20 rounded-xl p-3 space-y-1.5 max-h-32 overflow-y-auto">
                <p className="text-xs font-semibold text-destructive uppercase">Filas con errores (no se importarán)</p>
                {errorRows.map((r, i) => (
                  <div key={i} className="text-xs text-destructive/80">
                    <strong>{r.codigo || "?"}</strong> {r.nombre}: {r.error}
                  </div>
                ))}
              </div>
            )}

            {validRows.length > 0 && (
              <div className="space-y-2 max-h-56 overflow-y-auto">
                <p className="text-xs font-semibold text-muted-foreground uppercase">Vista previa ({validRows.length} usuarios)</p>
                {validRows.map((r, i) => (
                  <div key={i} className="bg-muted/50 rounded-lg px-3 py-2 flex items-center justify-between">
                    <div className="min-w-0">
                      <div className="flex items-center gap-2">
                        <p className="text-sm font-medium text-foreground truncate">{r.nombre}</p>
                        <span className="text-xs bg-primary/10 text-primary px-1.5 py-0.5 rounded-full">{ROLE_LABELS[r.rol] || r.rol}</span>
                      </div>
                      <p className="text-xs text-muted-foreground truncate">{r.codigo} · {r.departamento} · {r.empresa}</p>
                      <p className="text-xs text-muted-foreground/60 truncate">
                        Rama: {r.rama || "—"}
                        {r.responsableCodigo && ` · Resp: ${r.responsableCodigo}`}
                        {` · ${(proyectos[r.empresa] || []).filter(p => p.active !== false).length} proyectos`}
                      </p>
                    </div>
                  </div>
                ))}
              </div>
            )}

            <div className="flex gap-2">
              <button onClick={() => setStep("upload")} className="flex-1 bg-muted text-muted-foreground rounded-lg py-3 text-sm font-semibold hover:bg-muted/80 transition">Cancelar</button>
              <button onClick={doImport} disabled={validRows.length === 0} className="flex-1 bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition disabled:opacity-40">
                Importar {validRows.length} usuarios
              </button>
            </div>
          </div>
        )}

        {step === "done" && (
          <div className="text-center py-6 space-y-4">
            <p className="text-4xl">✅</p>
            <p className="text-lg font-bold text-foreground">{validRows.length} usuarios importados</p>
            <p className="text-sm text-muted-foreground">
              Se les asignó automáticamente su rama, empresa y proyectos activos.
            </p>
            <button onClick={onClose} className="w-full bg-primary text-primary-foreground rounded-lg py-3 text-sm font-bold hover:bg-primary/90 transition">Cerrar</button>
          </div>
        )}
      </div>
    </div>
  );
}
