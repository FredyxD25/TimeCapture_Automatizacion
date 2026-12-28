import React, { useEffect, useState } from "react";
import { DIAS_CORTOS, nuevoId } from "./util.js";
import OpcionesCategoria from "./OpcionesCategoria.jsx";

const FRECUENCIAS = [
  ["semanal", "Semanal"],
  ["quincenal", "Quincenal"],
  ["mensual", "Mensual"],
  ["bimestral", "Bimestral"],
  ["eventual", "Eventual (solo manual)"],
];

const numeros = (texto) =>
  texto.split(/[,\s]+/).map(Number).filter((n) => Number.isInteger(n) && n >= 1 && n <= 31);

// Campo que se puede borrar y escribir con calma: el valor se toma al salir del campo o con Enter
// (si se tomara en cada tecla, "16" pasaría por "1" y "1, 16" perdería la coma)
function CampoTexto({ valor, alTerminar, ...resto }) {
  const [texto, setTexto] = useState(String(valor));
  useEffect(() => setTexto(String(valor)), [valor]);
  const terminar = () => { const v = alTerminar(texto); setTexto(String(v ?? valor)); };
  return (
    <input {...resto} value={texto} onChange={(e) => setTexto(e.target.value)} onBlur={terminar}
      onKeyDown={(e) => { if (e.key === "Enter") terminar(); }} />
  );
}

function CampoNumero({ valor, min, max, cambiar, ...resto }) {
  return (
    <CampoTexto {...resto} type="number" min={min} max={max} valor={valor} alTerminar={(t) => {
      const n = Math.round(Number(t));
      if (!t.trim() || !Number.isFinite(n)) return valor; // vacío o inválido: queda el que estaba
      const v = Math.min(max, Math.max(min, n));
      if (v !== valor) cambiar(v);
      return v;
    }} />
  );
}

export default function Catalogo({ catalogo, categorias, guardar }) {
  const [filas, setFilas] = useState(catalogo);
  const [estado, setEstado] = useState("");
  const [filtro, setFiltro] = useState("todas");
  useEffect(() => setFilas(catalogo), [catalogo]);

  const cambiar = (id, cambio) => setFilas((fs) => fs.map((f) => (f.id === id ? { ...f, ...cambio } : f)));
  const visibles = filas.filter((f) => filtro === "todas" || (f.frecuencia || "semanal") === filtro);

  return (
    <section className="catalogo">
      <p className="ayuda">
        Tareas con las que se llenan los huecos libres. Cada informe va en su día; si no cabe o es festivo, pasa a
        otro día de la misma semana, y si la semana no alcanza se acortan las duraciones. En los primeros 5 días
        hábiles del mes los semanales van como CIERRE, sin seguimiento aparte. Si sobra tiempo se repiten las
        semanales. Las eventuales no se proponen solas, pero aparecen como sugerencia al editar un bloque.
      </p>
      <div className="filtros">
        {[["todas", "Todas"], ...FRECUENCIAS].map(([v, t]) => (
          <button key={v} className={filtro === v ? "activa" : ""} onClick={() => setFiltro(v)}>
            {t.replace(" (solo manual)", "")} ({v === "todas" ? filas.length : filas.filter((f) => (f.frecuencia || "semanal") === v).length})
          </button>
        ))}
      </div>
      <div className="desplazable">
        <table>
        <thead>
          <tr><th>Actividad</th><th>Categoría</th><th>Min</th><th>Frecuencia</th><th>Cuándo</th><th>Urgente</th><th /></tr>
        </thead>
        <tbody>
          {visibles.map((f) => {
            const i = filas.indexOf(f);
            const frec = f.frecuencia || "semanal";
            return (
              <tr key={f.id}>
                <td>
                  <input value={f.titulo} onChange={(e) => cambiar(f.id, { titulo: e.target.value })} />
                  <input className="nota" placeholder="Nota (opcional)" value={f.nota || ""} onChange={(e) => cambiar(f.id, { nota: e.target.value })} />
                </td>
                <td>
                  <select value={f.categoria} onChange={(e) => cambiar(f.id, { categoria: e.target.value })}>
                    <option value="">(sin categoría)</option>
                    <OpcionesCategoria categorias={categorias} actual={f.categoria} />
                  </select>
                </td>
                <td>
                  <CampoNumero step="15" min={15} max={540} valor={f.duracion || 60} cambiar={(v) => cambiar(f.id, { duracion: v })} />
                </td>
                <td>
                  <select value={frec} onChange={(e) => cambiar(f.id, porDefecto(e.target.value))}>
                    {FRECUENCIAS.map(([v, t]) => <option key={v} value={v}>{t}</option>)}
                  </select>
                </td>
                <td><Cuando fila={f} cambiar={(c) => cambiar(f.id, c)} /></td>
                <td className="centro">
                  <input type="checkbox" checked={!!f.urgente} onChange={(e) => cambiar(f.id, { urgente: e.target.checked })} />
                </td>
                <td className="mover">
                  <button disabled={i === 0} title="Subir" onClick={() => setFilas((fs) => mover(fs, i, -1))}>↑</button>
                  <button disabled={i === filas.length - 1} title="Bajar" onClick={() => setFilas((fs) => mover(fs, i, 1))}>↓</button>
                  <button className="peligro" title="Quitar" onClick={() => setFilas((fs) => fs.filter((x) => x.id !== f.id))}>×</button>
                </td>
              </tr>
            );
          })}
        </tbody>
        </table>
      </div>
      <div className="fila">
        <button onClick={() => setFilas((fs) => [...fs, { id: nuevoId(), titulo: "", categoria: "", duracion: 120, frecuencia: "semanal", dias: [] }])}>
          + Agregar tarea
        </button>
        <div className="espaciador" />
        {filas !== catalogo
          ? <span className="ayuda falta">Hay cambios sin guardar</span>
          : estado && <span className="ayuda">{estado}</span>}
        <button
          className="primario"
          onClick={async () => {
            try {
              await guardar(filas.filter((f) => f.titulo.trim()));
              setEstado("Catálogo guardado ✓");
            } catch (e) {
              window.alert(`No se pudo guardar el catálogo: ${e.message}`);
            }
          }}
        >Guardar catálogo</button>
      </div>
    </section>
  );
}

function porDefecto(frecuencia) {
  const base = { frecuencia, dias: undefined, dias_mes: undefined, dia_mes: undefined, habiles: undefined, mes_inicio: undefined };
  if (frecuencia === "semanal") return { ...base, dias: [] };
  if (frecuencia === "quincenal") return { ...base, dias_mes: [1, 16] };
  if (frecuencia === "mensual") return { ...base, habiles: [1, 5] };
  if (frecuencia === "bimestral") return { ...base, habiles: [1, 5], mes_inicio: 1 };
  return base;
}

function Cuando({ fila: f, cambiar }) {
  const frec = f.frecuencia || "semanal";
  if (frec === "semanal") {
    return (
      <div className="dias">
        {DIAS_CORTOS.map((d, k) => (
          <label key={d} className={f.dias?.includes(k) ? "marcado" : ""}>
            <input
              type="checkbox"
              checked={f.dias?.includes(k) || false}
              onChange={(e) =>
                cambiar({ dias: e.target.checked ? [...(f.dias || []), k].sort() : (f.dias || []).filter((x) => x !== k) })
              }
            />
            {d}
          </label>
        ))}
      </div>
    );
  }
  if (frec === "quincenal") {
    return (
      <label className="en-linea">Días del mes
        <CampoTexto className="corto" valor={(f.dias_mes || []).join(", ")} alTerminar={(t) => {
          const dias = numeros(t);
          if (!dias.length) return undefined;
          if (dias.join() !== (f.dias_mes || []).join()) cambiar({ dias_mes: dias });
          return dias.join(", ");
        }} />
      </label>
    );
  }
  if (frec === "mensual" || frec === "bimestral") {
    const porHabiles = f.dia_mes == null;
    const [h1, h2] = [f.habiles?.[0] ?? 1, f.habiles?.[1] ?? f.habiles?.[0] ?? 1];
    return (
      <div className="en-linea">
        <select
          value={porHabiles ? "habiles" : "dia"}
          onChange={(e) => cambiar(e.target.value === "habiles" ? { habiles: [1, 5], dia_mes: undefined } : { dia_mes: 1, habiles: undefined })}
        >
          <option value="habiles">Día hábil</option>
          <option value="dia">Día del mes</option>
        </select>
        {porHabiles ? (
          <>
            <CampoNumero min={1} max={23} className="corto" valor={h1} cambiar={(v) => cambiar({ habiles: [v, Math.max(v, h2)] })} />
            al
            <CampoNumero min={1} max={23} className="corto" valor={h2} cambiar={(v) => cambiar({ habiles: [Math.min(h1, v), v] })} />
          </>
        ) : (
          <CampoNumero min={1} max={28} className="corto" valor={f.dia_mes || 1} cambiar={(v) => cambiar({ dia_mes: v })} />
        )}
        {frec === "bimestral" && (
          <select value={f.mes_inicio || 1} onChange={(e) => cambiar({ mes_inicio: Number(e.target.value) })}>
            <option value={1}>ene, mar, may…</option>
            <option value={2}>feb, abr, jun…</option>
          </select>
        )}
      </div>
    );
  }
  return <span className="ayuda">Solo manual</span>;
}

function mover(lista, i, delta) {
  const copia = [...lista];
  [copia[i], copia[i + delta]] = [copia[i + delta], copia[i]];
  return copia;
}
