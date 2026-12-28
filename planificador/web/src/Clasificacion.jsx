import React, { useEffect, useState } from "react";
import { api } from "./api.js";

// Opciones de una lista; si el valor actual no está en ella (registro viejo, lista que no cargó) también se muestra
const opciones = (lista, actual) => (actual && !lista.includes(actual) ? [actual, ...lista] : lista).map((x) => <option key={x}>{x}</option>);

// Selector de País / Gerencia / Proceso / Negocio / Cliente(s) con las listas de Time Capture
export default function Clasificacion({ valor, catalogos, onChange, compacto = false }) {
  const [procesos, setProcesos] = useState([]);
  const [buscar, setBuscar] = useState("");

  useEffect(() => {
    setProcesos([]);
    if (!valor.gerencia) return undefined;
    let vigente = true; // si se cambia rápido de gerencia, solo vale la última respuesta
    api.tcProcesos(valor.gerencia).then((p) => vigente && setProcesos(p)).catch(() => {});
    return () => { vigente = false; };
  }, [valor.gerencia]);

  const clientes = valor.cliente ? valor.cliente.split("|") : [];
  const set = (cambio) => onChange({ ...valor, ...cambio });
  const agregarCliente = (nombre) => {
    if (catalogos.clientes.includes(nombre) && !clientes.includes(nombre)) {
      set({ cliente: [...clientes, nombre].join("|") });
      setBuscar("");
    }
  };

  return (
    <div className={`clasificacion ${compacto ? "compacto" : ""}`}>
      <label>País
        <select value={valor.pais} onChange={(e) => set({ pais: e.target.value })}>
          {opciones(catalogos.paises, valor.pais)}
        </select>
      </label>
      <label>Gerencia
        <select value={valor.gerencia} onChange={(e) => set({ gerencia: e.target.value, proceso: "" })}>
          <option value="">Elige gerencia</option>
          {opciones(catalogos.gerencias, valor.gerencia)}
        </select>
      </label>
      <label>Proceso
        <select value={valor.proceso} onChange={(e) => set({ proceso: e.target.value })}>
          <option value="">Elige proceso</option>
          {opciones(procesos, valor.proceso)}
        </select>
      </label>
      <label>Negocio
        <select value={valor.negocio} onChange={(e) => set({ negocio: e.target.value })}>
          <option value="">Elige negocio</option>
          {opciones(catalogos.negocios, valor.negocio)}
        </select>
      </label>
      <label className="clientes">Cliente(s) <span className="suave">(opcional)</span>
        <div className="chips">
          {clientes.map((c) => (
            <span key={c} className="chip">
              {c}
              <button onClick={() => set({ cliente: clientes.filter((x) => x !== c).join("|") })} aria-label={`Quitar ${c}`}>×</button>
            </span>
          ))}
          <input
            list="lista-clientes-tc"
            value={buscar}
            placeholder={clientes.length ? "Agregar otro…" : "Buscar cliente…"}
            onChange={(e) => {
              setBuscar(e.target.value);
              // Se agrega al elegirlo de la lista. Mientras se escribe no: "Alpina" impediría llegar a "Alpina Productos"
              const tipo = e.nativeEvent.inputType;
              if (!tipo || tipo === "insertReplacementText") agregarCliente(e.target.value);
            }}
            onKeyDown={(e) => { if (e.key === "Enter") agregarCliente(e.target.value); }}
            onBlur={(e) => agregarCliente(e.target.value)}
          />
          <datalist id="lista-clientes-tc">
            {buscar.length >= 2 &&
              catalogos.clientes
                .filter((c) => c.toLowerCase().includes(buscar.toLowerCase()))
                .slice(0, 40)
                .map((c) => <option key={c} value={c} />)}
          </datalist>
        </div>
      </label>
    </div>
  );
}

export function errorClasificacion(c) {
  if (!c || !c.pais || !c.gerencia || !c.proceso || !c.negocio) return "Clasificación incompleta"; // el cliente es opcional
  return "";
}
