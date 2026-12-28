import React, { useEffect, useMemo, useRef, useState } from "react";
import { api } from "./api.js";
import CampoFecha from "./CampoFecha.jsx";
import { DIAS, diaSemana, horaAMin } from "./util.js";
import Clasificacion, { errorClasificacion } from "./Clasificacion.jsx";
import VentanaSubida from "./VentanaSubida.jsx";
import OpcionesCategoria from "./OpcionesCategoria.jsx";

const fechaCorta = (f) => f.slice(5).split("-").reverse().join("/");

// El rango de fechas viene de App y es el mismo del Planificador
export default function TimeCapture({ desde, setDesde, hasta, setHasta, restablecer }) {
  const [catalogos, setCatalogos] = useState(null);
  const [datos, setDatos] = useState(null);           // {filas, dias, correo, desde, hasta} (el rango que se verificó)
  const [seleccion, setSeleccion] = useState(new Set());
  const [clasif, setClasif] = useState({});           // clave -> clasificación
  const editadas = useRef(new Set());                 // claves cuya clasificación cambiaste a mano
  const [porDefecto, setPorDefecto] = useState(null);
  const [resultados, setResultados] = useState({});   // clave -> {ok, detalle, simulado}
  const [ocupado, setOcupado] = useState("");
  const [error, setError] = useState("");
  const [editando, setEditando] = useState(null);     // clave
  const [confirmar, setConfirmar] = useState(null);   // "subir" | "etiquetas"
  const [congeladas, setCongeladas] = useState([]);  // las seleccionadas al abrir la ventana de subida

  const [categorias, setCategorias] = useState([]);
  const [guardandoEtiqueta, setGuardandoEtiqueta] = useState(""); // clave
  const [notaEtiqueta, setNotaEtiqueta] = useState({});           // clave -> {ok, texto}, bajo el selector
  const [soloCruces, setSoloCruces] = useState(false);
  const [buscar, setBuscar] = useState("");
  const [estado, setEstado] = useState("todas"); // todas | pendientes | registradas | seleccionadas
  const [tipo, setTipo] = useState("todos");     // todos | propias | reuniones
  const [etiqueta, setEtiqueta] = useState("");
  const [verFuera, setVerFuera] = useState(true); // mostrar las seleccionadas que no cumplen el filtro

  const cargarCatalogos = () => {
    setError("");
    api.tcCatalogos()
      .then((c) => { setCatalogos(c); setPorDefecto(c.defaults); })
      .catch((e) => setError(e.message));
  };

  useEffect(() => {
    api.categorias().then(setCategorias).catch(() => {});
    cargarCatalogos();
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const diasMap = useMemo(() => Object.fromEntries((datos?.dias || []).map((d) => [d.fecha, d])), [datos]);

  async function verificar() {
    setOcupado("Verificando en Outlook y Time Capture…");
    setError("");
    setResultados({});
    try {
      const v = await api.tcVerificar(desde, hasta);
      setDatos({ ...v, desde, hasta });
      const c = {};
      const sel = new Set();
      const diaOk = Object.fromEntries(v.dias.map((d) => [d.fecha, d.cumple]));
      const festivos = new Set(v.dias.filter((d) => d.festivo).map((d) => d.fecha)); // en festivo no se preselecciona
      const yaSubidas = new Set(v.filas.filter((f) => f.registrada).map((f) => f.clave));
      for (const f of v.filas) {
        c[f.clave] = f.registro || { ...porDefecto };
        // Tampoco se preselecciona si ese horario ya está ocupado por una actividad subida
        const ocupadoPorSubida = (f.cruces_detalle || []).some((x) => yaSubidas.has(x.clave));
        // Si la consulta falló no se sabe si ya está registrada: subirla podría pisar el registro existente
        if (!f.registrada && !f.error && !f.generica && !f.invalida && !f.sin_aceptar && !f.festivo && !festivos.has(f.fecha)
            && !ocupadoPorSubida && diaOk[f.fecha] !== false) {
          sel.add(f.clave);
        }
      }
      // Lo que clasificaste a mano y todavía no se ha subido se conserva al volver a verificar
      setClasif((prev) => {
        for (const f of v.filas) if (!f.registrada && editadas.current.has(f.clave) && prev[f.clave]) c[f.clave] = prev[f.clave];
        return c;
      });
      setSeleccion(sel);
    } catch (e) {
      setError(`No se pudo verificar: ${e.message}. ¿Está abierto Outlook clásico?`);
    } finally {
      setOcupado("");
    }
  }

  const filas = datos?.filas || [];
  const registradas = new Set(filas.filter((f) => f.registrada).map((f) => f.clave));
  const quedaEnTc = (clave) => registradas.has(clave) || seleccion.has(clave);
  const etiquetaDe = (f) => f.etiquetas[0] || f.sugerida?.categoria || "(sin etiqueta)";
  const opcionesEtiqueta = [...new Set(filas.map(etiquetaDe))].sort();
  const textoBuscar = buscar.trim().normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
  const visiblesTc = filas.filter((f) =>
    (!soloCruces || f.cruces_detalle?.length)
    && (estado === "todas" || (estado === "pendientes" && !f.registrada) || (estado === "registradas" && f.registrada)
      || (estado === "seleccionadas" && seleccion.has(f.clave)))
    && (tipo === "todos" || (tipo === "reuniones") === f.asistente)
    && (!etiqueta || etiquetaDe(f) === etiqueta)
    && (!textoBuscar || f.titulo.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().includes(textoBuscar)));
  const hayFiltros = soloCruces || estado !== "todas" || tipo !== "todos" || etiqueta || textoBuscar;
  const quitarFiltros = () => { setSoloCruces(false); setEstado("todas"); setTipo("todos"); setEtiqueta(""); setBuscar(""); };
  const seleccionadas = filas.filter((f) => seleccion.has(f.clave));
  // Seleccionadas que el filtro esconde: también se suben, así que se muestran aparte debajo de la tabla filtrada
  const clavesVisibles = new Set(visiblesTc.map((f) => f.clave));
  const fueraDelFiltro = seleccionadas.filter((f) => !clavesVisibles.has(f.clave));
  const quitarFuera = () => setSeleccion((s) => new Set([...s].filter((k) => clavesVisibles.has(k))));
  const otroRango = datos && (datos.desde !== desde || datos.hasta !== hasta);
  const etiquetasVacias = filas.filter((f) => f.etiqueta_vacia);
  const incompletas = seleccionadas.filter((f) => errorClasificacion(clasif[f.clave]));

  const clasificar = (cambios) => {
    Object.keys(cambios).forEach((k) => editadas.current.add(k));
    setClasif((c) => ({ ...c, ...cambios }));
  };

  // Horas del día otra vez, con las filas ya cambiadas (una etiqueta "No productivo" quita o devuelve horas)
  function recalcularDias(dias, filas, fechas) {
    return dias.map((d) => {
      if (!fechas.has(d.fecha)) return d;
      let min = 0, hastaAqui = 0;
      const tramos = filas.filter((f) => f.fecha === d.fecha && f.suma_horas).map((f) => [horaAMin(f.inicio), horaAMin(f.fin)]);
      for (const [a, b] of tramos.sort((x, y) => x[0] - y[0])) {
        min += Math.max(0, b - Math.max(a, hastaAqui));
        hastaAqui = Math.max(hastaAqui, b);
      }
      return { ...d, horas: min / 60, cumple: !d.laborable || min / 60 >= catalogos.horas_minimas };
    });
  }

  // Cambia la categoría de la cita en Outlook y actualiza la fila.
  // Devuelve las claves que quedaron con la etiqueta, o null si Outlook no permitió el cambio.
  async function ponerEtiqueta(fila, categoria) {
    setGuardandoEtiqueta(fila.clave);
    setNotaEtiqueta((n) => ({ ...n, [fila.clave]: null }));
    try {
      const r = await api.tcEtiqueta(fila.clave, categoria);
      // En una cita recurrente la etiqueta es de toda la serie: se actualizan todas sus repeticiones
      const afectadas = new Set(r.claves || [fila.clave]);
      const enTabla = filas.filter((f) => afectadas.has(f.clave));
      setDatos((v) => {
        const nuevas = v.filas.map((f) =>
          !afectadas.has(f.clave) ? f : {
            ...f,
            etiquetas: r.etiquetas,
            suma_horas: r.suma_horas?.[f.clave] ?? f.suma_horas,
            // Elegir "Sin etiqueta" descarta la sugerida: si no, se volvería a mostrar y se aplicaría al subir
            sugerida: categoria ? f.sugerida : null,
            etiqueta_vacia: f.registrada && r.etiquetas.length > 0 && !r.etiquetas.every((n) => (f.etiquetas_tc || "").includes(n)),
          });
        const fechas = new Set(nuevas.filter((f, i) => f.suma_horas !== v.filas[i].suma_horas).map((f) => f.fecha));
        return { ...v, filas: nuevas, dias: fechas.size ? recalcularDias(v.dias, nuevas, fechas) : v.dias };
      });
      if (r.serie) {
        setNotaEtiqueta((n) => ({
          ...n,
          [fila.clave]: { ok: true, texto: `Es una cita recurrente: la etiqueta quedó en toda la serie${enTabla.length > 1 ? ` (${enTabla.length} en este rango)` : ""}.` },
        }));
      }
      return afectadas;
    } catch (e) {
      setNotaEtiqueta((n) => ({ ...n, [fila.clave]: { ok: false, texto: `No se pudo cambiar: ${e.message}` } }));
      return null;
    } finally {
      setGuardandoEtiqueta("");
    }
  }

  // Filas sin etiqueta en Outlook que tienen una sugerida
  const conSugerida = (filas) => filas.filter((f) => !f.etiquetas.length && f.sugerida);

  // Devuelve las claves que no se pudieron etiquetar
  async function aplicarSugeridas(lista) {
    const listas = new Set(); // al etiquetar una serie quedan listas todas sus repeticiones
    const fallidas = new Set();
    for (const f of lista) {
      if (listas.has(f.clave)) continue;
      const afectadas = await ponerEtiqueta(f, f.sugerida.categoria);
      if (afectadas) afectadas.forEach((k) => listas.add(k));
      else fallidas.add(f.clave);
    }
    return fallidas;
  }

  function alternar(clave) {
    setSeleccion((s) => {
      const n = new Set(s);
      n.has(clave) ? n.delete(clave) : n.add(clave);
      return n;
    });
  }

  // Devuelve el resultado por actividad; la ventana de subida lo muestra
  async function subir(simular, lista = seleccionadas) {
    setOcupado(simular ? "Simulando…" : "Subiendo a Time Capture…");
    try {
      // Antes de subir de verdad, se guardan en Outlook las etiquetas sugeridas de las seleccionadas
      // Si alguna no se pudo guardar, esa actividad no se sube (quedaría registrada sin etiqueta)
      const sinGuardar = simular ? new Set() : await aplicarSugeridas(conSugerida(lista));
      const aSubir = lista.filter((f) => !sinGuardar.has(f.clave));
      const r = [
        ...(aSubir.length ? await api.tcSubir(aSubir.map((f) => ({ clave: f.clave, clasificacion: clasif[f.clave] })), simular) : []),
        ...[...sinGuardar].map((clave) => ({ clave, ok: false, detalle: "no se subió: Outlook no permitió guardar la etiqueta sugerida" })),
      ];
      setResultados(Object.fromEntries(r.map((x) => [x.clave, { ...x, simulado: simular }])));
      if (!simular) await refrescarEstados(r);
      return r;
    } catch (e) {
      setError(e.message);
      throw e;
    } finally {
      setOcupado("");
    }
  }

  async function repararEtiquetas() {
    setConfirmar(null);
    setOcupado("Corrigiendo etiquetas…");
    try {
      const r = await api.tcRepararEtiquetas(etiquetasVacias.map((f) => f.clave), false);
      setResultados(Object.fromEntries(r.map((x) => [x.clave, x])));
      await refrescarEstados(r);
    } catch (e) {
      setError(e.message);
    } finally {
      setOcupado("");
    }
  }

  // Vuelve a verificar el mismo rango de la tabla para mostrar el estado real, conservando los resultados
  async function refrescarEstados(r) {
    const listas = new Set(r.filter((x) => x.ok).map((x) => x.clave));
    listas.forEach((k) => editadas.current.delete(k));
    // Lo que quedó bien se desmarca; lo que falló sigue seleccionado para reintentar
    setSeleccion((s) => new Set([...s].filter((k) => !listas.has(k))));
    let v;
    try {
      v = await api.tcVerificar(datos.desde, datos.hasta);
    } catch (e) {
      // Lo enviado ya quedó enviado: que falle la actualización no lo convierte en error
      setError(`El envío terminó, pero no se pudo actualizar la tabla: ${e.message}. Pulsa “Verificar rango”.`);
      return;
    }
    // Las filas nuevas (otro rango o citas nuevas) también necesitan clasificación, o la tabla se rompe
    setClasif((prev) => {
      const c = { ...prev };
      for (const f of v.filas) if (!c[f.clave]) c[f.clave] = f.registro || { ...porDefecto };
      return c;
    });
    setDatos({ ...v, desde: datos.desde, hasta: datos.hasta });
    setResultados((prev) => ({ ...prev, ...Object.fromEntries(r.map((x) => [x.clave, x])) }));
  }

  const resumen = useMemo(() => {
    const lista = Object.entries(resultados);
    return { ok: lista.filter(([, x]) => x.ok), mal: lista.filter(([, x]) => !x.ok) };
  }, [resultados]);
  const tituloDe = (clave) => filas.find((f) => f.clave === clave)?.titulo || clave.split("|")[2];

  // Una fila de la tabla (la misma para las que cumplen el filtro y para las seleccionadas que quedan fuera)
  const filaTabla = (f) => {
    const c = clasif[f.clave] || {};
    const r = resultados[f.clave];
    const dia = diasMap[f.fecha];
    return (
      <tr key={f.clave} className={seleccion.has(f.clave) ? "sel" : ""}>
        <td><input type="checkbox" checked={seleccion.has(f.clave)} onChange={() => alternar(f.clave)} /></td>
        <td className="nowrap">{DIAS[diaSemana(f.fecha)]}</td>
        <td className="nowrap">{fechaCorta(f.fecha)} {f.inicio}–{f.fin}</td>
        <td>
          {f.titulo}
          <div className="marcas">
            {f.asistente && <span className="marca">Reunión</span>}
            {f.sin_aceptar && <span className="marca roja" title="No la aceptaste en Outlook: no bloquea ni suma horas. Acéptala si quieres subirla.">Sin aceptar</span>}
            {f.generica && <span className="marca roja">Título genérico</span>}
            {!f.suma_horas && <span className="marca">No suma horas</span>}
            {f.invalida && <span className="marca roja">Duración inválida</span>}
            {dia && dia.laborable && !dia.cumple && <span className="marca roja">Día con menos de {catalogos.horas_minimas} h</span>}
            {(f.festivo || dia?.festivo) && <span className="marca roja">Festivo</span>}
          </div>
        </td>
        <td className="cruces">
          {f.cruces_detalle?.length ? (
            f.cruces_detalle.map((x, k) => {
              // El cruce cuenta si las dos van a quedar en Time Capture (ya registradas o seleccionadas para subir)
              const estaQueda = quedaEnTc(f.clave);
              const otraQueda = quedaEnTc(x.clave);
              const activo = estaQueda && otraQueda;
              const nota = activo
                ? (registradas.has(x.clave) ? " · ya registrada" : "")
                : !estaQueda ? " · esta no se sube" : " · no se sube";
              return (
                <div key={k} className={activo ? "cruce" : "cruce resuelto"}>
                  <span className="nowrap">{activo ? "⚠" : "✓"} {x.inicio}–{x.fin}</span> {x.titulo}
                  <span className="suave"> · {x.minutos} min{x.reunion ? " · reunión" : ""}{nota}</span>
                </div>
              );
            })
          ) : (
            <span className="suave">—</span>
          )}
        </td>
        <td>
          <select
            className={`selector-etiqueta ${f.etiquetas.length ? "" : f.sugerida ? "sugerida" : "vacia"}`}
            value={f.etiquetas[0] || f.sugerida?.categoria || ""}
            disabled={guardandoEtiqueta === f.clave}
            title="Se guarda en la cita de Outlook"
            onChange={(e) => ponerEtiqueta(f, e.target.value)}
          >
            <option value="">Sin etiqueta</option>
            <OpcionesCategoria categorias={categorias} actual={f.etiquetas[0] || f.sugerida?.categoria} />
          </select>
          {f.etiquetas.length > 1 && <div className="suave">+ {f.etiquetas.slice(1).join(", ")}</div>}
          {!f.etiquetas.length && f.sugerida && (
            <div className="nota-sugerida" title="Aún no está guardada en Outlook">Sugerida · {f.sugerida.fuente}</div>
          )}
          {guardandoEtiqueta === f.clave && <div className="suave">Guardando en Outlook…</div>}
          {notaEtiqueta[f.clave] && (
            <div className={notaEtiqueta[f.clave].ok ? "nota-sugerida" : "error-fila"}>{notaEtiqueta[f.clave].texto}</div>
          )}
        </td>
        <td className="nowrap">
          {r ? (
            <span className={r.ok ? "ok" : "falta"} title={r.detalle}>{r.ok ? "✓" : "✗"} {r.simulado ? "Simulada" : r.ok ? "Subida" : "No subió"}</span>
          ) : f.registrada ? (
            <span className="ok">Registrada{f.etiqueta_vacia ? <span className="falta"> · etiqueta vacía</span> : ""}</span>
          ) : f.error ? (
            <span className="falta" title={f.error}>⚠ No se pudo consultar · verifica de nuevo</span>
          ) : (
            <span className="suave">Pendiente</span>
          )}
          {r && !r.ok && <div className="error-fila">{r.detalle}</div>}
        </td>
        <td>
          <button className="enlace" onClick={() => setEditando(f.clave)} title="Editar clasificación">
            {c.cliente ? c.cliente.split("|").join(", ") : "—"}
            <span className="suave"> · {c.proceso || "sin proceso"}</span>
          </button>
          {errorClasificacion(c) && seleccion.has(f.clave) && <div className="error-fila">{errorClasificacion(c)}</div>}
        </td>
      </tr>
    );
  };

  if (!catalogos) return (
    <section className="tc">
      {error ? (
        <div className="alerta">
          {error}
          <div style={{ marginTop: 8 }}>
            <button onClick={cargarCatalogos}>↻ Reintentar</button>
          </div>
        </div>
      ) : <p className="vacio">Cargando listas de Time Capture…</p>}
    </section>
  );

  return (
    <section className="tc">
      {error && <div className="alerta">{error}</div>}

      <section className="controles fija">
        <span className="campo">Desde <CampoFecha valor={desde} onChange={setDesde} /></span>
        <span className="campo">Hasta <CampoFecha valor={hasta} onChange={setHasta} /></span>
        <button onClick={restablecer} title="Del día 1 del mes en curso hasta ayer">Mes en curso</button>
        <button className="primario" onClick={verificar} disabled={!!ocupado}>Verificar rango</button>
        {ocupado && <span className="ayuda">{ocupado}</span>}
        {datos && <span className="ayuda">Cuenta: {datos.correo}</span>}
        {otroRango && !ocupado && (
          <span className="ayuda falta">La tabla muestra del {fechaCorta(datos.desde)} al {fechaCorta(datos.hasta)}: pulsa “Verificar rango” para ver el nuevo.</span>
        )}
      </section>

      {datos && (
        <>
          <div className="dias-tc">
            {datos.dias.map((d) => (
              <div key={d.fecha} className={`dia-tc ${!d.laborable ? "nolab" : d.cumple ? "ok" : "falta"}`}>
                <strong>{DIAS[diaSemana(d.fecha)].slice(0, 3)} {fechaCorta(d.fecha)}</strong>
                <span>{d.festivo ? "Festivo" : !d.laborable ? "No laborable" : `${d.horas.toFixed(1)} h ${d.cumple ? "✓" : `· faltan ${(catalogos.horas_minimas - d.horas).toFixed(1)}`}`}</span>
              </div>
            ))}
          </div>

          <div className="panel-defecto">
            <div className="titulo-defecto">
              <strong>Clasificación</strong>
              <span className="ayuda">Elige una y aplícala a las actividades seleccionadas. También puedes editar cada fila.</span>
            </div>
            <Clasificacion valor={porDefecto} catalogos={catalogos} onChange={setPorDefecto} />
            <div className="fila derecha">
              <button
                disabled={!seleccionadas.length}
                onClick={() => clasificar(Object.fromEntries(seleccionadas.map((f) => [f.clave, { ...porDefecto }])))}
              >
                Aplicar a {seleccionadas.length} seleccionada(s)
              </button>
            </div>
          </div>

          {/* Filtros de la tabla: la selección se conserva y lo seleccionado que no cumple el filtro se muestra aparte */}
          <section className={`controles filtro-fechas ${hayFiltros ? "activo" : ""}`}>
            <label>Buscar <input value={buscar} placeholder="Título…" onChange={(e) => setBuscar(e.target.value)} /></label>
            <label>Estado
              <select value={estado} onChange={(e) => setEstado(e.target.value)}>
                <option value="todas">Todas</option>
                <option value="pendientes">Pendientes</option>
                <option value="registradas">Registradas</option>
                <option value="seleccionadas">Seleccionadas</option>
              </select>
            </label>
            <label>Tipo
              <select value={tipo} onChange={(e) => setTipo(e.target.value)}>
                <option value="todos">Todas</option>
                <option value="propias">Propias</option>
                <option value="reuniones">Reuniones</option>
              </select>
            </label>
            <label>Etiqueta
              <select value={etiqueta} onChange={(e) => setEtiqueta(e.target.value)}>
                <option value="">Todas</option>
                {etiqueta && !opcionesEtiqueta.includes(etiqueta) && <option>{etiqueta}</option>}
                {opcionesEtiqueta.map((o) => <option key={o}>{o}</option>)}
              </select>
            </label>
            <label className="check-cruces">
              <input type="checkbox" checked={soloCruces} onChange={(e) => setSoloCruces(e.target.checked)} />
              Solo las que se cruzan ({filas.filter((f) => f.cruces_detalle?.length).length})
            </label>
            <button disabled={!hayFiltros} onClick={quitarFiltros}>Quitar filtros</button>
            <span className="ayuda">
              Mostrando {visiblesTc.length} de {filas.length}
              {fueraDelFiltro.length > 0 && <b> · {fueraDelFiltro.length} seleccionada(s) fuera del filtro</b>}
            </span>
          </section>
          <div className="desplazable">
            <table className="tabla-tc">
            <thead>
              <tr>
                <th title="Marcar o desmarcar las que cumplen el filtro">
                  <input
                    type="checkbox"
                    checked={visiblesTc.length > 0 && visiblesTc.every((f) => seleccion.has(f.clave))}
                    onChange={(e) => setSeleccion((s) => {
                      const n = new Set(s);
                      visiblesTc.forEach((f) => (e.target.checked ? n.add(f.clave) : n.delete(f.clave)));
                      return n;
                    })}
                  />
                </th>
                <th>Día</th><th>Fecha</th><th>Actividad</th><th>Se cruza con</th><th>Etiqueta</th><th>Estado</th><th>Clasificación</th>
              </tr>
            </thead>
            <tbody>
              {visiblesTc.map(filaTabla)}
              {!visiblesTc.length && <tr><td colSpan={8} className="suave">Ninguna actividad cumple el filtro.</td></tr>}
              {fueraDelFiltro.length > 0 && (
                <tr className="separador-seleccion">
                  <td colSpan={8}>
                    <strong>También seleccionadas, fuera del filtro ({fueraDelFiltro.length})</strong>
                    <button onClick={() => setVerFuera((v) => !v)}>{verFuera ? "Ocultar" : "Mostrar"}</button>
                    <button onClick={quitarFuera} title="Deja seleccionadas solo las que cumplen el filtro">Quitarlas de la selección</button>
                  </td>
                </tr>
              )}
              {verFuera && fueraDelFiltro.map(filaTabla)}
            </tbody>
            </table>
          </div>

          <section className="controles pie">
            <span className="ayuda">{seleccionadas.length} seleccionada(s){fueraDelFiltro.length > 0 ? ` (${fueraDelFiltro.length} fuera del filtro)` : ""} · {seleccionadas.filter((f) => f.registrada).length} ya registradas (se actualizarían)</span>
            <div className="espaciador" />
            <button
              disabled={!conSugerida(filas).length || !!ocupado || !!guardandoEtiqueta}
              title="Guarda en Outlook las etiquetas sugeridas"
              onClick={() => aplicarSugeridas(conSugerida(filas))}
            >
              Aplicar etiquetas sugeridas ({conSugerida(filas).length})
            </button>
            <button disabled={!etiquetasVacias.length || !!ocupado} onClick={() => setConfirmar("etiquetas")}>
              Corregir etiquetas vacías ({etiquetasVacias.length})
            </button>
            <button disabled={!seleccionadas.length || incompletas.length > 0 || !!ocupado} onClick={() => subir(true).catch(() => {}) /* el error ya se muestra arriba */}>Simular</button>
            <button className="primario" disabled={!seleccionadas.length || incompletas.length > 0 || !!ocupado} onClick={() => { setCongeladas(seleccionadas); setConfirmar("subir"); }}>
              Subir {seleccionadas.length} a Time Capture…
            </button>
          </section>

          {(resumen.ok.length > 0 || resumen.mal.length > 0) && (
            <div className="reporte">
              <h3>Resultado{Object.values(resultados).some((x) => x.simulado) ? " (simulación, no se envió nada)" : ""}</h3>
              <p className="ok">✓ {resumen.ok.length} correctas</p>
              {resumen.mal.length > 0 && (
                <>
                  <p className="falta">✗ {resumen.mal.length} no se pudieron subir:</p>
                  <ul>{resumen.mal.map(([clave, x]) => <li key={clave}><b>{tituloDe(clave)}</b> ({clave.slice(5, 16).replace("T", " ")}) — {x.detalle}</li>)}</ul>
                </>
              )}
            </div>
          )}
        </>
      )}

      {editando && (
        <div className="fondo-modal" onMouseDown={(e) => e.target === e.currentTarget && setEditando(null)}>
          <div className="panel ancho">
            <div className="panel-cabecera">
              <h3>{tituloDe(editando)}</h3>
              <button className="cerrar" onClick={() => setEditando(null)} aria-label="Cerrar">×</button>
            </div>
            <Clasificacion
              valor={clasif[editando]}
              catalogos={catalogos}
              compacto
              onChange={(v) => clasificar({ [editando]: v })}
            />
            <div className="fila derecha"><button className="primario" onClick={() => setEditando(null)}>Listo</button></div>
          </div>
        </div>
      )}

      {confirmar === "subir" && (
        <VentanaSubida
          registradas={registradas}
          filas={congeladas}
          diasMap={diasMap}
          horasMinimas={catalogos.horas_minimas}
          subir={(sim) => subir(sim, congeladas)}
          cerrar={() => setConfirmar(null)}
        />
      )}

      {confirmar === "etiquetas" && (
        <div className="fondo-modal">
          <div className="panel">
            <div className="panel-cabecera"><h3>Corregir etiquetas</h3></div>
            <p className="detalle">Se agregará la etiqueta de Outlook a <b>{etiquetasVacias.length}</b> registros, conservando su clasificación.</p>
            <div className="fila derecha">
              <button onClick={() => setConfirmar(null)}>Cancelar</button>
              <button className="primario" onClick={repararEtiquetas}>Confirmar</button>
            </div>
          </div>
        </div>
      )}
    </section>
  );
}
