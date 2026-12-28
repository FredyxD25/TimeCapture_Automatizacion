"""
Planificador semanal para Outlook.

Lee tu calendario, respeta las reuniones aceptadas, ubica el almuerzo (1 h entre 12:00 y 14:00)
y llena los huecos del horario laboral con las tareas de tu catálogo. Desde la interfaz puedes
editar todo y, al confirmar, reemplaza las citas genéricas ("Actividad N") en Outlook.

Horario: lunes a jueves 08:00-17:30, viernes 08:00-17:00.

Uso:
    pip install flask pywin32
    python servidor.py           # abre http://127.0.0.1:5173 ... o la interfaz compilada en :5000
"""

import calendar
import json
import os
import re
import sys
import threading
import webbrowser
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client
from flask import Flask, jsonify, request, send_from_directory

import etiquetas

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE.parent))  # festivos.py y time_capture.py están en la carpeta del proyecto
CATALOGO = BASE / "catalogo.json"
RESPALDOS = BASE / "respaldos"
DIST = BASE / "web" / "dist"

HORARIO = {  # weekday -> (inicio, fin)
    0: (time(8, 0), time(17, 30)),
    1: (time(8, 0), time(17, 30)),
    2: (time(8, 0), time(17, 30)),
    3: (time(8, 0), time(17, 30)),
    4: (time(8, 0), time(17, 0)),
}
ALMUERZO_VENTANA = (time(12, 0), time(14, 0))
ALMUERZO_MIN = 60
ALMUERZO_TITULO = "Almuerzo"
ALMUERZO_CATEGORIA = "No productivo"
BLOQUE_MIN = 30   # no se crean bloques más cortos que esto
# Cierre de mes: en los primeros días hábiles, los informes semanales se hacen como cierre
DIAS_HABILES_CIERRE = 5
CIERRE_PREFIJO = "CIERRE - "
CIERRE_CATEGORIA = "Cierre del mes"
PASO_MIN = 15     # redondeo de horas

# Citas que el planificador puede reemplazar
GENERICA = re.compile(r"^\s*actividad\s*\d+", re.IGNORECASE)

# Festivos de Colombia, calculados para cualquier año (../festivos.py)
from festivos import FESTIVOS, festivos_de  # noqa: E402

# Constantes de Outlook
OL_FOLDER_CALENDAR = 9
OL_APPOINTMENT_ITEM = 1
OL_BUSY = 2
OL_NON_MEETING, OL_MEETING, OL_MEETING_RECEIVED = 0, 1, 3
OL_MEETING_CANCELED, OL_MEETING_RECEIVED_CANCELED = 5, 7
OL_RESPONSE_ORGANIZED, OL_RESPONSE_TENTATIVE, OL_RESPONSE_ACCEPTED = 1, 2, 3
OL_RESPONSE_DECLINED, OL_RESPONSE_NOT_RESPONDED = 4, 5


# ----------------------------------------------------------------------- Outlook

def outlook():
    pythoncom.CoInitialize()
    app = win32com.client.Dispatch("Outlook.Application")
    return app, app.GetNamespace("MAPI")


def local(valor):
    # pywin32 marca las fechas de Outlook como UTC aunque son hora local
    return valor.replace(tzinfo=None)


def a_outlook(dt):
    # Inverso de local(): Outlook interpreta el valor como hora local
    return pywintypes.Time(dt.replace(tzinfo=timezone.utc))


def categorias_outlook(ns):
    res = []
    for c in ns.Categories:
        res.append({"nombre": c.Name, "color": c.Color})
    return sorted(res, key=lambda c: c["nombre"].lower())


def id_de(cita):
    return f"{cita.EntryID}|{local(cita.Start).isoformat()}"


def item_por_id(ns, ident):
    entry_id, inicio = ident.split("|", 1)
    item = ns.GetItemFromID(entry_id)
    if item.IsRecurring:
        item = item.GetRecurrencePattern().GetOccurrence(a_outlook(datetime.fromisoformat(inicio)))
    return item


def poner_categoria(ns, ident, categoria):
    """Cambia la categoría de una cita. En Outlook las categorías de una cita recurrente son de
    toda la serie (una repetición sola no admite el cambio), así que en ese caso se aplica a la serie.
    Devuelve True si se aplicó a la serie completa."""
    # El EntryID de una repetición es el de su serie: abrirlo devuelve la serie (o la cita, si no se repite)
    item = ns.GetItemFromID(ident.split("|", 1)[0])
    item.Categories = categoria
    item.Save()
    return bool(item.IsRecurring)


def tipo_de(cita):
    asunto = (cita.Subject or "").strip()
    if cita.MeetingStatus in (OL_MEETING_CANCELED, OL_MEETING_RECEIVED_CANCELED) \
            or asunto.lower().startswith(("cancelado:", "canceled:")):
        return None
    if cita.MeetingStatus == OL_MEETING_RECEIVED:
        r = cita.ResponseStatus
        if r == OL_RESPONSE_ACCEPTED:
            return "reunion"
        if r == OL_RESPONSE_DECLINED:
            return None
        return "reunion_pendiente"  # provisional o sin responder: se muestra, no bloquea
    if cita.MeetingStatus == OL_MEETING:
        return "reunion"  # la organizas tú
    if GENERICA.match(asunto):
        return "generica"
    if asunto.lower().startswith(ALMUERZO_TITULO.lower()):
        return "almuerzo"
    return "propia"


def leer_rango(ns, desde, hasta):
    items = ns.GetDefaultFolder(OL_FOLDER_CALENDAR).Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")
    ini = datetime.combine(desde, time.min).astimezone(timezone.utc)
    fin = datetime.combine(hasta + timedelta(days=1), time.min).astimezone(timezone.utc)
    filtro = ('@SQL="urn:schemas:calendar:dtstart" >= \'{0}\' AND '
              '"urn:schemas:calendar:dtstart" < \'{1}\'').format(
        ini.strftime("%Y-%m-%d %H:%M"), fin.strftime("%Y-%m-%d %H:%M"))
    citas = []
    for c in items.Restrict(filtro):
        inicio = local(c.Start)
        if not (desde <= inicio.date() <= hasta) or c.AllDayEvent:
            continue
        tipo = tipo_de(c)
        if tipo is None:
            continue
        citas.append({
            "id": id_de(c),
            "titulo": c.Subject or "",
            "inicio": inicio.isoformat(timespec="minutes"),
            "fin": local(c.End).isoformat(timespec="minutes"),
            "categoria": (c.Categories or "").split(",")[0].split(";")[0].strip(),
            "tipo": tipo,
            "organizador": c.Organizer or "",
        })
    return citas


# --------------------------------------------------------------------- Planificador

def redondear(dt):
    minutos = (dt.hour * 60 + dt.minute + PASO_MIN - 1) // PASO_MIN * PASO_MIN
    return datetime.combine(dt.date(), time()) + timedelta(minutes=minutos)


def restar(intervalos, ocupados):
    """Intervalos libres = intervalos - ocupados (listas de (ini, fin))."""
    libres = []
    for a, b in intervalos:
        cursor = a
        for o_ini, o_fin in sorted(ocupados):
            if o_fin <= cursor or o_ini >= b:
                continue
            if o_ini > cursor:
                libres.append((cursor, o_ini))
            cursor = max(cursor, o_fin)
        if cursor < b:
            libres.append((cursor, b))
    return libres


def ubicar_almuerzo(dia, ocupados):
    """Primera hora libre dentro de 12:00-14:00; si no hay, la que menos se cruce."""
    v_ini = datetime.combine(dia, ALMUERZO_VENTANA[0])
    v_fin = datetime.combine(dia, ALMUERZO_VENTANA[1])
    mejor, mejor_cruce = None, None
    t = v_ini
    while t + timedelta(minutes=ALMUERZO_MIN) <= v_fin:
        fin = t + timedelta(minutes=ALMUERZO_MIN)
        cruce = sum(max(0, (min(fin, b) - max(t, a)).total_seconds()) for a, b in ocupados)
        if mejor_cruce is None or cruce < mejor_cruce:
            mejor, mejor_cruce = (t, fin), cruce
        if cruce == 0:
            break
        t += timedelta(minutes=PASO_MIN)
    return mejor, mejor_cruce > 0


def huecos_del_dia(dia, citas_dia):
    """Huecos libres del día. Devuelve (huecos, bloques con el almuerzo si hay que proponerlo, avisos)."""
    j_ini = datetime.combine(dia, HORARIO[dia.weekday()][0])
    j_fin = datetime.combine(dia, HORARIO[dia.weekday()][1])

    # Ocupa su espacio todo lo que se conserva: reuniones, citas propias y también las genéricas
    # ("Actividad N") o el almuerzo que el usuario decidió no borrar
    conservadas = [c for c in citas_dia if c["tipo"] in ("reunion", "propia", "generica", "almuerzo")
                   and c.get("accion") != "borrar"]
    ocupados = [(datetime.fromisoformat(c["inicio"]), datetime.fromisoformat(c["fin"])) for c in conservadas]

    if any(c["tipo"] == "almuerzo" for c in conservadas):
        bloques, avisos = [], []  # ya hay almuerzo en el calendario: no se propone otro
    else:
        (a_ini, a_fin), cruce_almuerzo = ubicar_almuerzo(dia, ocupados)
        bloques = [{
            "titulo": ALMUERZO_TITULO, "categoria": ALMUERZO_CATEGORIA,
            "inicio": a_ini.isoformat(timespec="minutes"), "fin": a_fin.isoformat(timespec="minutes"),
            "almuerzo": True,
        }]
        avisos = ["El almuerzo se cruza con una reunión"] if cruce_almuerzo else []
        ocupados = ocupados + [(a_ini, a_fin)]
    minimo = timedelta(minutes=BLOQUE_MIN)
    huecos = [[redondear(a), b] for a, b in restar([(j_ini, j_fin)], ocupados)]
    return [h for h in huecos if h[1] - h[0] >= minimo], bloques, avisos


def ocupar(huecos, duracion):
    """Reserva la duración en los huecos (los modifica) y devuelve los tramos usados: en el primer hueco donde
    quepa completa o, si no cabe en ninguno, partida entre varios. Puede devolver menos de lo pedido."""
    minimo = timedelta(minutes=BLOQUE_MIN)
    falta = timedelta(minutes=duracion)
    tramos = []
    completo = next((h for h in huecos if h[1] - h[0] >= max(falta, minimo)), None)
    for hueco in ([completo] if completo else huecos):
        if hueco[1] - hueco[0] < minimo:
            continue
        fin = min(hueco[0] + max(falta, minimo), hueco[1])
        if hueco[1] - fin < minimo:
            fin = hueco[1]  # evita dejar un pedacito suelto al final del hueco
        tramos.append((hueco[0], fin))
        falta -= fin - hueco[0]
        hueco[0] = fin
        if falta < minimo:
            break
    return tramos


def orden_del_dia(tareas):
    """Urgentes primero (las más cortas antes, para que salgan temprano); luego las periódicas y las semanales."""
    return sorted(tareas, key=lambda t: (0, t["duracion"]) if t.get("urgente") else (1, frecuencia(t) == "semanal"))


def cabe_todo(huecos, tareas):
    """¿Caben completas todas las tareas en los huecos del día? (se tolera perder menos de un bloque mínimo)"""
    libres = [list(h) for h in huecos]
    for t in orden_del_dia(tareas):
        usados = sum((b - a).total_seconds() / 60 for a, b in ocupar(libres, t["duracion"]))
        if usados <= t["duracion"] - BLOQUE_MIN or not usados:
            return False
    return True


def planificar_dia(dia, citas_dia, asignadas, relleno=None):
    """Propuesta de bloques de un día. asignadas: lo que le tocó en el reparto de la semana (una vez cada una);
    relleno: semanales de la semana con las que se completa la jornada si sobra tiempo."""
    huecos, bloques, avisos = huecos_del_dia(dia, citas_dia)
    minimo = timedelta(minutes=BLOQUE_MIN)
    # Lo que ya está en el calendario ese día (con el mismo título) no se vuelve a proponer
    ya_estan = {etiquetas.normalizar(c["titulo"]) for c in citas_dia
                if c["tipo"] in ("reunion", "propia", "generica") and c.get("accion") != "borrar"}
    nueva = lambda t: etiquetas.normalizar(t["titulo"]) not in ya_estan  # noqa: E731
    cola = orden_del_dia([t for t in asignadas if nueva(t)])

    def agregar(tarea, ini, fin):
        bloques.append({
            "titulo": tarea["titulo"], "categoria": tarea.get("categoria", ""),
            "inicio": ini.isoformat(timespec="minutes"), "fin": fin.isoformat(timespec="minutes"),
            **({"urgente": True} if tarea.get("urgente") else {}),
        })

    # 1) Cada tarea una vez
    pendientes_tareas = []
    for tarea in cola:
        tramos = ocupar(huecos, int(tarea.get("duracion") or 60))
        for ini, fin in tramos:
            agregar(tarea, ini, fin)
        if not tramos:
            pendientes_tareas.append(tarea)

    # 2) Completar siempre la jornada: se repiten las semanales del día y, si hay menos de dos actividades
    #    distintas, se suman otras de la semana para que la jornada no se vaya en una sola.
    distintas = {b["titulo"] for b in bloques if not b.get("almuerzo")}
    repetir = [t for t in cola if frecuencia(t) == "semanal"]
    for t in relleno or []:
        if len(distintas | {r["titulo"] for r in repetir}) >= 2 and repetir:
            break
        if nueva(t) and t["titulo"] not in {r["titulo"] for r in repetir}:
            repetir.append(t)
    repetir = repetir or cola  # sin semanales: se repiten las periódicas del día
    if repetir:
        i = 0
        for hueco in sorted(huecos, key=lambda h: h[0]):
            while hueco[1] - hueco[0] >= minimo:
                tarea = repetir[i % len(repetir)]
                i += 1
                fin = min(hueco[0] + max(minimo, timedelta(minutes=int(tarea.get("duracion") or 60))), hueco[1])
                if hueco[1] - fin < minimo:
                    fin = hueco[1]
                agregar(tarea, hueco[0], fin)
                hueco[0] = fin
    elif any(h[1] - h[0] >= minimo for h in huecos):
        avisos.append("No hay tareas en el catálogo para completar este día")

    # Lo que no cupo queda pendiente: la interfaz lo ubica si se libera espacio
    pendientes = [{k: t.get(k) for k in ("id", "titulo", "categoria", "duracion", "urgente")} for t in pendientes_tareas]
    bloques.sort(key=lambda b: b["inicio"])
    # Une bloques seguidos de la misma tarea (p. ej. cuando se repite para completar la jornada)
    unidos = []
    for b in bloques:
        if unidos and unidos[-1]["titulo"] == b["titulo"] and unidos[-1]["fin"] == b["inicio"]:
            unidos[-1]["fin"] = b["fin"]
        else:
            unidos.append(b)
    return unidos, avisos, pendientes


# ------------------------------------------------------------ Frecuencias del catálogo

def frecuencia(tarea):
    return tarea.get("frecuencia") or "semanal"


def es_semana_cierre(d):
    """Primeros días hábiles del mes: los informes semanales se hacen como cierre de mes."""
    return 1 <= (numero_habil(d) or 0) <= DIAS_HABILES_CIERRE


def como_cierre(tarea, d):
    """La tarea semanal tal como se programa ese día: en semana de cierre lleva el prefijo y la etiqueta de cierre."""
    if not es_semana_cierre(d) or tarea["titulo"].upper().startswith(CIERRE_PREFIJO.strip()):
        return tarea
    return {**tarea, "titulo": f"{CIERRE_PREFIJO}{tarea['titulo']}", "categoria": CIERRE_CATEGORIA}


def es_habil(d):
    return d.weekday() < 5 and d not in FESTIVOS


def habil_desde(d):
    """El mismo día si es hábil; si no, el siguiente día hábil."""
    while not es_habil(d):
        d += timedelta(days=1)
    return d


def numero_habil(d):
    """1 = primer día hábil del mes. None si d no es hábil."""
    if not es_habil(d):
        return None
    return sum(1 for k in range(1, d.day + 1) if es_habil(d.replace(day=k)))


def dias_posibles(tarea, desde, hasta):
    """Días hábiles del rango en los que puede ir una tarea quincenal, mensual o bimestral."""
    f = frecuencia(tarea)
    por_mes = f in ("mensual", "bimestral")
    # Bimestral: igual que la mensual, pero un mes sí y otro no (mes_inicio 1 = ene, mar, may…; 2 = feb, abr, jun…)
    mes_inicio = int(tarea.get("mes_inicio") or 1)
    posibles = []
    d = desde
    while d <= hasta:
        if es_habil(d) and not (f == "bimestral" and (d.month - mes_inicio) % 2):
            if f == "quincenal" or (por_mes and tarea.get("dia_mes")):
                objetivos = tarea.get("dias_mes") or [tarea.get("dia_mes")]
                # Un día 29–31 en un mes más corto se toma como el último día del mes
                ultimo = calendar.monthrange(d.year, d.month)[1]
                if any(habil_desde(d.replace(day=min(int(n), ultimo))) == d for n in objetivos if n):
                    posibles.append(d)
            elif por_mes and tarea.get("habiles"):
                a, b = tarea["habiles"]
                if a <= (numero_habil(d) or 0) <= b:
                    posibles.append(d)
        d += timedelta(days=1)
    return posibles


def lunes_de(d):
    return d - timedelta(days=d.weekday())


def cierre_en_calendario(titulo, d, ya_programadas):
    """¿El cierre de ese informe semanal ya está en el calendario en el mes de d?"""
    fechas = ya_programadas.get(etiquetas.normalizar(CIERRE_PREFIJO + titulo), [])
    return any((f.year, f.month) == (d.year, d.month) for f in fechas)


def dias_semanal(tarea, lunes):
    """Días hábiles que le tocan a un informe semanal en esa semana. Si su día es festivo pasa al siguiente
    día hábil de la semana o, si no hay, al anterior."""
    habiles = [d for d in (lunes + timedelta(days=k) for k in range(5)) if es_habil(d)]
    dias = []
    for k in sorted(tarea.get("dias") or []):
        n = lunes + timedelta(days=k)
        d = next((h for h in habiles if h >= n), habiles[-1] if habiles else None)
        if d and d not in dias:
            dias.append(d)
    return dias


def semanales_de(catalogo, lunes):
    """[(día, tarea)] de los informes semanales de esa semana, con el título que les toca: cierre o seguimiento."""
    salida = []
    for t in catalogo:
        if frecuencia(t) != "semanal":
            continue
        dias = dias_semanal(t, lunes)
        # Un solo cierre por mes: con festivos, la semana anterior pudo llevarlo ya
        antes = {(d.year, d.month) for d in dias_semanal(t, lunes - timedelta(days=7)) if es_semana_cierre(d)}
        cierres = [d for d in dias if es_semana_cierre(d) and (d.year, d.month) not in antes]
        if cierres:
            # Si esa semana lleva el cierre de un informe, no hay además seguimiento del mismo informe
            salida.append((cierres[0], como_cierre(t, cierres[0])))
        else:
            salida += [(d, t) for d in dias]
    return salida


def repartir_periodicas(catalogo, desde, hasta, ya_programadas=None, carga=None):
    """Asigna cada tarea quincenal/mensual/bimestral a un día de su ventana: el de menos carga.
    Devuelve {día: [(tarea, días de su ventana)]}.
    ya_programadas: {título normalizado: [fechas]} de lo que ya está en Outlook en los meses del rango;
    una tarea que ya existe en su mes (o quincena) no se vuelve a proponer.
    carga: minutos ya comprometidos por día (negativos = espacio libre)."""
    ya_programadas = ya_programadas or {}
    carga = dict(carga or {})
    ventanas = []
    for t in catalogo:
        if frecuencia(t) not in ("quincenal", "mensual", "bimestral"):
            continue
        # Una vez por ventana: agrupa los días posibles por (mes, quincena)
        grupos = {}
        for d in dias_posibles(t, desde, hasta):
            clave = (d.year, d.month, 0 if frecuencia(t) != "quincenal" else (1 if d.day >= 16 else 0))
            grupos.setdefault(clave, []).append(d)
        existentes = ya_programadas.get(etiquetas.normalizar(t["titulo"]), [])
        for (anio, mes, quincena), dias in grupos.items():
            if any(f.year == anio and f.month == mes and (frecuencia(t) != "quincenal" or (1 if f.day >= 16 else 0) == quincena)
                   for f in existentes):
                continue  # ya está programada en esa ventana
            ventanas.append((t, dias))
    asignadas = {}
    # Primero las de día fijo; las que tienen varios días posibles se acomodan alrededor
    for t, dias in sorted(ventanas, key=lambda v: (len(v[1]) > 1, not v[0].get("urgente"))):
        elegido = min(dias, key=lambda d: (carga.get(d, 0), d))
        asignadas.setdefault(elegido, []).append((t, dias))
        carga[elegido] = carga.get(elegido, 0) + int(t.get("duracion") or 60)
    return asignadas


def reducir(tarea, factor):
    """La tarea con su duración reducida (múltiplos de PASO_MIN, nunca menos de BLOQUE_MIN)."""
    dur = int(tarea.get("duracion") or 60)
    if factor < 1:
        dur = min(dur, max(BLOQUE_MIN, int(dur * factor) // PASO_MIN * PASO_MIN))
    return {**tarea, "duracion": dur}


def repartir_semana(encargos, huecos):
    """Reparte los encargos de una semana. encargos: [(día, tarea, ventana)]; huecos: {día: huecos libres}.
    Cada tarea va en su día. Las que no caben pasan a otro día de la semana y, si la semana entera no alcanza,
    se reducen las duraciones por igual hasta que entren todas.
    Devuelve ({día: [tareas]}, [(día, tarea)] que no cupieron, factor de duración usado)."""
    dias = sorted(huecos)
    # Primero lo que tiene día fijo (urgentes, periódicas y semanales); lo que tiene varios días posibles se
    # acomoda al final, para que los cierres queden lo más cerca posible de su día
    prioridad = sorted(encargos, key=lambda e: (not e[1].get("urgente"), frecuencia(e[1]) == "semanal"))
    fijos = [e for e in prioridad if len(e[2]) == 1]
    flexibles = [e for e in prioridad if len(e[2]) > 1]

    def intentar(factor):
        plan = {d: [] for d in dias}
        faltan = []

        def poner(d, t):
            if not cabe_todo(huecos[d], plan[d] + [t]):
                return False
            plan[d].append(t)
            return True

        for grupo in (fijos, flexibles):
            reducidas = [(d, reducir(tarea, factor), ventana) for d, tarea, ventana in grupo]
            sobran = [e for e in reducidas if not poner(e[0], e[1])]
            for d, t, ventana in sobran:
                otros = [x for x in ventana if x in plan and x != d] + [x for x in dias if x > d and x not in ventana]
                if frecuencia(t) == "semanal":
                    # Adelantarla es el último recurso, y nunca un seguimiento a un día de cierre
                    otros += [x for x in reversed(dias) if x < d and es_semana_cierre(x) == es_semana_cierre(d)]
                if not any(poner(x, t) for x in otros):
                    faltan.append((d, t))
        return plan, faltan

    mejor = None
    for pct in range(100, 45, -5):
        plan, faltan = intentar(pct / 100)
        if mejor is None or len(faltan) < len(mejor[1]):
            mejor = (plan, faltan, pct / 100)
        if not faltan:
            break
    return mejor


def repartir(catalogo, desde, hasta, citas_por_dia, ya_programadas):
    """Reparto de todo el rango, semana por semana. Devuelve {día: {"asignadas", "relleno", "factor"}}."""
    dias = [desde + timedelta(days=k) for k in range((hasta - desde).days + 1)]
    dias = [d for d in dias if es_habil(d)]
    huecos = {d: huecos_del_dia(d, citas_por_dia.get(d, []))[0] for d in dias}
    normales = {etiquetas.normalizar(t["titulo"]) for t in catalogo if frecuencia(t) == "semanal"}

    def hecha(t, d):
        """El informe semanal ya está en el calendario: el cierre, en su mes; el seguimiento, en su semana."""
        titulo = etiquetas.normalizar(t["titulo"])
        fechas = ya_programadas.get(titulo, [])
        if titulo not in normales:
            return any((f.year, f.month) == (d.year, d.month) for f in fechas)
        if len(t.get("dias") or []) > 1:
            return d in fechas
        # En días de cierre el nombre normal no cuenta (se reemplaza por su versión CIERRE), salvo que el cierre ya esté
        return any(lunes_de(f) == lunes_de(d)
                   and (not es_semana_cierre(f) or cierre_en_calendario(t["titulo"], f, ya_programadas)) for f in fechas)

    semanas = {l: semanales_de(catalogo, l) for l in sorted({lunes_de(d) for d in dias})}
    pendientes = {l: [(d, t) for d, t in ts if d in huecos and not hecha(t, d)] for l, ts in semanas.items()}
    carga = {d: -sum((b - a).total_seconds() / 60 for a, b in huecos[d]) for d in dias}
    for ts in pendientes.values():
        for d, t in ts:
            carga[d] += int(t.get("duracion") or 60)
    periodicas = repartir_periodicas(catalogo, desde, hasta, ya_programadas, carga)

    salida = {}
    originales = {t.get("id"): int(t.get("duracion") or 60) for t in catalogo}
    arrastre = []  # cierres y periódicas que no cupieron en su semana: van al comienzo de la siguiente
    for lunes, semanales in semanas.items():
        de_la_semana = {d: h for d, h in huecos.items() if lunes_de(d) == lunes}
        # Si llega un cierre de la semana anterior, esta semana no lleva seguimiento de ese informe
        con_cierre = {t.get("id") for t in arrastre if frecuencia(t) == "semanal"}
        semanales = [(d, t) for d, t in semanales if t.get("id") not in con_cierre]
        encargos = [(d, t, [d]) for d, t in pendientes[lunes] if t.get("id") not in con_cierre]
        for d in de_la_semana:
            for t, ventana in periodicas.get(d, []):
                # Si ya se movió a otro día de esta semana, no se repite
                if not any(lunes_de(f) == lunes for f in ya_programadas.get(etiquetas.normalizar(t["titulo"]), [])):
                    encargos.append((d, t, ventana))
        primero = min(de_la_semana)
        encargos += [(primero, t, [primero]) for t in arrastre]
        plan, faltan, factor = repartir_semana(encargos, de_la_semana)
        sigue = any(l > lunes for l in semanas)
        ya_arrastradas = {t.get("id") for t in arrastre}  # solo se arrastra una semana, no indefinidamente
        arrastre = []
        for d, t in faltan:
            if sigue and t.get("id") not in ya_arrastradas and etiquetas.normalizar(t["titulo"]) not in normales:
                arrastre.append({**t, "duracion": originales.get(t.get("id"), t["duracion"])})
            else:
                plan[d].append(t)  # queda como pendiente de su día
        for d, asignadas in plan.items():
            # Para completar la jornada: las de ese día y luego las de los días siguientes
            relleno = [t for _, t in sorted(semanales, key=lambda x: (x[0] - d).days % 7)]
            salida[d] = {"asignadas": asignadas, "relleno": relleno, "factor": factor}
    return salida


def minutos_productivos(dia_info):
    """Unión de reuniones aceptadas, propias y bloques (sin almuerzo), también fuera de la jornada."""
    tramos = []
    for c in dia_info["citas"]:
        if c["tipo"] in ("reunion", "propia") and c.get("accion") != "borrar":
            tramos.append((c["inicio"], c["fin"]))
    for b in dia_info["bloques"]:
        if not b.get("almuerzo"):
            tramos.append((b["inicio"], b["fin"]))
    total, hasta = 0, None
    for ini, fin in sorted((datetime.fromisoformat(a), datetime.fromisoformat(b)) for a, b in tramos):
        if fin <= ini:
            continue
        if hasta is None or ini >= hasta:
            total += (fin - ini).total_seconds()
            hasta = fin
        elif fin > hasta:
            total += (fin - hasta).total_seconds()
            hasta = fin
    return total / 60


# ---------------------------------------------------------------------------- API

app = Flask(__name__, static_folder=None)
bloqueo = threading.Lock()  # Outlook COM: una operación a la vez


@app.after_request
def sin_cache(respuesta):
    # La ventana de escritorio (WebView2) no debe reutilizar respuestas viejas de la API
    if request.path.startswith("/api/"):
        respuesta.headers["Cache-Control"] = "no-store"
    return respuesta


class ArchivoDañado(Exception):
    pass


@app.errorhandler(ArchivoDañado)
def archivo_dañado(e):
    return jsonify({"error": str(e)}), 500


def leer_catalogo():
    try:
        return json.loads(CATALOGO.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return []
    except ValueError as e:
        # No se devuelve vacío: al guardar desde la interfaz se perdería lo que tiene el archivo
        raise ArchivoDañado(f"el archivo {CATALOGO} está dañado ({e}). Corrígelo o restáuralo") from e


@app.get("/api/catalogo")
def get_catalogo():
    return jsonify(leer_catalogo())


@app.put("/api/catalogo")
def put_catalogo():
    datos = request.get_json()
    etiquetas.guardar_json(CATALOGO, datos)
    return jsonify({"ok": True})


@app.get("/api/festivos")
def get_festivos():
    """Festivos de Colombia de los años pedidos (para marcarlos en el selector de fechas)."""
    hoy = date.today().year
    desde = int(request.args.get("desde", hoy - 1))
    hasta = int(request.args.get("hasta", hoy + 1))
    return jsonify([{"fecha": d.isoformat(), "nombre": n}
                    for anio in range(desde, hasta + 1) for d, n in festivos_de(anio).items()])


@app.get("/api/reglas-etiquetas")
def get_reglas():
    return jsonify(etiquetas.leer_reglas())


@app.put("/api/reglas-etiquetas")
def put_reglas():
    etiquetas.guardar_reglas(request.get_json())
    return jsonify({"ok": True})


@app.get("/api/categorias")
def get_categorias():
    with bloqueo:
        _, ns = outlook()
        return jsonify(categorias_outlook(ns))


@app.get("/api/semana")
def get_semana():
    """Calendario actual + propuesta de bloques para cada día laborable del rango."""
    desde = date.fromisoformat(request.args["desde"])
    hasta = date.fromisoformat(request.args["hasta"])
    with bloqueo:
        _, ns = outlook()
        citas = leer_rango(ns, desde, hasta)
        etiquetas.cargar_historial(ns)
        # Meses y semanas completos que toca el rango: para no repetir lo que ya está programado
        inicio_mes = min(desde.replace(day=1), lunes_de(desde))
        fin_mes = max((hasta.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1),
                      lunes_de(hasta) + timedelta(days=4))
        del_mes = leer_rango(ns, inicio_mes, fin_mes)
    ya_programadas = {}
    for c in del_mes:
        if c["tipo"] in ("propia", "reunion"):
            ya_programadas.setdefault(etiquetas.normalizar(c["titulo"]), []).append(date.fromisoformat(c["inicio"][:10]))
    catalogo = leer_catalogo()
    # Reuniones y citas propias sin categoría: se les preestablece la sugerida (se guarda al aplicar)
    for c in citas:
        if c["tipo"] in ("reunion", "propia") and not c["categoria"]:
            s = etiquetas.sugerir(c["titulo"], catalogo)
            if s:
                c["categoria_nueva"] = s["categoria"]
                c["sugerida"] = s
    por_dia = {}
    semanales_normales = {etiquetas.normalizar(t["titulo"]) for t in catalogo if frecuencia(t) == "semanal"}
    d = desde
    while d <= hasta:
        if d.weekday() in HORARIO:
            del_dia = [c for c in citas if c["inicio"].startswith(d.isoformat())]
            festivo = d in FESTIVOS
            cierre = es_semana_cierre(d)
            # El almuerzo que ya está en el calendario se conserva (no se borra para crear otro igual).
            # Solo se reemplaza si se cruza con una reunión o cita que se mantiene, o si hay más de uno.
            fijas_dia = [(c["inicio"], c["fin"]) for c in del_dia if c["tipo"] in ("reunion", "propia")]
            almuerzo_conservado = False
            for c in del_dia:
                # En festivos no se borra nada
                c["accion"] = "borrar" if c["tipo"] == "generica" and not festivo else "mantener"
                if c["tipo"] == "almuerzo" and not festivo:
                    cruza = any(a < c["fin"] and c["inicio"] < b for a, b in fijas_dia)
                    c["accion"] = "borrar" if cruza or almuerzo_conservado else "mantener"
                    almuerzo_conservado = almuerzo_conservado or c["accion"] == "mantener"
                # En la semana de cierre, un informe semanal con su nombre normal se reemplaza por su versión CIERRE
                # (si el cierre de ese mes todavía no está en el calendario)
                if cierre and c["tipo"] == "propia" and etiquetas.normalizar(c["titulo"]) in semanales_normales \
                        and not cierre_en_calendario(c["titulo"], d, ya_programadas):
                    c["accion"] = "borrar"
                    c["reemplazo_cierre"] = True
            por_dia[d] = del_dia
        d += timedelta(days=1)

    reparto = repartir(catalogo, desde, hasta, por_dia, ya_programadas)
    dias, avisadas = [], set()
    for d, del_dia in por_dia.items():
        festivo = d in FESTIVOS
        r = reparto.get(d, {"asignadas": [], "relleno": [], "factor": 1})
        bloques, avisos, pendientes = ([], ["Festivo"], []) if festivo else \
            planificar_dia(d, del_dia, r["asignadas"], r["relleno"])
        if r["factor"] < 1 and lunes_de(d) not in avisadas:
            avisadas.add(lunes_de(d))
            avisos.append(f"Semana cargada: duraciones al {round(r['factor'] * 100)} % para que entren todos los informes")
        ini, fin = HORARIO[d.weekday()]
        info = {
            "fecha": d.isoformat(), "festivo": festivo,
            "jornada": [ini.strftime("%H:%M"), fin.strftime("%H:%M")],
            "citas": del_dia, "bloques": bloques, "avisos": avisos, "pendientes": pendientes,
            "asignadas": r["asignadas"], "relleno": r["relleno"],
        }
        info["minutos"] = minutos_productivos(info)
        dias.append(info)
    return jsonify(dias)


@app.post("/api/replanificar")
def replanificar():
    """Vuelve a proponer bloques para un día con las citas que llegan (respeta lo que el usuario marcó)."""
    dia_info = request.get_json()
    d = date.fromisoformat(dia_info["fecha"])
    if d in FESTIVOS:
        return jsonify({"bloques": [], "avisos": ["Festivo: no se proponen actividades"], "pendientes": []})
    citas =[c for c in dia_info["citas"] if c.get("accion") != "borrar"]
    bloques, avisos, pendientes = planificar_dia(d, citas, dia_info.get("asignadas") or [], dia_info.get("relleno") or [])
    return jsonify({"bloques": bloques, "avisos": avisos, "pendientes": pendientes})


@app.post("/api/minutos")
def minutos():
    return jsonify({"minutos": minutos_productivos(request.get_json())})


@app.post("/api/aplicar")
def aplicar():
    """Escribe en Outlook: borra lo marcado, crea los bloques y categoriza reuniones.
    Antes guarda un respaldo de lo que va a borrar."""
    dias = request.get_json()
    # Antes de tocar Outlook: todas las horas de los bloques deben ser válidas (si no, se borraría sin crear)
    malos = []
    for dia in dias:
        for b in dia["bloques"]:
            try:
                if datetime.fromisoformat(b["fin"]) <= datetime.fromisoformat(b["inicio"]):
                    malos.append(b["titulo"])
            except (ValueError, KeyError, TypeError):
                malos.append(b.get("titulo") or "(sin título)")
    if malos:
        return jsonify({"error": "Revisa la hora de inicio/fin de: " + ", ".join(malos[:5])
                                 + ". No se cambió nada en Outlook."}), 400
    RESPALDOS.mkdir(exist_ok=True)
    resultado = {"creados": 0, "borrados": 0, "categorizados": 0, "errores": []}
    respaldo = []
    series_categorizadas = set()
    try:
        _aplicar_en_outlook(dias, resultado, respaldo, series_categorizadas)
    finally:
        # El respaldo se escribe aunque algo falle a mitad de camino
        if respaldo:
            archivo = RESPALDOS / f"borrados_{datetime.now():%Y%m%d_%H%M%S}.json"
            archivo.write_text(json.dumps(respaldo, ensure_ascii=False, indent=2), encoding="utf-8")
            resultado["respaldo"] = str(archivo)
    return _terminar_aplicar(dias, resultado)


def _aplicar_en_outlook(dias, resultado, respaldo, series_categorizadas):
    with bloqueo:
        app_ol, ns = outlook()
        for dia in dias:
            for c in dia["citas"]:
                try:
                    if c.get("accion") == "borrar":
                        item = item_por_id(ns, c["id"])
                        item.Delete()
                        respaldo.append({k: c[k] for k in ("titulo", "inicio", "fin", "categoria", "tipo")})
                        resultado["borrados"] += 1
                    elif c.get("categoria_nueva") is not None and c["categoria_nueva"] != c.get("categoria"):
                        serie = c["id"].split("|", 1)[0]
                        if serie in series_categorizadas:
                            continue  # otra repetición de la misma serie ya se categorizó
                        if poner_categoria(ns, c["id"], c["categoria_nueva"]):
                            series_categorizadas.add(serie)
                        resultado["categorizados"] += 1
                except Exception as e:  # un elemento que falla no detiene el resto
                    resultado["errores"].append(f"{c['titulo']} ({c['inicio']}): {getattr(e, 'strerror', None) or e}")
            for b in dia["bloques"]:
                try:
                    cita = app_ol.CreateItem(OL_APPOINTMENT_ITEM)
                    cita.Subject = b["titulo"]
                    cita.Start = a_outlook(datetime.fromisoformat(b["inicio"]))
                    cita.End = a_outlook(datetime.fromisoformat(b["fin"]))
                    cita.Categories = b.get("categoria") or ""
                    cita.BusyStatus = OL_BUSY
                    cita.ReminderSet = False
                    cita.Save()
                    resultado["creados"] += 1
                except Exception as e:
                    resultado["errores"].append(f"{b['titulo']} ({b['inicio']}): {getattr(e, 'strerror', None) or e}")


def _terminar_aplicar(dias, resultado):
    # Aprendizaje de etiquetas: bloques creados con categoría y reuniones/citas a las que se les cambió
    etiquetas.aprender_varias(
        [(b["titulo"], b.get("categoria")) for dia in dias for b in dia["bloques"] if not b.get("almuerzo")]
        + [(c["titulo"], c.get("categoria_nueva")) for dia in dias for c in dia["citas"]
           if c.get("accion") != "borrar" and c.get("categoria_nueva")]
    )
    return jsonify(resultado)


@app.get("/api/etiquetas-aprendidas")
def get_aprendidas():
    datos = etiquetas.leer_aprendidas()
    lista = [{"clave": k, **v} for k, v in datos.items()]
    return jsonify(sorted(lista, key=lambda a: a.get("ultima", ""), reverse=True))


@app.post("/api/etiquetas-aprendidas")
def post_aprendida():
    """{titulo, categoria}: enseña o corrige una etiqueta a mano."""
    d = request.get_json()
    etiquetas.aprender(d["titulo"], d["categoria"])
    return jsonify({"ok": True})


@app.post("/api/etiquetas-aprendidas/olvidar")
def olvidar_aprendida():
    etiquetas.olvidar(request.get_json()["clave"])
    return jsonify({"ok": True})


import tc_api  # noqa: E402  (pestaña Time Capture)
tc_api.init(app, outlook, bloqueo, item_por_id, poner_categoria, leer_catalogo)


# Interfaz compilada (npm run build)
@app.get("/")
@app.get("/<path:ruta>")
def web(ruta="index.html"):
    if not DIST.exists():
        return "Compila la interfaz: cd web && npm install && npm run build", 404
    destino = DIST / ruta
    return send_from_directory(DIST, ruta if destino.is_file() else "index.html")


if __name__ == "__main__":
    if not os.environ.get("PLANIFICADOR_SIN_NAVEGADOR"):
        threading.Timer(1.0, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True)
