# -*- coding: utf-8 -*-
"""Reportes -- Cobertura Diaria (visitas a PDV), 2026-08-23. Lee de la
tabla Postgres `visitas` (dimension_models.Visita), sincronizada por
pipeline/traer_visitas_historico.py -- ya NO hace falta Excel/Graph para esto.

Mismo criterio que ya usaba MAC/Planning/analisis_visitas_planning.py y
pipeline/alerta_visita_larga.py (geofence_ok = distancia ≤ 200m, Punto
Censo aparte porque no tiene ubicación fija real), reimplementado contra
Postgres en vez de los Excel de Athena."""
import os
import sys
from zoneinfo import ZoneInfo

import pandas as pd
from sqlalchemy import func

from dimension_models import EjecucionFotografica, Persona, Visita, get_session
from fact_models import ClasificacionDiaria
from patron_recurrente import cargar_patron_recurrente, WD_NORM
from scoping import aplicar_filtros_extra, condicion_scope, overrides_supervisor_canal

_AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(_AQUI, "pipeline"))
from historial_cambios import cargar_historial, valor_efectivo  # noqa: E402
# Mismo mapeo que usa el motor (TIPO_NEGOCIO_A_CANAL) para pasar de
# "tipo_negocio" (texto crudo de Athena, ej. "AUTOSERVICIOS") al vocabulario
# canónico de PatronRecurrente.canal_dia (ej. "Autoservicio") -- necesario
# desde 2026-09-22 para buscar en cargar_patron_recurrente() por canal.
from motor_clasificacion import TIPO_NEGOCIO_A_CANAL  # noqa: E402

PERU_TZ = ZoneInfo("America/Lima")  # sin horario de verano -- offset fijo UTC-5
GEOFENCE_MAX_M = 200
# Reglas de "Visita larga" por canal (Davor, 2026-08-29) -- antes 60 min
# parejo para cualquier canal, lo que marcaba como sospechosas visitas
# normales a Autoservicio (tiendas grandes, un mercaderista puede pasar el
# día entero ahí reponiendo/mercadeando) y castigaba a Farmacia/Tradicional
# con un umbral demasiado bajo para una visita real:
#   - Autoservicio: SIN límite -- se excluye directo, ver v_ok más abajo.
#   - Farmacia y Tradicional: 3 horas por PDV.
#   - Tradicional además excluye Almacén/Punto Censo (ver PUNTOS_EXCLUIDOS)
#     -- son paradas largas legítimas, no un PDV real de venta.
UMBRAL_VISITA_LARGA_MIN = 180
UMBRAL_DIAS_CENSO = 3
UMBRAL_DURACION_CENSO_MIN = 120
CIERRE_AUTOMATICO_TD = pd.Timedelta(hours=23, minutes=30, seconds=0)
PUNTOS_EXCLUIDOS = (
    "AMOF", "OVERALL", "PUNTO CENSO", "PUNTO_ANALISIS", "PUNTO ANALISIS", "ALMACEN", "ALMACÉN",
    # "ALM. 10 CHICLAYO", "ALM . 2.COLLIQUE" -- convención real de nombres
    # de almacén (Davor, 2026-08-29), con espaciado inconsistente antes del
    # punto. Regex (no literal) a propósito -- NO debe matchear "ALMANZA"
    # (apellido real que aparece como nombre de punto en los datos), que
    # tiene "ALM" pero sin punto después.
    r"ALM\s*\.",
)
# PDV ficticio que usan los mercaderistas para marcar su hora de almuerzo
# (punto_venta_id="1" en Postgres), no una visita real -- Davor, 2026-10-16:
# "no consideres como visitados en toda la MAC... tampoco que sume en los
# indicadores de cobertura". A diferencia de PUNTOS_EXCLUIDOS (que solo
# excluye del cálculo de "visita larga", ver más abajo), esto se descarta
# por completo en _cargar_visitas() para que desaparezca de TODOS los
# indicadores a la vez, no solo de uno puntual.
PUNTOS_NO_VISITA = ("REFRIGERIO",)


def _cargar_visitas(desde, hasta, usuario_actual, dni_filtro=None,
                     rol_filtro=None, region_filtro=None, supervisor_filtro=None, ciudad_filtro=None, canal_filtro=None):
    """Visitas [desde, hasta] con nombre/región/ciudad ya unidos, acotadas al
    scope de `usuario_actual` (o a un solo `dni_filtro`). Devuelve un
    DataFrame vacío (sin columnas) si no hay nada."""
    # Join tolerante a ceros a la izquierda (Davor, 2026-12-07, hallazgo
    # real: alguien con carnet de extranjería de 9 dígitos en Personas,
    # pero Athena sincronizó la tabla `visitas` con un cero menos -- un
    # JOIN por igualdad exacta la dejaba sin ruta/ejecución fotográfica
    # en el reporte pese a tener visitas GPS reales. motor_clasificacion.py
    # ya resuelve este mismo caso para ClasificacionDiaria remapeando por
    # valor numérico; acá se hace el equivalente en SQL con
    # ltrim(dni, '0'), que compara ambos lados sin ceros a la izquierda
    # sin importar cuántos tenga cada uno.
    session = get_session()
    try:
        query = (
            session.query(
                Visita.dni, Persona.nombre_completo, Persona.ciudad, Persona.supervisor_dni,
                Visita.punto_venta_id, Visita.punto_venta, Visita.tipo_negocio, Visita.cadena, Visita.fecha_inicio,
                Visita.hora_inicio, Visita.hora_fin, Visita.distancia_metros_inicio,
            )
            .join(Persona, func.ltrim(Persona.dni, "0") == func.ltrim(Visita.dni, "0"))
            .filter(Visita.fecha_inicio >= desde, Visita.fecha_inicio <= hasta)
        )
        if dni_filtro:
            query = query.filter(func.ltrim(Visita.dni, "0") == func.ltrim(dni_filtro, "0"))
        else:
            cond_scope = condicion_scope(Persona, usuario_actual)
            if cond_scope is not None:
                query = query.filter(cond_scope)
            query = aplicar_filtros_extra(query, Persona, rol_filtro, region_filtro, supervisor_filtro, ciudad_filtro, canal_filtro)
        filas = query.all()
        if not filas:
            return pd.DataFrame()

        # Override de supervisor por canal (Davor, 2026-08-29) -- ver
        # scoping.overrides_supervisor_canal().
        overrides_sup = overrides_supervisor_canal(session, [f.dni for f in filas], usuario_actual)
        dnis_sup = {f.supervisor_dni for f in filas if f.supervisor_dni}
        dnis_sup |= set(overrides_sup.values())
        nombre_sup = {}
        if dnis_sup:
            nombre_sup = dict(
                session.query(Persona.dni, Persona.nombre_completo).filter(Persona.dni.in_(dnis_sup)).all()
            )
    finally:
        session.close()

    v = pd.DataFrame(filas, columns=[
        "dni", "nombre", "ciudad", "supervisor_dni", "punto_venta_id", "punto_venta", "tipo_negocio", "cadena",
        "fecha_inicio", "hora_inicio", "hora_fin", "distancia_metros_inicio",
    ])
    v = v[~v["punto_venta"].astype(str).str.strip().str.upper().isin(PUNTOS_NO_VISITA)]
    if not len(v):
        return pd.DataFrame()
    v["supervisor_dni_efectivo"] = v["dni"].map(overrides_sup).fillna(v["supervisor_dni"])
    v["supervisor"] = v["supervisor_dni_efectivo"].map(nombre_sup)
    v["fecha_inicio"] = pd.to_datetime(v["fecha_inicio"])
    v["hora_inicio_td"] = pd.to_timedelta(v["hora_inicio"].astype(str), errors="coerce")
    v["hora_fin_td"] = pd.to_timedelta(v["hora_fin"].astype(str), errors="coerce")
    v["geofence_ok"] = v["distancia_metros_inicio"].fillna(99999) <= GEOFENCE_MAX_M
    v["es_censo"] = v["punto_venta"].astype(str).str.upper().str.contains("PUNTO CENSO", na=False)

    # Athena entrega la MISMA visita dos veces mientras está en curso -- una
    # fila apenas empieza (hora_fin literalmente el texto "NaN", no NULL,
    # con lo que estaba resuelto el canal ANTES de que la visita cerrara) y
    # otra cuando cierra, con la hora y (desde 2026-08-29) el tipo_negocio
    # ya corregidos. Antes esto solo se dedupaba dentro de
    # marcaciones_del_dia() -- matriz_cobertura() veía las dos filas sueltas
    # y terminaba mostrando el canal viejo Y el nuevo juntos para el mismo
    # día (caso real: "UNIVERSAL-LOS OLIVOS" salía Farmacia Y Tradicional el
    # mismo día para la misma persona). Se dedupea acá, de una vez para
    # todos los consumidores de _cargar_visitas().
    v["_hora_fin_valida"] = v["hora_fin"].where(v["hora_fin"].notna() & (v["hora_fin"] != "NaN"))
    v = v.sort_values(["dni", "punto_venta_id", "hora_inicio", "_hora_fin_valida"], na_position="first")
    v = v.drop_duplicates(subset=["dni", "punto_venta_id", "fecha_inicio", "hora_inicio"], keep="last")
    v = v.drop(columns=["_hora_fin_valida"])
    return v


def matriz_cobertura(desde, hasta, usuario_actual, rol_filtro=None, region_filtro=None, supervisor_filtro=None, ciudad_filtro=None, canal_filtro=None):
    """PDVs distintos visitados por persona y día -- Punto Censo se cuenta
    aparte (cada relevo es 1, no tiene ubicación real que colapsar), mismo
    criterio que analisis_visitas_planning.py. Devuelve
    (personas, fechas, celdas, categorias) -- celdas: {(dni, fecha): cantidad},
    categorias: {(dni, fecha): ["au"|"farma"|"tradicional"|"censo", ...]} para
    marcar en qué canal(es) trabajó ese día (Davor, 2026-08-23: "resaltar
    cuando son PDVs de AU, de Farma, o día de Punto Censo"; 2026-08-29:
    "que aparezca una T cuando le toca canal tradicional, si visitó 2
    canales el mismo día que también aparezca ahí" -- un día puede traer
    varios tags a la vez, ej. alguien MULTICANAL que visitó Tradicional Y
    Autoservicio el mismo día sale con ambos)."""
    v = _cargar_visitas(desde, hasta, usuario_actual,
                        rol_filtro=rol_filtro, region_filtro=region_filtro, supervisor_filtro=supervisor_filtro,
                        ciudad_filtro=ciudad_filtro, canal_filtro=canal_filtro)
    if not len(v):
        return [], [], {}, {}

    v_normal = v[v["geofence_ok"] & ~v["es_censo"]]
    normal = v_normal.groupby(["dni", "fecha_inicio"])["punto_venta_id"].nunique()
    v_censo = v[v["es_censo"]]
    censo = v_censo.groupby(["dni", "fecha_inicio"]).size()
    total = normal.add(censo, fill_value=0)

    dias_au = set(v_normal[v_normal["tipo_negocio"] == "AUTOSERVICIOS"].groupby(["dni", "fecha_inicio"]).groups.keys())
    dias_farma = set(v_normal[v_normal["tipo_negocio"] == "FARMACIA"].groupby(["dni", "fecha_inicio"]).groups.keys())
    dias_tradicional = set(v_normal[v_normal["tipo_negocio"] == "TRADICIONAL"].groupby(["dni", "fecha_inicio"]).groups.keys())
    dias_censo = set(censo.index)

    info_persona = v.drop_duplicates("dni").set_index("dni")[["nombre", "ciudad", "supervisor"]]
    personas = [
        {"dni": dni, "nombre": row["nombre"], "ciudad": row["ciudad"], "supervisor": row["supervisor"]}
        for dni, row in info_persona.sort_values("nombre").iterrows()
    ]
    fechas = sorted(v["fecha_inicio"].dt.date.unique())
    celdas = {(dni, fecha.date()): int(cant) for (dni, fecha), cant in total.items()}
    categorias = {}
    for (dni, fecha) in total.index:
        clave = (dni, fecha)
        tags = []
        if clave in dias_au:
            tags.append("au")
        if clave in dias_farma:
            tags.append("farma")
        if clave in dias_tradicional:
            tags.append("tradicional")
        if clave in dias_censo:
            tags.append("censo")
        if tags:
            categorias[(dni, fecha.date())] = tags
    return personas, fechas, celdas, categorias


def _formatear_duracion(delta):
    """timedelta -> "1h 20min" / "45 min" -- Davor, 2026-12-04, "Ruta
    mercaderista": tiempo real que pasó en el PDV (hora_fin - hora_inicio).
    Negativo (reloj desincronizado o dato crudo raro) se muestra como 0 min
    en vez de un número negativo sin sentido."""
    minutos = max(0, round(delta.total_seconds() / 60))
    horas, resto = divmod(minutos, 60)
    return f"{horas}h {resto:02d}min" if horas else f"{resto} min"


def marcaciones_del_dia(fecha, usuario_actual, dni_filtro=None, rol_filtro=None, region_filtro=None, supervisor_filtro=None, ciudad_filtro=None, canal_filtro=None):
    """Detalle fila por fila de cada marcación GPS (visita a PDV) de un día
    puntual -- a diferencia de matriz_cobertura() (resumen agregado, un
    número por día), esto es la bitácora cruda: hora de inicio/fin, PDV,
    canal y si quedó dentro del geofence. Para ver a qué hora marcó
    REALMENTE alguien, ej. cuando una corrección manual en "Marcar
    asistencia" no coincide con lo que el aplicativo registró (Davor,
    2026-08-25, sobre un caso real: puso 08:50 a mano pero la marcación
    real fue a las 11:23). No pesa nada -- reusa la misma `_cargar_visitas`
    que ya trae Cobertura, acotada a un solo día en vez de un rango, y el
    volumen por persona/día es de unas pocas visitas, no miles.

    Devuelve (personas, ultima_sync) -- Davor, 2026-12-04: "que aparezca
    la ultima hora de la actualizacion de datos" en Ruta mercaderista.
    `ultima_sync`: el procesado_en más reciente de ClasificacionDiaria
    entre las personas mostradas ese día -- mismo dato de "frescura" que
    ya usa Reporte diario/Marcar asistencia (asistencia.py::_cargar_reporte()),
    no uno nuevo: la tabla `visitas` (de donde sale esta ruta GPS) no
    guarda su propio timestamp de sincronización, pero se actualiza en el
    MISMO paso del pipeline (pipeline_completo.py) que recalcula
    ClasificacionDiaria para ese día, así que ese procesado_en es un proxy
    confiable de "hasta qué hora están al día los datos de hoy". None si
    no hay ninguna fila (ej. el motor todavía no corrió para esa fecha)."""
    v = _cargar_visitas(fecha, fecha, usuario_actual, dni_filtro=dni_filtro,
                        rol_filtro=rol_filtro, region_filtro=region_filtro, supervisor_filtro=supervisor_filtro,
                        ciudad_filtro=ciudad_filtro, canal_filtro=canal_filtro)
    if not len(v):
        return [], None

    # El duplicado de "visita en curso" vs "visita cerrada" ya se resuelve
    # dentro de _cargar_visitas() (se queda con la fila de hora_fin real) --
    # acá solo se recalcula hora_fin_valida para mostrar "en curso" cuando
    # corresponda (si nunca cerró, la única fila que sobrevive es la del
    # "NaN").
    v = v.copy()
    v["hora_fin_valida"] = v["hora_fin"].where(v["hora_fin"].notna() & (v["hora_fin"] != "NaN"))

    # Si además hay una corrección manual cargada ese día (Tabla 3, vía
    # "Marcar asistencia"), se muestra como nota -- para no olvidar que ese
    # día se le puso otra hora a mano, aunque acá se vea la ruta GPS real
    # (Davor, 2026-08-26: "deberia aparecer ahi como detalle, para no
    # olvidar que ese dia yo le coloque otra hora").
    session = get_session()
    try:
        # Lista por dni, no un solo valor (Davor, 2026-09-22, soporte de 2
        # turnos/día) -- un Multicanal puede tener 2 correcciones el mismo
        # día, una por canal; una clave sin desambiguar se pisaba en
        # silencio (dict-comprehension se queda con la última iterada).
        correcciones = {}
        ultima_sync = None
        dnis_sin_ceros = [str(int(d)) for d in v["dni"].unique().tolist() if str(d).isdigit()]
        for c in session.query(ClasificacionDiaria).filter(
            func.ltrim(ClasificacionDiaria.dni, "0").in_(dnis_sin_ceros),
            ClasificacionDiaria.fecha == fecha,
        ).all():
            if c.procesado_en and (ultima_sync is None or c.procesado_en > ultima_sync):
                ultima_sync = c.procesado_en
            if c.fuente_dato == "Corregido manualmente (Tabla 3)":
                correcciones.setdefault(c.dni, []).append(c)

        # Foto "Despues Exhibición Cuidado Femenino" de esa visita (Davor,
        # 2026-12-04: "que aparezca un link para ver la foto del despues de
        # femcare que aparece en el módulo de antes y despues"; 2026-12-04,
        # tras reporte real de GUILLERMO PARIONA IVETTE MARGORIE con el
        # "Despues" cargado en varios PDVs pero el link solo aparecía en 1:
        # "con_ejecucion" exige TAMBIÉN una foto "Antes" -- filtro de
        # Planning, no aplica acá, donde solo importa si existe la foto
        # "Despues" para poder verla, exista o no la de "Antes"). Mismo
        # cruce que usa Planning (dimension_models.EjecucionFotografica),
        # acotado al PDV y fecha de esta ruta en vez de un rango.
        fotos_femenino = dict(
            session.query(EjecucionFotografica.punto_venta_id, EjecucionFotografica.foto_despues_url)
            .filter(
                EjecucionFotografica.punto_venta_id.in_(v["punto_venta_id"].unique().tolist()),
                EjecucionFotografica.fecha == fecha,
                EjecucionFotografica.categoria == "FEMENINO",
                EjecucionFotografica.foto_despues_url.isnot(None),
            )
            .all()
        )
    finally:
        session.close()

    # procesado_en se guarda con func.now() de Postgres -- en UTC, no hora
    # Peru (mismo ajuste que ya hace asistencia.py con este mismo campo).
    ultima_sync_peru = ultima_sync.replace(tzinfo=ZoneInfo("UTC")).astimezone(PERU_TZ) if ultima_sync else None

    personas = []
    for (dni, nombre, ciudad, supervisor), grupo in v.groupby(["dni", "nombre", "ciudad", "supervisor_dni"], dropna=False, sort=False):
        marcaciones = [
            {
                "hora_inicio": row["hora_inicio"],
                # pd.isna(), no "if hora_fin_valida" -- NaN es truthy en
                # Python (bool(float('nan')) == True), así que un chequeo
                # ingenuo dejaba pasar el NaN de pandas hasta la plantilla.
                "hora_fin": None if pd.isna(row["hora_fin_valida"]) else row["hora_fin_valida"],
                "punto_venta": row["punto_venta"], "canal": row["tipo_negocio"],
                "cadena": row["cadena"] if pd.notna(row["cadena"]) else None,
                "geofence_ok": bool(row["geofence_ok"]),
                "distancia": None if pd.isna(row["distancia_metros_inicio"]) else round(row["distancia_metros_inicio"]),
                # "Tiempo en PDV" (Davor, 2026-12-04: "Elimina distancia,
                # mejor coloca ahi el tiempo en el PDV") -- reemplaza la
                # columna de distancia en la tabla; la distancia en sí
                # queda igual arriba (se usa en el tooltip de "Fuera de
                # rango"). None mientras la visita sigue "en curso" (sin
                # hora_fin válida todavía), igual que `hora_fin`.
                "tiempo_pdv": (
                    _formatear_duracion(row["hora_fin_td"] - row["hora_inicio_td"])
                    if pd.notna(row["hora_fin_valida"]) else None
                ),
                "foto_femenino_url": fotos_femenino.get(row["punto_venta_id"]),
            }
            for _, row in grupo.sort_values("hora_inicio_td").iterrows()
        ]
        correcciones_dni = correcciones.get(dni, [])
        correccion_manual = None
        if len(correcciones_dni) == 1:
            correccion = correcciones_dni[0]
            partes = []
            if correccion.entrada_real:
                partes.append(f"entrada {correccion.entrada_real[:5]}")
            if correccion.salida_real:
                partes.append(f"salida {correccion.salida_real[:5]}")
            correccion_manual = " y ".join(partes) if partes else None
        elif len(correcciones_dni) > 1:
            # Multicanal con 2 turnos corregidos el mismo día -- una nota
            # por turno, con su canal, para no esconder ninguna de las 2.
            notas_por_turno = []
            for correccion in correcciones_dni:
                partes = []
                if correccion.entrada_real:
                    partes.append(f"entrada {correccion.entrada_real[:5]}")
                if correccion.salida_real:
                    partes.append(f"salida {correccion.salida_real[:5]}")
                if partes:
                    notas_por_turno.append(f"{correccion.canal_turno}: " + " y ".join(partes))
            correccion_manual = " · ".join(notas_por_turno) if notas_por_turno else None

        personas.append({
            "dni": dni, "nombre": nombre, "ciudad": ciudad,
            "supervisor": grupo["supervisor"].iloc[0], "marcaciones": marcaciones,
            "correccion_manual": correccion_manual,
        })
    personas.sort(key=lambda p: (p["nombre"] or "").title())
    return personas, ultima_sync_peru


def alertas_cobertura(desde, hasta, usuario_actual, dni_filtro=None,
                       rol_filtro=None, region_filtro=None, supervisor_filtro=None, ciudad_filtro=None, canal_filtro=None):
    """Visita larga (última visita del día > UMBRAL_VISITA_LARGA_MIN y antes
    de la hora de salida programada -- Autoservicio exento, ver comentario
    en UMBRAL_VISITA_LARGA_MIN) + abuso de Punto Censo -- mismo cálculo que
    ya hacía (y descartaba) pipeline/alerta_visita_larga.py, ahora contra
    Postgres. Mismo shape de dict que alertas.py::alertas_periodo() para
    poder mezclarse en la misma lista."""
    v = _cargar_visitas(desde, hasta, usuario_actual, dni_filtro=dni_filtro,
                        rol_filtro=rol_filtro, region_filtro=region_filtro, supervisor_filtro=supervisor_filtro,
                        ciudad_filtro=ciudad_filtro, canal_filtro=canal_filtro)
    if not len(v):
        return []

    idx_historial = cargar_historial()
    session = get_session()
    try:
        # .get() sobre este mapa devuelve None tanto si falta la clave como
        # si el valor guardado ES None -- no hace falta filtrar los None acá.
        salida_prog_map = cargar_patron_recurrente(session, "hora_salida_prog")
    finally:
        session.close()

    alertas = []

    # -- Visita larga --
    patron_excluido = "|".join(PUNTOS_EXCLUIDOS)
    v_ok = v[
        v["geofence_ok"] & (v["hora_fin_td"] != CIERRE_AUTOMATICO_TD)
        & (v["tipo_negocio"] != "AUTOSERVICIOS")
        & ~v["punto_venta"].astype(str).str.upper().str.contains(patron_excluido, na=False)
    ].copy()
    if len(v_ok):
        v_ok["duracion_min"] = (v_ok["hora_fin_td"] - v_ok["hora_inicio_td"]).dt.total_seconds() / 60
        idx_ultima = v_ok.groupby(["dni", "fecha_inicio"])["hora_inicio_td"].idxmax()
        ultimas = v_ok.loc[idx_ultima]
        por_persona = {}
        for _, row in ultimas.iterrows():
            weekday = row["fecha_inicio"].weekday()
            # canal en la clave (Davor, 2026-09-22, 2 turnos/día) -- ver
            # cargar_patron_recurrente(). tipo_negocio (Athena) mapeado al
            # mismo vocabulario canónico que usa PatronRecurrente.canal_dia.
            canal_visita = TIPO_NEGOCIO_A_CANAL.get(row["tipo_negocio"])
            salida_prog = salida_prog_map.get((row["dni"], WD_NORM.get(weekday), canal_visita))
            salida_prog = valor_efectivo(idx_historial, row["dni"], "Hora salida programada", row["fecha_inicio"], salida_prog, canal=canal_visita)
            if salida_prog is None:
                continue
            salida_prog_td = pd.to_timedelta(str(salida_prog))
            if row["duracion_min"] > UMBRAL_VISITA_LARGA_MIN and row["hora_inicio_td"] < salida_prog_td:
                por_persona.setdefault(row["dni"], []).append(row)
        for dni, filas_persona in por_persona.items():
            cantidad = len(filas_persona)
            nombre = filas_persona[0]["nombre"]
            alertas.append({
                "dni": dni, "nombre": nombre, "tipo": "visita_larga",
                "cantidad": cantidad, "nivel": max(1, cantidad // 3),
                "mensaje": f"Última visita del día inusualmente larga ({cantidad}x este periodo, antes de la hora de salida programada)",
                "fechas": sorted(f["fecha_inicio"].strftime("%d/%m") for f in filas_persona),
                "motivos": sorted({f"{f['punto_venta']} ({f['duracion_min']:.0f} min)" for f in filas_persona}),
            })

    # -- Punto Censo --
    censo = v[v["es_censo"]].copy()
    if len(censo):
        censo["duracion_min"] = (censo["hora_fin_td"] - censo["hora_inicio_td"]).dt.total_seconds() / 60
        resumen = censo.groupby("dni").agg(
            nombre=("nombre", "first"),
            dias_distintos=("fecha_inicio", "nunique"),
            duracion_max_min=("duracion_min", "max"),
            duracion_total_min=("duracion_min", "sum"),
        )
        alertados = resumen[
            (resumen["dias_distintos"] > UMBRAL_DIAS_CENSO) | (resumen["duracion_max_min"] > UMBRAL_DURACION_CENSO_MIN)
        ]
        for dni, row in alertados.iterrows():
            alertas.append({
                "dni": dni, "nombre": row["nombre"], "tipo": "punto_censo",
                "cantidad": int(row["dias_distintos"]), "nivel": max(1, int(row["dias_distintos"]) // UMBRAL_DIAS_CENSO),
                "mensaje": f"Uso de Punto Censo por encima de lo esporádico ({int(row['dias_distintos'])} días distintos, {row['duracion_total_min']:.0f} min en total)",
                "fechas": sorted(f.strftime("%d/%m") for f in censo[censo["dni"] == dni]["fecha_inicio"].unique()),
                "motivos": [],
            })

    return alertas
