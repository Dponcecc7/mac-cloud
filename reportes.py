# -*- coding: utf-8 -*-
"""Blueprint de reportes nuevos para supervisores (2026-08-22, lista de
ideas de Davor) -- Horas semanales (#2) primero; Alertas (#1) y Ficha del
trabajador (#6) se agregan en los siguientes pasos del mismo plan."""
import calendar
import datetime as dt
import io
import os
import re
import sys
import traceback

import openpyxl
import pandas as pd
from flask import Blueprint, abort, flash, redirect, request, render_template, send_file, url_for
from flask_login import current_user, login_required
from openpyxl.styles import Alignment, Font, PatternFill
from sqlalchemy.orm import aliased

from alertas import alertas_periodo, SALIDA_ANTICIPADA_MIN, UMBRAL_CUMPLIMIENTO_BAJO
from asistencia import _cargar_reporte, _estado_base, _fecha_mas_reciente_con_datos, _homologar_motivo, _motivos_descanso, _motivos_falta, historico_persona
from cobertura import _cargar_visitas, marcaciones_del_dia, matriz_cobertura
from cobertura_posiciones import tiempo_cobertura_posiciones
from dimension_models import (
    CompensacionHoras, HistorialCambio, Persona, PatronRecurrente, asegurar_tabla_compensaciones, get_session,
)
from excel_safety import fila_segura
from fact_models import ClasificacionDiaria
from historial import CAMPOS_VALIDOS, DIAS_SEMANA as DIAS_SEMANA_HISTORIAL
from horas_semanales import (
    calcular_detalle_semana, compensaciones_del_mes, formatear_horas, resumen_por_persona, semana_iso,
)
from patron_recurrente import sin_acentos
from permisos import requiere_analista_admin, requiere_pagina
from planning import (
    COLUMNAS_MAYORISTA_ESPERADAS, COLUMNAS_MINORISTA_ESPERADAS,
    aplicar_reemplazos_vigentes, cumplimiento_ruta_dia, guardar_planning, parsear_planning, personal_activo,
    pdvs_con_ejecucion_fotografica,
    planning_del_periodo, pdvs_detalle, pdvs_ejecutados_fuera_planning, pdvs_fuera_planning, pdvs_pendientes,
    pdvs_pendientes_ejecucion, periodos_disponibles,
    reasignar_mercaderista, reasignar_pdv, resumen_planning, resumen_por_mercaderista, valores_filtrables,
    visitas_tradicional,
)
from proyecciones import estacionalidad_faltas, filas_dni_dia_semana_estado, necesidad_contratacion, ranking_proxima_falta, score_riesgo_rotacion, tasa_rotacion_por_ciudad, tasa_rotacion_por_supervisor
from recomendaciones import insights_equipo, resumen_perfil_equipo
from scoping import CANALES_FILTRABLES, aplicar_filtros_extra, canonizar_canal, condicion_scope, overrides_supervisor_canal
from vacaciones import calcular_viajes_vacaciones

_AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(_AQUI, "pipeline"))
from historial_cambios import cargar_historial, valor_efectivo  # noqa: E402

bp = Blueprint("reportes", __name__, url_prefix="/reportes")

DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

# Mismo texto corto que ya usa Asistencia diaria (asistencia.html) para el
# badge de estado -- Davor pidió que la Ficha del trabajador "jale el mismo
# formato" en vez de mostrar el estado crudo ("ASISTIÓ A TIEMPO", 2026-08-24).
ESTADO_CORTO = {"ASISTIÓ A TIEMPO": "Asistió", "TARDANZA": "Tardanza", "FALTA": "Falta", "VACANTE": "Vacante", "VACACIONES": "Vacaciones"}


def _estado_corto(estado_base, comentario):
    """Igual que ESTADO_CORTO.get(...), pero distingue "Descanso médico" de
    un "Descanso" genérico (Davor, 2026-10-06) -- mismo criterio que
    _codigo_tareo() ya usa para DM vs D más abajo, y el mismo fix que ya se
    aplicó en Reporte diario (asistencia.html) -- acá faltaba replicarlo
    para "Detalle día a día" de la Ficha. sin_acentos(): "médico" con tilde
    nunca contiene la subcadena "medic" sin tilde."""
    if estado_base == "DESCANSO" and comentario and "medic" in sin_acentos(str(comentario)):
        return "Descanso médico"
    return ESTADO_CORTO.get(estado_base, estado_base.title())


def _canal_del_dia(canal_esperado, canales_marcados):
    """Qué canal(es) trabajó la persona ESE día puntual -- mismo criterio
    que asistencia.py::_canal_para_mostrar() (prioriza canales_marcados,
    el canal REAL de la visita GPS, con "Otro" descartado; cae a
    canal_esperado -- lo programado -- cuando no hay marcación real, ej.
    Falta/Vacante/Descanso/Vacaciones), pero unido con "/" en vez de ", "
    (Davor, 2026-10-09: "si vió 2 canales pon los canales correspondientes
    como por ejemplo: Tradicional/Autoservicio") para la tabla de
    Tardanzas y salidas anticipadas de la Ficha."""
    if canales_marcados:
        partes = []
        for p in str(canales_marcados).split(","):
            p = p.strip()
            if not p or p == "Otro":
                continue
            canon = (canonizar_canal(p) or p).title()
            if canon not in partes:
                partes.append(canon)
        if partes:
            return "/".join(partes)
    if canal_esperado:
        return (canonizar_canal(canal_esperado) or canal_esperado).title()
    return "—"

# Mismo vocabulario que ya usa la vista "Tareo" de One Page (F/PC/T/V/DM/A/—)
# -- Davor, 2026-08-26: "cuando entro a ver el personal... me deberia salir
# como un tareo... algo asi como la vista de One Page".
def _codigo_tareo(estado_base, comentario):
    # sin_acentos(), no .lower() a secas (Davor, 2026-09-14, misma
    # auditoría de "cruces rotos por mayúsculas/tildes") -- "médico" con
    # tilde real nunca contiene la subcadena "medic" (m-e-d-i-c sin tilde),
    # así que los chequeos de "medic in comentario_norm" de más abajo
    # daban falso para el texto real "Descanso médico"/"Falta - Descanso
    # médico", sin importar el estado.
    comentario_norm = sin_acentos(str(comentario)) if pd.notna(comentario) else ""
    # "DESCANSO" es un estado_base PROPIO que escribe motor_clasificacion.py
    # (clasificar_dia()) cuando el comentario del supervisor empieza con
    # "Descanso" -- a propósito NO es un sub-tipo de "FALTA" (no cuenta como
    # negativo en el indicador de asistencia). Hallazgo real, 2026-09-14: el
    # primer intento de esto (mismo día) asumía sin verificar que vivía
    # anidado bajo FALTA -- nunca coincidía con ningún registro real de
    # Descanso, código muerto. "DM" (descanso médico, con sustento) vs "D"
    # (descanso semanal registrado a propósito para Autoservicio, cuyo
    # Patrón cubre los 7 días -- Tradicional/Farmacia tienen el domingo
    # libre implícito, no necesitan este registro) -- mismo criterio que
    # alertas.py::_tiene_descanso_registrado().
    if estado_base == "DESCANSO":
        return ("DM", "info") if "medic" in comentario_norm else ("D", "info")
    if estado_base == "FALTA":
        # Caso legado, no relacionado con lo de arriba: "Falta - Descanso
        # médico" es un artefacto del cierre automático de reemplazo.py
        # (reemplazo_submit(), ya corregido) que reusaba el motivo_baja de
        # alguien de baja por licencia médica como comentario de Falta del
        # día -- datos históricos ya existentes, no se van a re-clasificar.
        if "descanso" in comentario_norm and "medic" in comentario_norm:
            return "DM", "info"
        return "F", "bad"
    if estado_base == "TARDANZA":
        return "T", "warn"
    if estado_base == "VACANTE":
        return "PC", "muted"
    if estado_base == "VACACIONES":
        return "V", "info"
    if estado_base == "ASISTIÓ A TIEMPO":
        return "A", "ok"
    return "?", "muted"


def _patron_semanal(dni):
    """[{dia, trabaja, turnos: [{entrada, salida, canal, hubo_cambio,
    entrada_efectiva, salida_efectiva, canal_efectivo}, ...]}, ...]
    lunes..domingo -- Patrón Recurrente base de `dni` más el valor EFECTIVO
    hoy (mismo valor_efectivo()/cargar_historial() que ya usa el motor/
    Horas semanales/Cobertura para aplicar un override de Historial de
    cambios). Usado por reportes_ficha.html ("Patrón recurrente actual") y
    por ficha() para saber si el domingo es descanso implícito en "Tareo
    del mes" (domingo sin fila acá = sin Patrón ese día).

    `turnos` es una lista, no un solo valor (Davor, 2026-09-22, soporte de
    Multicanal) -- un día puede tener MÁS de una fila de Patrón (un canal
    por fila, ver PatronRecurrente.__table_args__), caso real: Maritza (dni
    46064286) ve Autoservicio Y Tradicional los lunes/miércoles/viernes con
    el MISMO horario. Antes esta función armaba un dict {día: fila}, que
    para un día con 2 filas se quedaba en silencio con la ÚLTIMA leída de
    la base y perdía la otra -- invisible en la Ficha aunque la fila
    existiera. `canal=canal_base` en cada valor_efectivo() (antes no se
    pasaba, quedaba en canal=None) es el mismo criterio que
    motor_clasificacion.py::clasificar_dia() usa para no aplicarle a un
    turno un override de Historial pensado para OTRO turno del mismo día
    (canal específico distinto al de esta fila)."""
    session = get_session()
    try:
        filas_por_dia = {}
        for p in session.query(PatronRecurrente).filter_by(dni=dni).order_by(PatronRecurrente.canal_dia).all():
            filas_por_dia.setdefault(sin_acentos(p.dia_semana), []).append(p)
    finally:
        session.close()
    idx_historial = cargar_historial()
    hoy_patron = dt.date.today()
    resultado = []
    for wd, dia_es in enumerate(DIAS_ES):
        dia_norm = sin_acentos(dia_es)
        filas = filas_por_dia.get(dia_norm, [])
        # Fecha real más reciente que cae en ese día de semana -- hace
        # falta una fecha concreta para que valor_efectivo() pueda evaluar
        # si un override "solo los lunes" está vigente hoy.
        fecha_ref = hoy_patron - dt.timedelta(days=(hoy_patron.weekday() - wd) % 7)

        turnos = []
        for fila in filas:
            entrada_base = fila.hora_entrada_prog.strftime("%H:%M") if fila.hora_entrada_prog else None
            salida_base = fila.hora_salida_prog.strftime("%H:%M") if fila.hora_salida_prog else None
            canal_base = fila.canal_dia

            entrada_efectiva = valor_efectivo(idx_historial, dni, "Hora entrada programada", fecha_ref, entrada_base, canal=canal_base)
            salida_efectiva = valor_efectivo(idx_historial, dni, "Hora salida programada", fecha_ref, salida_base, canal=canal_base)
            canal_efectivo = valor_efectivo(idx_historial, dni, "Canal del día", fecha_ref, canal_base, canal=canal_base)
            entrada_efectiva = entrada_efectiva[:5] if entrada_efectiva else None
            salida_efectiva = salida_efectiva[:5] if salida_efectiva else None

            hubo_cambio = (
                (entrada_efectiva or "") != (entrada_base or "")
                or (salida_efectiva or "") != (salida_base or "")
                or (canal_efectivo or "").strip().upper() != (canal_base or "").strip().upper()
            )
            turnos.append({
                "entrada": entrada_base, "salida": salida_base, "canal": canal_base,
                "hubo_cambio": hubo_cambio,
                "entrada_efectiva": entrada_efectiva, "salida_efectiva": salida_efectiva, "canal_efectivo": canal_efectivo,
            })
        resultado.append({"dia": dia_es, "trabaja": len(turnos) > 0, "turnos": turnos})
    return resultado


COLUMNAS_HORAS = [
    ("nombre", "Nombre"), ("dni", "DNI"), ("supervisor", "Supervisor"), ("ciudad", "Ciudad"), ("region", "Región"),
    ("dias_activos", "Días activos"),
    ("dias_falta_vacante", "Días Falta/Vacante"),
    ("dias_tardanza", "Días tardanza"), ("tardanzas_recuperadas", "Tardanzas recuperadas"),
    ("dias_salida_temprana", "Días salida anticipada"), ("salidas_cumplieron", "Salidas que cumplieron su horario"),
    ("dias_compensados", "Días compensados"),
    ("horas_trabajadas", "Horas trabajadas"),
    ("horas_a_trabajar", "Horas a trabajar"), ("horas_a_trabajar_sin_faltas", "Horas a trabajar sin faltas"),
    ("diferencia_h", "Diferencia (h)"), ("pct_cumplimiento", "% Cumplimiento"),
    ("pct_cumplimiento_sin_faltas", "% Cumplimiento sin faltas"),
]


COLUMNAS_HORAS_DURACION = {"horas_trabajadas", "horas_a_trabajar", "horas_a_trabajar_sin_faltas"}


def _filtros_admin():
    """Filtros de Supervisor/Región/Rol/Ciudad para las 4 pestañas de
    Reportes -- admin y analista (Davor, 2026-08-24: "solo debe haber
    filtros para el perfil admin, para los supervisores no debe haber
    filtros"; 2026-08-25, unificado con Marcar asistencia: "solo para el
    analista y admin, para supervisor no" + "agrega tambien filtros de
    ciudad"). Para supervisor devuelve todo vacío -- las plantillas ocultan
    la barra de filtros cuando `roles_disponibles` (etc.) viene vacío. Los
    desplegables se acotan con condicion_scope() igual que la data real --
    sin esto, un analista vería nombres de supervisores/regiones de OTROS
    clientes en el desplegable aunque elegirlos no devolviera nada.
    Devuelve (filtro_args, roles_disponibles, regiones_disponibles,
    supervisores_disponibles, ciudades_disponibles, canales_disponibles).

    `canal` (Davor, 2026-08-29) -- SOLO para admin: "en mi caso que soy
    admin, debo tener un filtro para ver Tradicional, Farmacia y AU". Un
    analista de canal ya está acotado a su canal_asignado por
    condicion_scope(), no tiene sentido que además elija -- por eso
    `canales_disponibles` viene vacío para cualquiera que no sea admin
    (mismo criterio que ya oculta la barra entera para supervisor).

    Davor, 2026-10-29 ("que los filtros sean cruzados"): cada desplegable
    se acota además por los OTROS filtros ya elegidos -- si Región=Sur está
    seleccionado, Ciudad/Supervisor/Rol solo muestran valores que de verdad
    existen en el Sur, no todo el universo. Canal queda afuera a propósito
    (sigue siendo la lista fija CANALES_FILTRABLES, ver arriba -- no tiene
    sentido "cruzarlo" contra sí mismo ni ocultar un canal real solo porque
    0 personas lo tienen con el resto de filtros puestos)."""
    if current_user.rol == "supervisor":
        return {"rol": "", "region": "", "supervisor": "", "ciudad": "", "canal": ""}, [], [], [], [], []

    es_admin = current_user.rol == "admin"
    filtro_args = {
        "rol": request.args.get("rol") or "",
        "region": request.args.get("region") or "",
        "supervisor": request.args.get("supervisor") or "",
        "ciudad": request.args.get("ciudad") or "",
        "canal": (request.args.get("canal") or "") if es_admin else "",
    }
    session = get_session()
    try:
        cond_scope = condicion_scope(Persona, current_user)

        def _query_otros_filtros(excluir):
            """Query de Persona con el scope del usuario + todos los
            filtro_args YA elegidos, EXCEPTO `excluir` -- así el propio
            desplegable no se acota contra su propia selección."""
            q = session.query(Persona)
            if cond_scope is not None:
                q = q.filter(cond_scope)
            return aplicar_filtros_extra(
                q, Persona,
                rol_filtro=filtro_args["rol"] if excluir != "rol" else None,
                region_filtro=filtro_args["region"] if excluir != "region" else None,
                supervisor_filtro=filtro_args["supervisor"] if excluir != "supervisor" else None,
                ciudad_filtro=filtro_args["ciudad"] if excluir != "ciudad" else None,
                canal_filtro=filtro_args["canal"] if excluir != "canal" else None,
            )

        def _valores(columna, excluir):
            q = _query_otros_filtros(excluir).with_entities(columna).filter(columna.isnot(None))
            return sorted({v for (v,) in q.distinct().all() if v})

        roles_disponibles = _valores(Persona.rol, "rol")
        regiones_disponibles = _valores(Persona.region, "region")
        ciudades_disponibles = _valores(Persona.ciudad, "ciudad")

        SupervisorPersona = aliased(Persona)
        q_sup = (
            _query_otros_filtros("supervisor")
            .join(SupervisorPersona, SupervisorPersona.dni == Persona.supervisor_dni)
            .filter(Persona.supervisor_dni.isnot(None))
            .with_entities(Persona.supervisor_dni, SupervisorPersona.nombre_completo)
        )
        supervisores_disponibles = sorted(set(q_sup.distinct().all()), key=lambda t: (t[1] or "").title())
    finally:
        session.close()
    canales_disponibles = CANALES_FILTRABLES if es_admin else []
    return filtro_args, roles_disponibles, regiones_disponibles, supervisores_disponibles, ciudades_disponibles, canales_disponibles


def _semana_desde_query():
    """Lee ?semana=2026-W34 (formato de <input type=week>) -- si falta o es
    inválido, usa la semana ISO actual."""
    hoy = dt.date.today()
    semana_str = request.args.get("semana", "")
    if len(semana_str) == 8 and semana_str[4] == "-" and semana_str[5] == "W":
        try:
            anio, num = int(semana_str[:4]), int(semana_str[6:])
            desde, hasta = semana_iso(anio, num)
            return desde, hasta, semana_str
        except ValueError:
            pass
    anio, num, _ = hoy.isocalendar()
    desde, hasta = semana_iso(anio, num)
    return desde, hasta, f"{anio}-W{num:02d}"


def _excluir_hoy_por_defecto():
    """Lee ?excluir_hoy=, tildado por defecto (Davor, 2026-12-04: "por
    default en toda la mac que venga marcado No considerar hoy").
    El checkbox manda un input oculto homónimo ANTES que el checkbox, con
    value="" -- así al destildar y reenviar el formulario llega
    "excluir_hoy=" (sin el "1" del checkbox) en vez de desaparecer el
    parámetro por completo, que es indistinguible de "todavía no se tocó
    nada". getlist() distingue los tres casos: parámetro ausente (primera
    carga, sin querystring) -> tildado por defecto; presente con "1" en
    algún valor -> tildado; presente sin ningún "1" -> destildado."""
    valores = request.args.getlist("excluir_hoy")
    return ("1" in valores) if valores else True


def _periodo_horas_desde_query():
    """Semana, mes o rango de días para "Horas programadas vs trabajadas"
    (Davor, 2026-10-09: "coloquemos una opción de seleccionar todo el mes
    también, no solo semana"; 2026-11-05: "aca para seleccionar por días
    del mes" -- un tercer modo con ?desde=&hasta= de calendario libre,
    para no estar atado a semana ISO completa ni mes calendario completo).
    ?modo=mes usa _mes_desde_query(); ?modo=rango usa
    _rango_mes_actual_por_defecto() (ya existente, mismo criterio que
    "Recomendaciones": sin params, día 1 del mes actual hasta hoy).
    calcular_detalle_semana()/resumen_por_persona() no necesitan cambios --
    ya reciben un desde/hasta genérico, da igual el tamaño del rango.

    Devuelve siempre los TRES pares (semana_str, mes_str Y desde_rango/
    hasta_rango), sin importar el modo activo -- así cada <input> conserva
    su propio último valor elegido al alternar entre modos, en vez de
    resetearse al actual. `incluye_hoy` (para que la plantilla sepa si
    tiene sentido mostrar el checkbox de abajo) es sobre el periodo SIN
    ajustar -- aunque se haya pedido excluir_hoy=1 y `hasta` ya haya
    bajado un día, la pregunta sigue siendo "¿hoy caía originalmente en
    este periodo?"."""
    modo = request.args.get("modo")
    modo = modo if modo in ("mes", "rango") else "semana"
    desde_sem, hasta_sem, semana_str = _semana_desde_query()
    desde_mes, hasta_mes, mes_str = _mes_desde_query()
    desde_rango, hasta_rango = _rango_mes_actual_por_defecto()
    if modo == "mes":
        desde, hasta = desde_mes, hasta_mes
    elif modo == "rango":
        desde, hasta = desde_rango, hasta_rango
    else:
        desde, hasta = desde_sem, hasta_sem

    # "No considerar hoy" (Davor, 2026-10-10: "como hoy estan trabajando
    # tambien considera el día y el avance se muestra mal... el día aun
    # esta en curso") -- si el periodo elegido llega hasta hoy (semana o
    # mes actual), un mercaderista que todavía no terminó su turno
    # aparece con 0h trabajadas contra el día completo de "horas a
    # trabajar", arrastrando el % para abajo por un día que ni siquiera
    # terminó. Solo tiene efecto cuando hoy realmente está incluido en el
    # rango -- si se está mirando un mes/semana ya pasada, no cambia nada.
    hoy = dt.date.today()
    incluye_hoy = desde <= hoy <= hasta
    excluir_hoy = _excluir_hoy_por_defecto()
    if excluir_hoy and incluye_hoy:
        hasta = hoy - dt.timedelta(days=1)

    return modo, desde, hasta, semana_str, mes_str, incluye_hoy, excluir_hoy, desde_rango, hasta_rango


@bp.get("/horas")
@requiere_pagina("reportes_horas")
def horas():
    modo, desde, hasta, semana_str, mes_str, incluye_hoy, excluir_hoy, desde_rango, hasta_rango = _periodo_horas_desde_query()
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    # "Solo activos" (Davor, 2026-10-09: "filtro, para mostrar solo a los
    # activos") -- alguien que este mes/semana estuvo Activo y después se
    # dio de baja sigue teniendo filas reales de ClasificacionDiaria de
    # cuando sí trabajaba, así que seguía apareciendo en la tabla aunque
    # ya no esté activo hoy.
    solo_activos = request.args.get("solo_activos") == "1"
    estado_filtro = "Activo" if solo_activos else None
    # "Solo días trabajados en ese canal" (Davor, 2026-10-16: "agregar la
    # condicional del dashboard") -- mismo checkbox que ya tenía el
    # Dashboard junto al filtro de Canal, ver horas_semanales.
    # calcular_detalle_semana(canal_dia_estricto=...).
    canal_dia_estricto = request.args.get("canal_dia") == "1"
    filtro_args["canal_dia"] = "1" if canal_dia_estricto else ""
    detalle = calcular_detalle_semana(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"], estado_filtro=estado_filtro,
        canal_dia_estricto=canal_dia_estricto,
    )
    resumen = resumen_por_persona(detalle)
    filas = resumen.to_dict("records") if len(resumen) else []
    # Semana de contexto para el link "Ver detalle día a día" de cada fila
    # (reportes.ficha espera una semana puntual, no un mes) -- la que
    # contiene `hasta`: en modo semana es exactamente la elegida: en modo
    # mes, la última semana del mes (o la actual, si el mes elegido es el
    # actual) -- mejor default que "la semana de hoy" sin relación con el
    # mes que se está mirando.
    anio_ctx, num_ctx, _ = hasta.isocalendar()
    semana_contexto = f"{anio_ctx}-W{num_ctx:02d}"
    return render_template(
        "reportes_horas.html", usuario=current_user, activo="horas",
        modo=modo, semana_str=semana_str, mes_str=mes_str, semana_contexto=semana_contexto,
        desde_rango_str=desde_rango.isoformat(), hasta_rango_str=hasta_rango.isoformat(),
        desde=desde, hasta=hasta, filas=filas, solo_activos=solo_activos, canal_dia_estricto=canal_dia_estricto,
        incluye_hoy=incluye_hoy, excluir_hoy=excluir_hoy,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


@bp.get("/horas/exportar")
@requiere_pagina("reportes_horas")
def horas_exportar():
    modo, desde, hasta, semana_str, mes_str, _incluye_hoy, _excluir_hoy, _desde_rango, _hasta_rango = _periodo_horas_desde_query()
    if modo == "mes":
        periodo_str = mes_str
    elif modo == "rango":
        periodo_str = f"{desde.isoformat()}_a_{hasta.isoformat()}"
    else:
        periodo_str = semana_str
    filtro_args, _roles_disp, _regiones_disp, _supervisores_disp, _ciudades_disp, _canales_disp = _filtros_admin()
    estado_filtro = "Activo" if request.args.get("solo_activos") == "1" else None
    detalle = calcular_detalle_semana(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"], estado_filtro=estado_filtro,
        canal_dia_estricto=(request.args.get("canal_dia") == "1"),
    )
    resumen = resumen_por_persona(detalle)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Horas"
    ws.append([titulo for _clave, titulo in COLUMNAS_HORAS])
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for fila in resumen.to_dict("records"):
        ws.append(fila_segura([fila.get(clave) for clave, _titulo in COLUMNAS_HORAS]))
        # Horas en HH:MM (Davor, 2026-11-06): como duración de Excel (fracción
        # de día con formato [hh]:mm) para que se puedan sumar. La diferencia
        # puede ser negativa y Excel no muestra duraciones negativas, así que
        # va como texto "-04:24" (valor generado acá, no texto libre).
        for columna, (clave, _titulo) in enumerate(COLUMNAS_HORAS, start=1):
            if clave in COLUMNAS_HORAS_DURACION:
                valor = fila.get(clave)
                celda = ws.cell(row=ws.max_row, column=columna)
                if valor is None or pd.isna(valor):
                    celda.value = None
                else:
                    celda.value = float(valor) / 24
                    celda.number_format = "[hh]:mm"
            elif clave == "diferencia_h":
                ws.cell(row=ws.max_row, column=columna).value = formatear_horas(fila.get(clave))
    for i, (_clave, titulo) in enumerate(COLUMNAS_HORAS, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = max(12, len(titulo) + 2)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    prefijo = "Horas_Mes" if modo == "mes" else ("Horas_Rango" if modo == "rango" else "Horas_Semanales")
    return send_file(
        buf, as_attachment=True, download_name=f"{prefijo}_{periodo_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _mes_desde_query():
    """Lee ?mes=2026-08 -- si falta o es inválido, usa el mes calendario actual."""
    hoy = dt.date.today()
    mes_str = request.args.get("mes", "")
    if re.match(r"^\d{4}-\d{2}$", mes_str):
        anio, mes = int(mes_str[:4]), int(mes_str[5:7])
    else:
        anio, mes = hoy.year, hoy.month
    desde = dt.date(anio, mes, 1)
    hasta = dt.date(anio, mes, calendar.monthrange(anio, mes)[1])
    return desde, hasta, f"{anio}-{mes:02d}"


def _dia_foco_desde_query():
    """Día de foco de Alertas (?dia=YYYY-MM-DD) -- sin el parámetro (primera
    carga) default a hoy; presente pero vacío ("Ver todo el mes" lo dejó
    así) = sin foco (None); inválido = hoy."""
    if "dia" not in request.args:
        return dt.date.today()
    dia_str = request.args.get("dia", "")
    if not dia_str:
        return None
    try:
        return dt.date.fromisoformat(dia_str)
    except ValueError:
        return dt.date.today()


MAX_DIAS_RANGO_PLANNING = 31


def _rango_dia_planning_desde_query():
    """Rango de días del panel "Cumplimiento de ruta del día" de Planning
    (?dia_desde=YYYY-MM-DD&dia_hasta=YYYY-MM-DD) -- default hoy/hoy (mismo
    comportamiento que el "Día" único de antes, ver abajo). Si faltan, son
    inválidas o vienen invertidas, se corrige sola en vez de tirar error --
    esto es para mandar capturas al equipo, no una pantalla crítica. Tope
    de MAX_DIAS_RANGO_PLANNING días (Davor, 2026-10-16: "adiciona... Fecha,
    por si deseo descargarme visitas de varios dias") para no colgar el
    worker con un rango enorme sin querer (ver WORKER TIMEOUT 2026-09-08 en
    _consolidar_por_pdv())."""
    hoy = dt.date.today()
    desde_str = request.args.get("dia_desde") or ""
    try:
        desde = dt.date.fromisoformat(desde_str) if desde_str else hoy
    except ValueError:
        desde = hoy
    hasta_str = request.args.get("dia_hasta") or ""
    try:
        hasta = dt.date.fromisoformat(hasta_str) if hasta_str else desde
    except ValueError:
        hasta = desde
    if hasta < desde:
        desde, hasta = hasta, desde
    if (hasta - desde).days > MAX_DIAS_RANGO_PLANNING - 1:
        hasta = desde + dt.timedelta(days=MAX_DIAS_RANGO_PLANNING - 1)
    return desde, hasta


def _filtros_planning_desde_query():
    """(region_f, ciudad_f, supervisor_f, mercado_f) -- listas de selección
    múltiple leídas de ?region=/?ciudad=/?supervisor=/?mercado=, vacías
    para supervisor (ve solo lo suyo, sin filtro manual). Repetido antes
    en planning()/planning_exportar()/planning_ruta_dia_exportar() y ahora
    también en cada ruta de fragmento (Davor, 2026-10-16: "Esta un poco
    lenta la MAC en esa pestaña" -- las tablas colapsadas pasan a cargar
    su contenido recién al abrirlas, cada una con su propia ruta que
    necesita los mismos filtros que la página principal)."""
    if current_user.rol == "supervisor":
        return [], [], [], []
    return (
        request.args.getlist("region"), request.args.getlist("ciudad"),
        request.args.getlist("supervisor"), request.args.getlist("mercado"),
    )


def _señal_como_alerta(i):
    """Convierte un insight de insights_equipo() al mismo shape de dict que
    usa alertas_periodo(), para poder mostrarlos en una sola lista (Davor,
    2026-09-22: "las alertas de la parte inferior se deben combinar con las
    de arriba"). Severidad -> nivel (para el orden y el badge), igual que
    alertas.py usa nivel/critico. Ningún tipo de SEÑAL restante
    (tardanza_creciente, riesgo_semana) coincide con un tipo de alerta
    real, así que no hay choque de colores/CSS -- las señales simplemente
    no tienen regla de color propia y quedan con el borde neutro por
    defecto, distinguiéndose visualmente de las alertas ya disparadas sin
    necesidad de una sección aparte. (Las que SÍ coincidían --
    cerca_alerta_tardanza/cerca_alerta_falta -- se fusionaron dentro de
    alertas.py::alertas_periodo() el mismo día, ver su docstring.)"""
    if "detalle_semanas" in i:
        fechas, motivos = [], [f"{d['semana']}: {d['pct']}%" for d in i["detalle_semanas"]]
    elif "detalle_dias" in i:
        fechas = [d["fecha"] for d in i["detalle_dias"]]
        motivos = [
            f"{d['fecha']}: {formatear_horas(d['horas_trabajadas'])}/{formatear_horas(d['horas_a_trabajar'])}"
            for d in i["detalle_dias"]
        ]
    else:
        fechas, motivos = i.get("detalle_fechas", []), []
    return {
        "dni": i["dni"], "nombre": i["nombre"], "tipo": i["tipo"],
        "cantidad": len(fechas) or 1, "nivel": {"alta": 3, "media": 2, "baja": 1}.get(i["severidad"], 1),
        "critico": i["severidad"] == "alta",
        "mensaje": i["mensaje"], "fechas": fechas, "motivos": motivos,
    }


@bp.get("/alertas")
@requiere_pagina("reportes_alertas")
def alertas():
    desde, hasta, mes_str = _mes_desde_query()
    dia_foco = _dia_foco_desde_query()
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    lista = alertas_periodo(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    # Señales tempranas (Davor, 2026-09-21: "estos items deben estar en la
    # pestaña Alertas"; 2026-09-22: combinadas en la MISMA lista de arriba
    # en vez de una sección aparte) -- avisos de "esto puede convertirse en
    # alerta", mezclados y reordenados junto con las alertas ya disparadas.
    señales = insights_equipo(
        current_user, desde=desde, hasta=hasta,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    lista = lista + [_señal_como_alerta(i) for i in señales]
    lista.sort(key=lambda a: (0 if a.get("critico") else 1, -a["nivel"], -a["cantidad"], a["nombre"]))
    return render_template(
        "reportes_alertas.html", usuario=current_user, activo="alertas",
        mes_str=mes_str, desde=desde, hasta=hasta, alertas=lista, dia_foco=dia_foco,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


def _rango_mes_actual_por_defecto():
    """Como _rango_desde_query() (Cobertura), pero el default de `desde` es
    el día 1 del mes de `hasta` en vez de una cantidad fija de días atrás
    -- Reportes > Desempeño mostraba el mes calendario completo sin poder
    acotarlo (Davor, 2026-08-26: "que sea calendario, no mes completo, que
    pueda filtrar hasta ciertos dias"). Con ?desde=&hasta= se puede pedir
    cualquier rango de días; sin params, sigue viéndose el mes en curso
    hasta hoy (mismo comportamiento de antes)."""
    hoy = dt.date.today()
    try:
        hasta = dt.date.fromisoformat(request.args["hasta"]) if request.args.get("hasta") else hoy
    except ValueError:
        hasta = hoy
    try:
        desde = dt.date.fromisoformat(request.args["desde"]) if request.args.get("desde") else hasta.replace(day=1)
    except ValueError:
        desde = hasta.replace(day=1)
    if desde > hasta:
        desde, hasta = hasta, desde
    return desde, hasta


@bp.get("/recomendaciones")
@requiere_pagina("reportes_recomendaciones")
def recomendaciones():
    desde, hasta = _rango_mes_actual_por_defecto()
    # "Omitir día de hoy" (Davor, 2026-12-04: "ya que altera la
    # informacion") -- el día en curso todavía no terminó (alguien puede
    # salir "temprano" simplemente porque todavía no es su hora de salida,
    # o salir "FALTA" porque recién va a marcar más tarde), así que
    # incluirlo en el puntaje del periodo lo distorsiona. Solo tiene
    # sentido ofrecerlo cuando hoy cae dentro del periodo elegido -- si ya
    # se filtró a un rango cerrado del pasado, no hay nada que omitir.
    # Mismo checkbox "No considerar hoy" que Reportes > Horas (ver
    # _periodo_horas_desde_query), para que las dos vistas se vean y se
    # comporten igual (Davor, 2026-12-04: "que sea asi para todos lo que
    # tienen esa opcion").
    hoy = dt.date.today()
    incluye_hoy = desde <= hoy <= hasta
    excluir_hoy = _excluir_hoy_por_defecto()
    if excluir_hoy and incluye_hoy:
        hasta = hoy - dt.timedelta(days=1)
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    detalle = calcular_detalle_semana(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    perfiles = resumen_perfil_equipo(
        current_user, desde=desde, hasta=hasta, detalle=detalle,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    return render_template(
        "reportes_recomendaciones.html", usuario=current_user, activo="recomendaciones",
        perfiles=perfiles, desde=desde, hasta=hasta,
        incluye_hoy=incluye_hoy, excluir_hoy=excluir_hoy,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


@bp.get("/proyecciones")
@requiere_pagina("reportes_proyecciones")
def proyecciones():
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    kwargs_filtro = dict(
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    # Cada pieza se calcula UNA sola vez y se pasa a las funciones que la
    # necesitan (tasas_sup/tasas_ciudad/señales/riesgo/estacionalidad_equipo)
    # -- sin esto insights_equipo() (lo más pesado, llama a
    # calcular_detalle_semana()) se recalculaba 2 veces y las tasas de
    # rotación 3 veces por request, la misma duplicación que ya tumbó
    # Desempeño con 503 en Render (Davor, 2026-09-01: 18.5s la primera
    # versión de esta pantalla). tasas_sup alimenta necesidad_contratacion()
    # (por supervisor, a propósito); tasas_ciudad alimenta
    # score_riesgo_rotacion() (por ciudad, ajustado por Davor 2026-09-01).
    # filas_dia_semana traída UNA sola vez y compartida entre estacionalidad_faltas()
    # y ranking_proxima_falta() -- antes cada una consultaba clasificacion_diaria
    # por separado con el mismo scope/filtro, duplicando una de las consultas
    # más pesadas del reporte (Davor, 2026-09-24: 500 en Render por timeout,
    # ~18.7s con el equipo completo sin filtro).
    filas_dia_semana = filas_dni_dia_semana_estado(current_user, **kwargs_filtro)
    estacionalidad = estacionalidad_faltas(current_user, filas=filas_dia_semana, **kwargs_filtro)
    tasas_sup = tasa_rotacion_por_supervisor(current_user, **kwargs_filtro)
    tasas_ciudad = tasa_rotacion_por_ciudad(current_user, **kwargs_filtro)
    señales = insights_equipo(current_user, **kwargs_filtro)
    riesgo = score_riesgo_rotacion(current_user, tasas_ciudad=tasas_ciudad, señales=señales, **kwargs_filtro)
    contratacion = necesidad_contratacion(current_user, tasas_sup=tasas_sup, **kwargs_filtro)
    proxima_falta = ranking_proxima_falta(current_user, estacionalidad_equipo=estacionalidad, filas_dia_semana=filas_dia_semana, **kwargs_filtro)
    return render_template(
        "reportes_proyecciones.html", usuario=current_user, activo="proyecciones",
        estacionalidad=estacionalidad, riesgo=riesgo, contratacion=contratacion, proxima_falta=proxima_falta,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


def _rango_desde_query(dias_por_defecto=21):
    """Lee ?desde=&hasta= -- si faltan o son inválidos, usa los últimos
    `dias_por_defecto` días hasta hoy (mismo patrón que el Dashboard)."""
    hoy = dt.date.today()
    try:
        hasta = dt.date.fromisoformat(request.args["hasta"]) if request.args.get("hasta") else hoy
    except ValueError:
        hasta = hoy
    try:
        desde = dt.date.fromisoformat(request.args["desde"]) if request.args.get("desde") else hasta - dt.timedelta(days=dias_por_defecto)
    except ValueError:
        desde = hasta - dt.timedelta(days=dias_por_defecto)
    if desde > hasta:
        desde, hasta = hasta, desde
    return desde, hasta


@bp.get("/cobertura")
@requiere_pagina("reportes_cobertura")
def cobertura():
    desde, hasta = _rango_desde_query()
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    personas, fechas, celdas, categorias = matriz_cobertura(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )

    # Resaltado simple: celda por debajo de la mitad del promedio de ESA
    # persona en el periodo elegido -- mismo criterio "umbral simple" del
    # plan, no intenta reproducir el cruce con Falta/Vacaciones del mockup.
    promedios = {}
    for p in personas:
        valores = [celdas[(p["dni"], f)] for f in fechas if (p["dni"], f) in celdas]
        promedios[p["dni"]] = (sum(valores) / len(valores)) if valores else 0

    return render_template(
        "reportes_cobertura.html", usuario=current_user, activo="cobertura",
        desde=desde, hasta=hasta, personas=personas, fechas=fechas, celdas=celdas,
        categorias=categorias, promedios=promedios,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


@bp.get("/cobertura-posiciones")
@requiere_pagina("reportes_cobertura_posiciones")
def cobertura_posiciones():
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    cubiertas, aun_vacantes, activos_roster = tiempo_cobertura_posiciones(
        current_user, rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"],
        supervisor_filtro=filtro_args["supervisor"], ciudad_filtro=filtro_args["ciudad"],
        canal_filtro=filtro_args["canal"],
    )
    dias_validos = [f["dias_para_cubrir"] for f in cubiertas if f["dias_para_cubrir"] is not None]
    promedio_dias = round(sum(dias_validos) / len(dias_validos), 1) if dias_validos else None
    return render_template(
        "reportes_cobertura_posiciones.html", usuario=current_user, activo="cobertura_posiciones",
        cubiertas=cubiertas, aun_vacantes=aun_vacantes, activos_roster=activos_roster, promedio_dias=promedio_dias,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


@bp.get("/cobertura-posiciones/exportar")
@requiere_pagina("reportes_cobertura_posiciones")
def cobertura_posiciones_exportar():
    filtro_args, _roles_disp, _regiones_disp, _supervisores_disp, _ciudades_disp, _canales_disp = _filtros_admin()
    cubiertas, aun_vacantes, activos_roster = tiempo_cobertura_posiciones(
        current_user, rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"],
        supervisor_filtro=filtro_args["supervisor"], ciudad_filtro=filtro_args["ciudad"],
        canal_filtro=filtro_args["canal"],
    )

    def _fecha(d):
        return d.strftime("%d/%m/%Y") if d else ""

    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Personal activo"
    ws.append(["DNI", "Nombre", "Rol", "Canal", "Región", "Ciudad",
               "Fecha de ingreso", "Estado ahora", "Días", "Reemplazó a", "Días para cubrir"])
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for f in activos_roster:
        if f["vacante_ahora"]:
            estado, dias_estado = "Vacante", f["dias_vacante_ahora"]
        elif f["en_descanso_medico"]:
            estado, dias_estado = "Descanso médico", f["dias_descanso_medico"]
        else:
            estado, dias_estado = "Activo", ""
        ws.append(fila_segura([
            f["dni"], f["nombre"], f["rol"], f["canal"], f["region"], f["ciudad"],
            _fecha(f["fecha_ingreso"]), estado, dias_estado if dias_estado != "" else "",
            f["reemplazo_de"] or "", f["dias_para_cubrir"] if f["dias_para_cubrir"] is not None else "",
        ]))

    ws2 = wb.create_sheet("Vacantes abiertas")
    ws2.append(["DNI", "Nombre", "Rol", "Canal", "Región", "Ciudad",
                "Último día que vino", "Estado en el sistema", "Días vacante"])
    for celda in ws2[1]:
        celda.font = Font(bold=True)
    for f in aun_vacantes:
        ws2.append(fila_segura([
            f["dni"], f["nombre"], f["rol"], f["canal"], f["region"], f["ciudad"],
            _fecha(f["ultimo_dia_real"]), "Falta procesar baja" if f["pendiente_dar_de_baja"] else "Vacante",
            f["dias_vacante"] if f["dias_vacante"] is not None else "",
        ]))

    ws3 = wb.create_sheet("Posiciones cubiertas")
    ws3.append(["DNI saliente", "Salió", "DNI entrante", "Entró", "Rol", "Canal", "Región", "Ciudad",
                "Último día (saliente)", "Primer día (entrante)", "Días para cubrir"])
    for celda in ws3[1]:
        celda.font = Font(bold=True)
    for f in cubiertas:
        ws3.append(fila_segura([
            f["dni_vacante"], f["nombre_vacante"], f["dni_nuevo"], f["nombre_nuevo"],
            f["rol"], f["canal"], f["region"], f["ciudad"],
            _fecha(f["ultimo_dia_real"]), _fecha(f["primer_dia_real"]),
            f["dias_para_cubrir"] if f["dias_para_cubrir"] is not None else "",
        ]))

    for hoja in (ws, ws2, ws3):
        for i in range(1, hoja.max_column + 1):
            hoja.column_dimensions[hoja.cell(row=1, column=i).column_letter].width = 20

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"Cubrir_Posiciones_{dt.date.today().isoformat()}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@bp.get("/cobertura/exportar")
@requiere_pagina("reportes_cobertura")
def cobertura_exportar():
    desde, hasta = _rango_desde_query()
    filtro_args, _roles_disp, _regiones_disp, _supervisores_disp, _ciudades_disp, _canales_disp = _filtros_admin()
    personas, fechas, celdas, _categorias = matriz_cobertura(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cobertura Diaria"
    encabezado = ["DNI", "Nombre", "Ciudad", "Supervisor"] + [f.strftime("%d/%m") for f in fechas]
    ws.append(encabezado)
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for p in personas:
        fila = [p["dni"], p["nombre"], p["ciudad"], p["supervisor"]]
        fila += [celdas.get((p["dni"], f), "") for f in fechas]
        ws.append(fila_segura(fila))
    for i in range(1, 5):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = 22

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"Cobertura_Diaria_{desde}_a_{hasta}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@bp.get("/planning")
@requiere_pagina("reportes_planning")
def planning():
    desde, hasta, periodo_str = _mes_desde_query()
    periodo = desde
    region_f, ciudad_f, supervisor_f, mercado_f = _filtros_planning_desde_query()
    regiones_disp, ciudades_disp, supervisores_disp, mercados_disp = valores_filtrables(
        periodo, region_f, ciudad_f, supervisor_f, mercado_f,
    )

    # Una sola carga de planning/visitas para las 4 vistas de abajo -- antes
    # cada función hacía su propia consulta completa a Postgres (4 veces la
    # misma carga de visitas del canal Tradicional por cada request), lo que
    # colgaba el worker con el volumen real de datos (502 en producción,
    # 2026-09-08).
    planning_periodo = planning_del_periodo(periodo, region_f, ciudad_f, supervisor_f, mercado_f)
    v = visitas_tradicional(desde, hasta, current_user)

    resumen = resumen_planning(planning_periodo, v)
    # Davor, 2026-10-30: cruce con fotos antes/despues (dim_lf_general_
    # fotografico_antes_despues, Athena) -- "PDV con ejecución" es un cruce
    # DISTINTO al de arriba (visitó vs ejecutó el relevo con foto de
    # respaldo), por eso es un KPI aparte, no se mezcla con pct_cumplimiento.
    co_lis_planning = {p.co_li for p in planning_periodo}
    pdvs_ejecutados = pdvs_con_ejecucion_fotografica(co_lis_planning, desde, hasta)
    resumen["pdvs_con_ejecucion"] = len(pdvs_ejecutados)
    resumen["pct_ejecucion"] = (
        round(len(pdvs_ejecutados) / len(co_lis_planning) * 100, 1) if co_lis_planning else None
    )
    pendientes = pdvs_pendientes(planning_periodo, v)
    pendientes_ejecucion = pdvs_pendientes_ejecucion(planning_periodo, v, pdvs_ejecutados)
    detalle = pdvs_detalle(planning_periodo, v, desde, hasta)
    fuera = pdvs_fuera_planning(planning_periodo, v)
    ejecutados_fuera = pdvs_ejecutados_fuera_planning(co_lis_planning, desde, hasta)
    por_mercaderista = resumen_por_mercaderista(planning_periodo, pendientes, v, desde, hasta)

    # Cumplimiento de ruta del día (Davor, 2026-10-15: "cuando cargue el
    # planning el mercaderista esta asignado a una ruta... quiero que por
    # día pueda tener PDV visitado y PDVs fuera de lo programado al día,
    # para poder mandar esas capturas al equipo"; 2026-10-16: "adiciona una
    # columna que diga Fecha, por si deseo descargarme visitas de varios
    # dias") -- panel aparte, con su propio rango de días (no el mes de
    # arriba), reusando los mismos filtros de región/ciudad/supervisor/
    # mercado ya elegidos. Requiere que ese mes se haya cargado DESPUÉS de
    # este cambio (ver planning.py::cumplimiento_ruta_dia()) -- un Planning
    # viejo no tiene detalle día a día, solo el total mensual de siempre.
    dia_desde, dia_hasta = _rango_dia_planning_desde_query()
    periodos_del_rango = {dia_desde.replace(day=1), dia_hasta.replace(day=1)}
    planning_del_rango = []
    for per in periodos_del_rango:
        planning_del_rango.extend(
            planning_periodo if per == periodo
            else planning_del_periodo(per, region_f, ciudad_f, supervisor_f, mercado_f)
        )
    v_rango = visitas_tradicional(dia_desde, dia_hasta, current_user)
    cumplimiento_dia = cumplimiento_ruta_dia(dia_desde, dia_hasta, planning_del_rango, v_rango)

    # Última actualización (Davor, 2026-10-16: "Colocar la hora de ultima
    # actualización, para saber la ruta del día") -- la visita más reciente
    # entre las que ya se ven en la tabla (respeta el filtro de región/
    # ciudad/supervisor/mercado, a diferencia de usar v_rango crudo). Sirve
    # para saber si lo que se está mirando ya tiene las últimas marcaciones
    # o todavía está atrasado.
    ultima_actualizacion = None
    for f in cumplimiento_dia:
        if not f["hora_visita"]:
            continue
        try:
            momento = dt.datetime.combine(f["fecha"], dt.time.fromisoformat(f["hora_visita"]))
        except ValueError:
            continue
        if ultima_actualizacion is None or momento > ultima_actualizacion:
            ultima_actualizacion = momento

    return render_template(
        "reportes_planning.html", usuario=current_user, activo="planning",
        periodo_str=periodo_str, periodos_disponibles=periodos_disponibles(),
        region_filtro=region_f, ciudad_filtro=ciudad_f, supervisor_filtro=supervisor_f,
        mercado_filtro=mercado_f,
        regiones_disponibles=regiones_disp, ciudades_disponibles=ciudades_disp, supervisores_disponibles=supervisores_disp,
        mercados_disponibles=mercados_disp,
        resumen=resumen, pendientes=pendientes, pendientes_ejecucion=pendientes_ejecucion, detalle=detalle, fuera_planning=fuera,
        ejecutados_fuera_planning=ejecutados_fuera,
        por_mercaderista=por_mercaderista, personal_activo=personal_activo(),
        dia_desde_str=dia_desde.isoformat(), dia_hasta_str=dia_hasta.isoformat(), cumplimiento_dia=cumplimiento_dia,
        ultima_actualizacion=ultima_actualizacion,
    )


def _planning_periodo_filtrado_desde_query():
    """(planning_periodo, v, periodo_str) ya filtrados según ?mes=/?region=/
    etc. -- repetido por las 4 rutas de fragmento de abajo."""
    desde, hasta, periodo_str = _mes_desde_query()
    region_f, ciudad_f, supervisor_f, mercado_f = _filtros_planning_desde_query()
    planning_periodo = planning_del_periodo(desde, region_f, ciudad_f, supervisor_f, mercado_f)
    v = visitas_tradicional(desde, hasta, current_user)
    return planning_periodo, v, periodo_str, desde, hasta


@bp.get("/planning/fragmento/personal")
@requiere_pagina("reportes_planning")
def planning_fragmento_personal():
    """Contenido de "Personal del Planning" cargado recién al abrir ese
    <details> (Davor, 2026-10-16: "Esta un poco lenta la MAC en esa
    pestaña") -- antes esta tabla (y las otras 3 de abajo) venían armadas
    en el HTML de /reportes/planning aunque el panel estuviera colapsado
    y nadie las mirara, lo que hacía esa página pesar hasta 11 MB y tardar
    ~16s sin ningún filtro aplicado. Ahora solo se arma (y se paga el
    costo de armarla) cuando el usuario realmente abre el panel."""
    if current_user.rol not in ("analista", "admin"):
        abort(403)
    planning_periodo, v, periodo_str, desde, hasta = _planning_periodo_filtrado_desde_query()
    pendientes = pdvs_pendientes(planning_periodo, v)
    por_mercaderista = resumen_por_mercaderista(planning_periodo, pendientes, v, desde, hasta)
    return render_template("_planning_fragmento_personal.html", por_mercaderista=por_mercaderista, periodo_str=periodo_str)


@bp.get("/planning/fragmento/pendientes")
@requiere_pagina("reportes_planning")
def planning_fragmento_pendientes():
    planning_periodo, v, _, _desde, _hasta = _planning_periodo_filtrado_desde_query()
    pendientes = pdvs_pendientes(planning_periodo, v)
    return render_template("_planning_fragmento_pendientes.html", pendientes=pendientes, usuario=current_user)


@bp.get("/planning/fragmento/pendientes-ejecucion")
@requiere_pagina("reportes_planning")
def planning_fragmento_pendientes_ejecucion():
    planning_periodo, v, _, desde, hasta = _planning_periodo_filtrado_desde_query()
    co_lis_planning = {p.co_li for p in planning_periodo}
    pdvs_ejecutados = pdvs_con_ejecucion_fotografica(co_lis_planning, desde, hasta)
    pendientes_ejecucion = pdvs_pendientes_ejecucion(planning_periodo, v, pdvs_ejecutados)
    return render_template(
        "_planning_fragmento_pendientes_ejecucion.html", pendientes_ejecucion=pendientes_ejecucion, usuario=current_user,
    )


@bp.get("/planning/fragmento/detalle")
@requiere_pagina("reportes_planning")
def planning_fragmento_detalle():
    planning_periodo, v, _, desde, hasta = _planning_periodo_filtrado_desde_query()
    detalle = pdvs_detalle(planning_periodo, v, desde, hasta)
    return render_template("_planning_fragmento_detalle.html", detalle=detalle, usuario=current_user)


@bp.get("/planning/fragmento/fuera")
@requiere_pagina("reportes_planning")
def planning_fragmento_fuera():
    planning_periodo, v, _, _desde, _hasta = _planning_periodo_filtrado_desde_query()
    fuera = pdvs_fuera_planning(planning_periodo, v)
    return render_template("_planning_fragmento_fuera.html", fuera_planning=fuera)


@bp.get("/planning/fragmento/ejecutados-fuera")
@requiere_pagina("reportes_planning")
def planning_fragmento_ejecutados_fuera():
    planning_periodo, _v, _, desde, hasta = _planning_periodo_filtrado_desde_query()
    co_lis_planning = {p.co_li for p in planning_periodo}
    ejecutados_fuera = pdvs_ejecutados_fuera_planning(co_lis_planning, desde, hasta)
    return render_template("_planning_fragmento_ejecutados_fuera.html", ejecutados_fuera_planning=ejecutados_fuera)


def _plantilla_planning():
    """Plantilla descargable con el formato exacto que espera
    parsear_planning() -- hoja "Mayorista" con encabezados en la fila 1,
    hoja "Minorista" con encabezados en la fila 4 (3 filas de título arriba,
    mismo formato real que ya usaba el Excel de Planning). CO_LI de ejemplo
    = "EJEMPLO" (no numérico) a propósito, igual que las plantillas de
    Headcount -- si no se borra la fila de ejemplo, se descarta sola sin
    crear un PDV fantasma (ver _tabla_normalizada, filtro de CO_LI numérico)."""
    hoy = dt.date.today()
    primer_dia = hoy.replace(day=1)
    cols_fecha = [f"{(primer_dia + dt.timedelta(days=i)).day}/{primer_dia.month:02d}/{primer_dia.year}" for i in range(3)]
    fila_ejemplo_mayorista = ["EJEMPLO", "NOMBRE DEL PDV", "LIMA", "LIMA", "PDV MAYORISTA", "NOMBRE DEL MERCADO", "12345678", "APELLIDOS NOMBRES", "NOMBRE DEL SUPERVISOR", 1, 1, None]
    fila_ejemplo_minorista = ["EJEMPLO", "NOMBRE DEL PDV", "LIMA", "LIMA", "PDV MINORISTA", "NOMBRE DEL MERCADO", "87654321", "APELLIDOS NOMBRES", "NOMBRE DEL SUPERVISOR", 1, None, 1]

    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Mayorista"
    encabezado1 = COLUMNAS_MAYORISTA_ESPERADAS + cols_fecha
    ws1.append(encabezado1)
    for celda in ws1[1]:
        celda.font = Font(bold=True)
    ws1.append(fila_ejemplo_mayorista)
    for i, col in enumerate(encabezado1, start=1):
        ws1.column_dimensions[ws1.cell(row=1, column=i).column_letter].width = max(14, len(str(col)) + 2)

    ws2 = wb.create_sheet("Minorista")
    ws2.cell(row=1, column=1, value="Plantilla en blanco -- completá una fila por PDV y subila en \"Cobertura vs Planning\".")
    encabezado2 = COLUMNAS_MINORISTA_ESPERADAS + cols_fecha
    for i, col in enumerate(encabezado2, start=1):
        celda = ws2.cell(row=4, column=i, value=col)
        celda.font = Font(bold=True)
        ws2.column_dimensions[celda.column_letter].width = max(14, len(str(col)) + 2)
    for i, valor in enumerate(fila_ejemplo_minorista, start=1):
        ws2.cell(row=5, column=i, value=valor)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _planning_actual_excel(periodo, planning_periodo):
    """Excel del Planning YA CARGADO de `periodo`, en el mismo formato que
    espera parsear_planning() -- Davor, 2026-09-22: "que me devuelvas la
    plantilla que cargue, para ahí mismo sino corregirlo, no encuentro la
    que subí". Corregir varios errores a la vez en Excel (ej. varios DNIs
    con typo, ver reasignar_pdv()) y volver a subirlo acá es más rápido
    que "Editar" fila por fila.

    OJO -- lo único que NO se puede reconstruir tal cual es EN QUÉ DÍAS
    puntuales estaba programada cada visita: solo se guardó el TOTAL
    (`dias_programados`, ver planning.py::_dias_programados()), no la
    fecha de cada golpe marcada en el Excel original. Acá se marcan los
    primeros N días del mes (N = dias_programados de esa fila) como marca
    sintética -- el TOTAL que trae el archivo al volver a subirlo es
    correcto, pero el día puntual marcado puede no ser el mismo que en el
    Excel que se subió la primera vez."""
    dias_en_mes = calendar.monthrange(periodo.year, periodo.month)[1]
    cols_fecha = [f"{d}/{periodo.month:02d}/{periodo.year}" for d in range(1, dias_en_mes + 1)]

    def _fila(p):
        marcas = ["X" if d <= (p.dias_programados or 0) else None for d in range(1, dias_en_mes + 1)]
        return [
            p.co_li, p.nombre_pdv, p.ciudad, p.region, p.subcanal, p.mercado,
            p.dni_asignado, p.mercaderista_nombre, p.supervisor,
        ] + marcas

    mayorista = [p for p in planning_periodo if p.tipo == "Mayorista"]
    minorista = [p for p in planning_periodo if p.tipo == "Minorista"]

    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Mayorista"
    encabezado1 = COLUMNAS_MAYORISTA_ESPERADAS + cols_fecha
    ws1.append(encabezado1)
    for celda in ws1[1]:
        celda.font = Font(bold=True)
    for p in mayorista:
        ws1.append(_fila(p))
    for i, col in enumerate(encabezado1, start=1):
        ws1.column_dimensions[ws1.cell(row=1, column=i).column_letter].width = max(12, len(str(col)) + 2)

    ws2 = wb.create_sheet("Minorista")
    ws2.cell(row=1, column=1, value=f"Planning actual de {periodo.strftime('%m/%Y')} -- corregí lo que haga falta y volvé a subirlo en \"Cobertura vs Planning\".")
    encabezado2 = COLUMNAS_MINORISTA_ESPERADAS + cols_fecha
    for i, col in enumerate(encabezado2, start=1):
        celda = ws2.cell(row=4, column=i, value=col)
        celda.font = Font(bold=True)
        ws2.column_dimensions[celda.column_letter].width = max(12, len(str(col)) + 2)
    for fila_idx, p in enumerate(minorista, start=5):
        for col_idx, valor in enumerate(_fila(p), start=1):
            ws2.cell(row=fila_idx, column=col_idx, value=valor)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


@bp.get("/planning/descargar.xlsx")
@requiere_pagina("reportes_planning")
def planning_descargar():
    desde, hasta, periodo_str = _mes_desde_query()
    periodo = desde
    # SIN filtros de región/ciudad/supervisor a propósito -- esto es para
    # corregir y volver a subir el mes COMPLETO, no la vista filtrada de
    # pantalla.
    planning_periodo = planning_del_periodo(periodo)
    if not planning_periodo:
        flash(f"No hay Planning cargado para {periodo_str} -- no hay nada que descargar.", "error")
        return redirect(url_for("reportes.planning", mes=periodo_str))
    return send_file(
        _planning_actual_excel(periodo, planning_periodo), as_attachment=True,
        download_name=f"Planning_{periodo_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@bp.post("/planning/cargar")
@requiere_pagina("reportes_planning")
def planning_cargar():
    desde, hasta, periodo_str = _mes_desde_query()
    archivo = request.files.get("excel")
    if not archivo or archivo.filename == "":
        flash("Tenés que subir el archivo Excel de Planning.", "error")
        return redirect(url_for("reportes.planning", mes=periodo_str))

    # Todo lo de acá para abajo envuelto en un único try/except -- antes solo
    # el parseo y el guardado tenían su propio try/except, así que cualquier
    # otra falla (ej. el parseo del período del form) salía como un 500 en
    # blanco en vez de un mensaje (2026-09-08, error real reportado).
    try:
        periodo_carga_str = request.form.get("periodo") or periodo_str
        if not re.match(r"^\d{4}-\d{2}$", periodo_carga_str):
            periodo_carga_str = periodo_str
        anio, mes = int(periodo_carga_str[:4]), int(periodo_carga_str[5:7])
        periodo = dt.date(anio, mes, 1)

        df = parsear_planning(io.BytesIO(archivo.read()))
        n = guardar_planning(df, periodo, current_user.email)
    except Exception as e:
        print(f"[reportes.planning_cargar] {type(e).__name__}: {e}")
        traceback.print_exc()
        flash(f"Error cargando el Excel de Planning: {type(e).__name__}: {e}", "error")
        return redirect(url_for("reportes.planning", mes=periodo_str))

    flash(f"Planning de {periodo_carga_str} cargado: {n} PDVs.", "ok")
    return redirect(url_for("reportes.planning", mes=periodo_carga_str))


@bp.post("/planning/pdv/<int:pdv_id>/reasignar")
@requiere_pagina("reportes_planning")
def planning_reasignar_pdv(pdv_id):
    volver = request.form.get("volver") or url_for("reportes.planning")
    dni_nuevo = request.form.get("dni_asignado", "")
    nombre_nuevo = request.form.get("mercaderista_nombre", "")
    try:
        co_li, nombre_pdv = reasignar_pdv(pdv_id, dni_nuevo, nombre_nuevo)
        flash(f'PDV {co_li} ({nombre_pdv or "sin nombre"}) reasignado a {nombre_nuevo.strip()}.', "ok")
    except ValueError as e:
        flash(str(e), "error")
    return redirect(volver)


@bp.post("/planning/mercaderista/reasignar")
@requiere_pagina("reportes_planning")
def planning_reasignar_mercaderista():
    """Reemplaza de una sola vez a un mercaderista cargado en el Planning
    del período por alguien de Personal Activo (Davor, 2026-10-15: "agregar
    como un apartado... la opción de reemplazar alguno en base al personal
    activo"). A diferencia de planning_reasignar_pdv() esto corre sobre
    TODA la cartera del mes del DNI viejo, no un PDV puntual."""
    desde, hasta, periodo_str = _mes_desde_query()
    volver = request.form.get("volver") or url_for("reportes.planning", mes=periodo_str)
    dni_viejo = request.form.get("dni_viejo", "")
    dni_nuevo = request.form.get("dni_nuevo", "")
    try:
        n, nombre_nuevo = reasignar_mercaderista(desde, dni_viejo, dni_nuevo)
        if n:
            flash(f"{n} PDV(s) de {periodo_str} reasignados de {dni_viejo} a {nombre_nuevo} ({dni_nuevo}).", "ok")
        else:
            flash(f"No se encontró ningún PDV de {periodo_str} asignado al DNI {dni_viejo}.", "error")
    except ValueError as e:
        flash(str(e), "error")
    return redirect(volver)


@bp.post("/planning/aplicar-reemplazos")
@requiere_pagina("reportes_planning")
def planning_aplicar_reemplazos():
    desde, hasta, periodo_str = _mes_desde_query()
    volver = request.form.get("volver") or url_for("reportes.planning", mes=periodo_str)
    n = aplicar_reemplazos_vigentes(desde)
    if n:
        flash(f"{n} PDV(s) de {periodo_str} actualizados al mercaderista que los reemplazó.", "ok")
    else:
        flash(f"Nada para actualizar en {periodo_str} -- ya estaba todo al día.", "ok")
    return redirect(volver)


@bp.get("/planning/plantilla.xlsx")
@requiere_pagina("reportes_planning")
def planning_plantilla():
    return send_file(
        _plantilla_planning(), as_attachment=True, download_name="Plantilla_Planning.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@bp.get("/planning/exportar")
@requiere_pagina("reportes_planning")
def planning_exportar():
    desde, hasta, periodo_str = _mes_desde_query()
    periodo = desde
    region_f, ciudad_f, supervisor_f, mercado_f = _filtros_planning_desde_query()

    planning_periodo = planning_del_periodo(periodo, region_f, ciudad_f, supervisor_f, mercado_f)
    v = visitas_tradicional(desde, hasta, current_user)
    co_lis_planning = {p.co_li for p in planning_periodo}
    pdvs_ejecutados = pdvs_con_ejecucion_fotografica(co_lis_planning, desde, hasta)
    pendientes = pdvs_pendientes(planning_periodo, v)
    pendientes_ejecucion = pdvs_pendientes_ejecucion(planning_periodo, v, pdvs_ejecutados)
    detalle = pdvs_detalle(planning_periodo, v, desde, hasta)
    fuera = pdvs_fuera_planning(planning_periodo, v)
    ejecutados_fuera = pdvs_ejecutados_fuera_planning(co_lis_planning, desde, hasta)
    por_mercaderista = resumen_por_mercaderista(planning_periodo, pendientes, v, desde, hasta)

    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "Mercaderista x Ciudad"
    ws0.append([
        "Mercaderista", "DNI", "Otros DNI vistos (Excel inconsistente)", "Ciudad", "Mercado",
        "PDVs asignados", "PDVs pendientes", "% Cumplimiento", "PDVs con ejecución", "% Ejecución",
    ])
    for celda in ws0[1]:
        celda.font = Font(bold=True)
    for m in por_mercaderista:
        ws0.append(fila_segura([
            m["mercaderista"], m["dni"], ", ".join(m["dni_variantes"]) or None, m["ciudad"], m["mercado"],
            m["pdvs_asignados"], m["pdvs_pendientes"], m["pct_cumplimiento"],
            m["pdvs_con_ejecucion"], m["pct_ejecucion"],
        ]))

    ws1 = wb.create_sheet("PDVs Pendientes")
    ws1.append(["CO_LI", "Nombre PDV", "Tipo", "Ciudad", "Región", "Mercaderista", "Supervisor"])
    for celda in ws1[1]:
        celda.font = Font(bold=True)
    for p in pendientes:
        ws1.append(fila_segura([p["co_li"], p["nombre_pdv"], p["tipo"], p["ciudad"], p["region"], p["mercaderista"], p["supervisor"]]))

    ws2 = wb.create_sheet("PDVs Detalle")
    ws2.append([
        "CO_LI", "Nombre PDV", "Tipo", "Ciudad", "Región", "Mercaderista (última visita real)", "Supervisor",
        "Golpes planificados", "Golpes realizados", "% Cumplimiento", "Última visita",
        "Golpes con ejecución", "Fecha última ejecución", "Mercaderista que ejecutó",
    ])
    for celda in ws2[1]:
        celda.font = Font(bold=True)
    for p in detalle:
        ws2.append(fila_segura([
            p["co_li"], p["nombre_pdv"], p["tipo"], p["ciudad"], p["region"], p["mercaderista"], p["supervisor"],
            p["visitas_planificadas"], p["visitas_realizadas"], p["pct_cumplimiento"], p["fecha_ultima_visita"],
            p["golpes_con_ejecucion"], p["fecha_ultima_ejecucion"], p["mercaderista_ejecucion"],
        ]))

    ws2b = wb.create_sheet("PDVs Pendientes Ejecución")
    ws2b.append(["CO_LI", "Nombre PDV", "Tipo", "Ciudad", "Región", "Mercado", "Mercaderista", "Supervisor", "Visitado en el período"])
    for celda in ws2b[1]:
        celda.font = Font(bold=True)
    for p in pendientes_ejecucion:
        ws2b.append(fila_segura([
            p["co_li"], p["nombre_pdv"], p["tipo"], p["ciudad"], p["region"], p["mercado"], p["mercaderista"], p["supervisor"],
            "Sí" if p["visitado"] else "No",
        ]))

    ws3 = wb.create_sheet("Fuera de Planning")
    ws3.append(["Punto de venta ID", "Nombre PDV", "DNI", "Nombre", "Veces visitado", "Primera visita", "Última visita"])
    for celda in ws3[1]:
        celda.font = Font(bold=True)
    for p in fuera:
        ws3.append(fila_segura([
            p["punto_venta_id"], p["punto_venta"], p["dni"], p["nombre"],
            p["veces_visitado"], p["primera_visita"], p["ultima_visita"],
        ]))

    ws4 = wb.create_sheet("PDVs Ejecutados Fuera Planning")
    ws4.append([
        "Punto de venta ID", "Nombre PDV", "Golpes con ejecución", "Primera ejecución",
        "Última ejecución", "Mercaderista que ejecutó",
    ])
    for celda in ws4[1]:
        celda.font = Font(bold=True)
    for p in ejecutados_fuera:
        ws4.append(fila_segura([
            p["punto_venta_id"], p["punto_venta"], p["golpes_con_ejecucion"],
            p["primera_ejecucion"], p["ultima_ejecucion"], p["mercaderista_ejecucion"],
        ]))

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"Cobertura_vs_Planning_{periodo_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@bp.get("/planning/ruta-dia/exportar")
@requiere_pagina("reportes_planning")
def planning_ruta_dia_exportar():
    """Excel de un rango de días -- uno o varios (Davor, 2026-10-15: "puede
    ser un excel para exportar"; 2026-10-16: "adiciona una columna que diga
    Fecha, por si deseo descargarme visitas de varios dias"), mismo panel
    "Cumplimiento de ruta del día"."""
    dia_desde, dia_hasta = _rango_dia_planning_desde_query()
    region_f, ciudad_f, supervisor_f, mercado_f = _filtros_planning_desde_query()

    periodos_del_rango = {dia_desde.replace(day=1), dia_hasta.replace(day=1)}
    planning_del_rango = []
    for per in periodos_del_rango:
        planning_del_rango.extend(planning_del_periodo(per, region_f, ciudad_f, supervisor_f, mercado_f))
    v_rango = visitas_tradicional(dia_desde, dia_hasta, current_user)
    cumplimiento_dia = cumplimiento_ruta_dia(dia_desde, dia_hasta, planning_del_rango, v_rango)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cumplimiento del día"
    ws.append(["Fecha", "Mercaderista", "DNI", "CO_LI", "Nombre PDV", "Ciudad", "Mercado", "Estado", "Hora visita"])
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for f in cumplimiento_dia:
        ws.append(fila_segura([
            f["fecha"], f["mercaderista"], f["dni"], f["co_li"], f["nombre_pdv"], f["ciudad"], f["mercado"],
            f["estado"], f["hora_visita"],
        ]))
    for i, titulo in enumerate(["Fecha", "Mercaderista", "DNI", "CO_LI", "Nombre PDV", "Ciudad", "Mercado", "Estado", "Hora visita"], start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = max(14, len(titulo) + 2)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    nombre_rango = dia_desde.isoformat() if dia_desde == dia_hasta else f"{dia_desde.isoformat()}_a_{dia_hasta.isoformat()}"
    return send_file(
        buf, as_attachment=True, download_name=f"Cumplimiento_Ruta_{nombre_rango}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _fecha_desde_query():
    """Lee ?fecha= (formato ISO) -- si falta o es inválida, usa hoy. Mismo
    patrón que asistencia.marcar_vista() (vista de un solo día, no un rango)."""
    fecha_str = request.args.get("fecha") or dt.date.today().isoformat()
    try:
        return dt.date.fromisoformat(fecha_str), fecha_str
    except ValueError:
        hoy = dt.date.today()
        return hoy, hoy.isoformat()


def _marcaciones_dni_foco():
    """`dni_foco`/`nombre_foco` de "Ver ruta del día" desde Cobertura (clic
    en el número) -- acota a una sola persona. Mismo criterio de acceso que
    reportes.ficha(): validar el scope acá, no solo confiar en dni_filtro de
    marcaciones_del_dia() (que en _cargar_visitas se salta condicion_scope
    cuando hay dni_filtro -- sin este chequeo cualquier usuario logueado
    podría ver la ruta de cualquier DNI armando la URL a mano). Factorizado
    (Davor, 2026-12-04) para que marcaciones_exportar() valide exactamente
    igual, sin duplicar la lógica de seguridad."""
    dni_foco = request.args.get("dni") or None
    if not dni_foco:
        return None, None
    session = get_session()
    try:
        query = session.query(Persona).filter(Persona.dni == dni_foco)
        cond_scope = condicion_scope(Persona, current_user)
        if cond_scope is not None:
            query = query.filter(cond_scope)
        persona_foco = query.first()
    finally:
        session.close()
    if persona_foco:
        return dni_foco, persona_foco.nombre_completo
    flash("No se encontró a esa persona o no tenés acceso a su ruta.", "error")
    return None, None


@bp.get("/marcaciones")
@requiere_pagina("reportes_marcaciones")
def marcaciones():
    fecha, fecha_str = _fecha_desde_query()
    dni_foco, nombre_foco = _marcaciones_dni_foco()

    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    personas, ultima_sync = marcaciones_del_dia(
        fecha, current_user, dni_filtro=dni_foco,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    return render_template(
        "reportes_marcaciones.html", usuario=current_user, activo="marcaciones",
        fecha=fecha, fecha_str=fecha_str, personas=personas, dni_foco=dni_foco, nombre_foco=nombre_foco,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
        ultima_sync=ultima_sync,
    )


@bp.get("/marcaciones/exportar")
@requiere_pagina("reportes_marcaciones")
def marcaciones_exportar():
    """Davor, 2026-12-04: "Coloca opción de exportar en excel" en Ruta
    mercaderista -- mismos filtros/scope/dni_foco que la vista web (ver
    _marcaciones_dni_foco()), una fila por marcación (DNI/mercaderista
    repetido en cada una, a diferencia de la tabla web que solo lo muestra
    en la primera fila de la persona -- un Excel se filtra/ordena mejor
    así, sin celdas en blanco que confundan)."""
    fecha, fecha_str = _fecha_desde_query()
    dni_foco, _nombre_foco = _marcaciones_dni_foco()
    filtro_args, *_resto = _filtros_admin()
    personas, _ultima_sync = marcaciones_del_dia(
        fecha, current_user, dni_filtro=dni_foco,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ruta mercaderista"
    ws.append([
        "DNI", "Mercaderista", "Ciudad", "Supervisor", "Hora inicio", "Hora fin",
        "Canal", "Punto de venta", "Cadena", "Tiempo en PDV", "Fuera de rango",
    ])
    for celda in ws[1]:
        celda.font = Font(bold=True)
    for p in personas:
        for m in p["marcaciones"]:
            ws.append(fila_segura([
                p["dni"], (p["nombre"] or "").title(), (p["ciudad"] or "").title(), (p["supervisor"] or "").title(),
                (m["hora_inicio"] or "")[:5], m["hora_fin"][:5] if m["hora_fin"] else "En curso",
                (m["canal"] or "").title(), m["punto_venta"] or "", (m["cadena"] or "").title(),
                m["tiempo_pdv"] or "", "Sí" if not m["geofence_ok"] else "No",
            ]))
    anchos = [11, 26, 14, 20, 11, 11, 13, 30, 20, 13, 13]
    for i, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = ancho

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"Ruta_Mercaderista_{fecha_str}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


LEYENDA_TAREO = [
    ("A", "ok", "Asistió a tiempo"), ("T", "warn", "Tardanza"), ("F", "bad", "Falta"),
    ("D", "info", "Descanso"), ("DM", "info", "Descanso médico"), ("V", "info", "Vacaciones"), ("PC", "muted", "Posición por cubrir"),
    ("—", "muted", "Sin marcación (no le tocaba trabajar)"),
]


def _matriz_tareo(desde, hasta, filtro_args):
    """Detalle día-persona del rango (reusa calcular_detalle_semana, mismo
    scope/filtros que el resto de Reportes) reducido a un código de tareo
    por (dni, fecha) -- mismo vocabulario que reportes.ficha() ya usa para
    "Tareo del mes" de UNA persona (Davor, 2026-08-28: "cuando entro a ver
    el personal... que sea como un tareo", ahora para TODO el equipo con
    los mismos filtros que ya tiene el resto de Reportes."""
    detalle = calcular_detalle_semana(
        desde, hasta, current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
    )
    fechas, fecha_cursor = [], desde
    while fecha_cursor <= hasta:
        fechas.append(fecha_cursor)
        fecha_cursor += dt.timedelta(days=1)

    personas, celdas = [], {}
    if len(detalle):
        for dni, grupo in detalle.groupby("dni"):
            personas.append({
                "dni": dni, "nombre": grupo["nombre"].iloc[0], "supervisor": grupo["supervisor"].iloc[0],
                "ciudad": grupo["ciudad"].iloc[0], "region": grupo["region"].iloc[0],
            })
            for _, row in grupo.iterrows():
                codigo, clase = _codigo_tareo(row["estado_base"], row["comentario"])
                celdas[(dni, row["fecha"].date())] = {"codigo": codigo, "clase": clase, "titulo": row["estado"]}
        personas.sort(key=lambda p: (p["nombre"] or "").title())
    return personas, fechas, celdas


# Rango de días para Tareo, no mes calendario completo (Davor, 2026-09-04:
# "que el filtro fecha sea de rango de dias no mes completo, para
# seleccionar inicio y fin") -- tope generoso (~3 meses) para no dejar
# armar una tabla de miles de columnas por error, la misma idea que
# HISTORICO_MAX_DIAS_RANGO pero con más margen porque acá se revisan
# varias personas a la vez, no una sola.
TAREO_MAX_DIAS_RANGO = 92


def _rango_tareo_desde_query():
    """Lee ?desde=YYYY-MM-DD&hasta=YYYY-MM-DD -- sin ellos o inválidos,
    default al mes calendario actual (mismo default que tenía el selector
    de mes anterior)."""
    hoy = dt.date.today()
    try:
        desde = dt.date.fromisoformat(request.args.get("desde", ""))
        hasta = dt.date.fromisoformat(request.args.get("hasta", ""))
    except ValueError:
        desde = dt.date(hoy.year, hoy.month, 1)
        hasta = dt.date(hoy.year, hoy.month, calendar.monthrange(hoy.year, hoy.month)[1])
    if hasta < desde:
        desde, hasta = hasta, desde
    if (hasta - desde).days > TAREO_MAX_DIAS_RANGO:
        hasta = desde + dt.timedelta(days=TAREO_MAX_DIAS_RANGO)
    return desde, hasta


@bp.get("/tareo")
@requiere_pagina("reportes_tareo")
def tareo():
    desde, hasta = _rango_tareo_desde_query()
    filtro_args, roles_disp, regiones_disp, supervisores_disp, ciudades_disp, canales_disp = _filtros_admin()
    personas, fechas, celdas = _matriz_tareo(desde, hasta, filtro_args)
    return render_template(
        "reportes_tareo.html", usuario=current_user, activo="tareo",
        desde=desde, hasta=hasta, personas=personas, fechas=fechas, celdas=celdas,
        leyenda_tareo=LEYENDA_TAREO,
        filtro_args=filtro_args, roles_disponibles=roles_disp,
        regiones_disponibles=regiones_disp, supervisores_disponibles=supervisores_disp,
        ciudades_disponibles=ciudades_disp, canales_disponibles=canales_disp,
    )


# Mismos colores que .cod.<clase> en reportes_tareo.html -- Davor, 2026-08-28:
# "que el exportar salgo con... los colores de celdas, letras centradas y
# visuales" (el Excel salía en texto plano, sin nada del color/vocabulario
# visual que ya tiene la vista web).
_COLOR_TAREO = {
    "ok": ("DCFCE7", "16A34A"), "warn": ("FEF3C7", "D97706"), "bad": ("FEE2E2", "DC2626"),
    "info": ("DBEAFE", "2563EB"), "muted": ("D7E3EF", "5B7186"),
}


@bp.get("/tareo/exportar")
@requiere_pagina("reportes_tareo")
def tareo_exportar():
    desde, hasta = _rango_tareo_desde_query()
    filtro_args, _roles_disp, _regiones_disp, _supervisores_disp, _ciudades_disp, _canales_disp = _filtros_admin()
    personas, fechas, celdas = _matriz_tareo(desde, hasta, filtro_args)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tareo"
    ws.sheet_view.zoomScale = 80
    ws.freeze_panes = "E2"
    centrado = Alignment(horizontal="center", vertical="center")

    encabezado = ["DNI", "Nombre", "Ciudad", "Supervisor"] + [f.strftime("%d/%m") for f in fechas]
    ws.append(encabezado)
    for celda in ws[1]:
        celda.font = Font(bold=True)
        celda.alignment = centrado
    N_COLS_FIJAS = 4
    for p in personas:
        fila = [p["dni"], p["nombre"], p["ciudad"], p["supervisor"]]
        fila += [celdas.get((p["dni"], f), {}).get("codigo", "—") for f in fechas]
        ws.append(fila_segura(fila))
        fila_excel = ws.max_row
        for i, f in enumerate(fechas):
            info = celdas.get((p["dni"], f))
            clase = info["clase"] if info else "muted"
            fill_hex, font_hex = _COLOR_TAREO[clase]
            celda = ws.cell(row=fila_excel, column=N_COLS_FIJAS + 1 + i)
            celda.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
            celda.font = Font(bold=True, color=font_hex)
            celda.alignment = centrado
    for i in range(1, 5):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = 22

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf, as_attachment=True, download_name=f"Tareo_{desde.isoformat()}_a_{hasta.isoformat()}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _volver_a_ficha(dni):
    """A dónde volver después de guardar: la misma ficha (con su ?mes=) que
    mandó el formulario. Solo se acepta una ruta de ESTA ficha -- el campo
    viene del navegador, no se redirige a cualquier valor."""
    destino = request.form.get("volver", "")
    if destino.startswith(f"/reportes/ficha/{dni}") and "//" not in destino and "\\" not in destino:
        return destino.split("#")[0]
    return url_for("reportes.ficha", dni=dni)


@bp.post("/ficha/<dni>/compensacion")
@requiere_analista_admin()
def guardar_compensacion(dni):
    """Guarda el motivo de una tardanza/salida anticipada y qué compensa
    (la tardanza, la salida anticipada o ambas) -- Davor, 2026-11-06. Lo usa
    Horas programadas vs trabajadas, ver
    horas_semanales.py::aplicar_compensaciones(). Sin motivo borra lo que
    hubiera. Solo analista/admin y solo sobre gente dentro de su alcance
    (mismo criterio que ficha())."""
    volver = _volver_a_ficha(dni) + "#tardanzas-panel"
    try:
        fecha = dt.date.fromisoformat(request.form.get("fecha", ""))
    except ValueError:
        flash("Fecha inválida.", "error")
        return redirect(volver)
    if fecha > dt.date.today():
        flash("No se puede registrar el motivo de un día que todavía no pasó.", "error")
        return redirect(volver)
    motivo = " ".join(request.form.get("motivo", "").split())[:200]
    compensa_tardanza = request.form.get("compensa_tardanza") == "1"
    compensa_salida = request.form.get("compensa_salida") == "1"
    if request.form.get("compensa") == "1":
        # Formulario de la versión anterior (una pestaña que quedó abierta):
        # "Sí compensa" cubría todo el día.
        compensa_tardanza = compensa_salida = True
    if (compensa_tardanza or compensa_salida) and not motivo:
        flash("Para compensar escribí primero el motivo.", "error")
        return redirect(volver)

    session = get_session()
    try:
        query = session.query(Persona).filter(Persona.dni == dni)
        cond_scope = condicion_scope(Persona, current_user)
        if cond_scope is not None:
            query = query.filter(cond_scope)
        persona = query.first()
        if not persona:
            flash("No se encontró a esa persona o no tenés acceso a su ficha.", "error")
            return redirect(volver)

        asegurar_tabla_compensaciones()
        existente = session.query(CompensacionHoras).filter_by(dni=dni, fecha=fecha).first()
        nombre = (persona.nombre_completo or dni).title()
        dia = fecha.strftime("%d/%m")
        if not motivo:
            if existente:
                session.delete(existente)
                session.commit()
                flash(f"Se quitó el motivo del {dia} de {nombre}.", "ok")
            else:
                flash("Escribí un motivo para guardarlo.", "error")
        else:
            if existente is None:
                existente = CompensacionHoras(dni=dni, fecha=fecha, motivo=motivo)
                session.add(existente)
            existente.motivo = motivo
            existente.compensa_tardanza = compensa_tardanza
            existente.compensa_salida = compensa_salida
            existente.compensa = compensa_tardanza or compensa_salida
            existente.registrado_por = current_user.email
            existente.updated_at = dt.datetime.now()
            session.commit()
            if compensa_tardanza and compensa_salida:
                resultado = "compensa la tardanza y la salida anticipada"
            elif compensa_tardanza:
                resultado = "compensa la tardanza"
            elif compensa_salida:
                resultado = "compensa la salida anticipada"
            else:
                resultado = "no compensa las horas (solo queda anotado el motivo)"
            flash(f"Motivo del {dia} de {nombre} guardado: {resultado}.", "ok")
    finally:
        session.close()
    return redirect(volver)


@bp.get("/ficha/<dni>")
@login_required
def ficha(dni):
    # Mismo criterio de acceso que el resto del sitio: si la Persona no
    # entra en el scope de current_user (su equipo/cliente), 404 lógico en
    # vez de dejar entrar por URL directa a alguien fuera de su alcance.
    session = get_session()
    try:
        query = session.query(Persona).filter(Persona.dni == dni)
        cond_scope = condicion_scope(Persona, current_user)
        if cond_scope is not None:
            query = query.filter(cond_scope)
        persona = query.first()

        nombre_supervisor = None
        if persona:
            # Override de supervisor por canal (Davor, 2026-08-29) -- ver
            # scoping.overrides_supervisor_canal().
            overrides_sup = overrides_supervisor_canal(session, [dni], current_user)
            supervisor_dni_efectivo = overrides_sup.get(dni, persona.supervisor_dni)
            if supervisor_dni_efectivo:
                sup = session.query(Persona.nombre_completo).filter(Persona.dni == supervisor_dni_efectivo).first()
                nombre_supervisor = sup[0] if sup else None
    finally:
        session.close()

    if not persona:
        flash("No se encontró a esa persona o no tenés acceso a su ficha.", "error")
        return redirect(url_for("reportes.horas"))

    hoy = dt.date.today()
    # "Indicador del mes"/"Tareo del mes" son seleccionables via ?mes=
    # (mismo helper y mismo <input type="month"> que ya usa Reportes >
    # Alertas) -- Davor, 2026-09-22: "colocar una opción para elegir otros
    # meses y ver su perfil de esos periodos". El resto de la ficha (6
    # semanas de cumplimiento, 41 días de cobertura, 180 días de vacaciones/
    # historial) sigue anclado a HOY como siempre -- son ventanas móviles
    # "hasta hoy", no un mes calendario, así que no tiene sentido
    # re-ubicarlas a partir del mes elegido acá.
    mes_desde, mes_hasta, mes_str = _mes_desde_query()
    ventana_desde = hoy - dt.timedelta(days=180)

    # Indicador de asistencia del mes -- misma regla de horas ya validada
    # (Horas semanales), aplicada al rango de un mes completo en vez de una
    # semana, para UNA sola persona.
    detalle_mes = calcular_detalle_semana(mes_desde, mes_hasta, current_user, dni_filtro=dni)
    resumen_mes = resumen_por_persona(detalle_mes)
    indicador_mes = resumen_mes.iloc[0].to_dict() if len(resumen_mes) else None

    patron_semanal = _patron_semanal(dni)
    trabaja_domingo = patron_semanal[6]["trabaja"]

    # Tareo del mes -- calendario compacto día por día (mismo estilo que la
    # vista "Tareo" de One Page), reusando detalle_mes (ya calculado arriba,
    # no hace falta una consulta nueva). Domingo (Davor, 2026-09-14):
    # "deberia aparecer... con la D 'Descanso' o F 'sino hay motivo
    # registrado'" -- sin fila de domingo en su Patrón (Tradicional/
    # Farmacia) es su descanso implícito ("D"); CON fila de domingo
    # (Autoservicio) y sin marcación ni motivo en un domingo YA PASADO, es
    # una Falta sin justificar ("F") -- un domingo futuro sigue en blanco,
    # todavía no pasó. El resto de días sin fila (feriado, antes del
    # ingreso, todavía no procesado) se muestra como "—", sin cambios.
    # Grupo por fecha, no un solo valor (Davor, 2026-09-22, soporte de 2
    # turnos/día) -- un Multicanal puede tener 2 filas el mismo día, una por
    # canal; una clave sin desambiguar se pisaba en silencio (dict-
    # comprehension se queda con la última iterada). Para el 99% de la
    # gente (1 sola fila por día) esto no cambia nada.
    por_fecha = {}
    if len(detalle_mes):
        for _, row in detalle_mes.iterrows():
            por_fecha.setdefault(row["fecha"].date(), []).append(row)
    # "Peor estado gana" cuando 2 turnos el mismo día no coinciden -- no
    # esconder que uno salió mal solo porque el otro salió bien.
    _severidad_codigo_tareo = {"F": 0, "T": 1, "PC": 2, "?": 3, "V": 4, "DM": 5, "D": 6, "A": 7}
    tareo_mes = []
    fecha_cursor = mes_desde
    while fecha_cursor <= mes_hasta:
        grupo = por_fecha.get(fecha_cursor)
        if not grupo:
            if fecha_cursor.weekday() == 6 and not trabaja_domingo:
                codigo, clase, titulo = "D", "info", "Descanso (domingo, sin Patrón Recurrente ese día)"
            elif fecha_cursor.weekday() == 6 and trabaja_domingo and fecha_cursor <= hoy:
                codigo, clase, titulo = "F", "bad", "Falta -- domingo con Patrón Recurrente registrado, sin marcación ni motivo"
            else:
                codigo, clase, titulo = "—", "muted", "Sin marcación (no le tocaba trabajar)"
        elif len(grupo) == 1:
            row = grupo[0]
            estado_base = row["estado"].split(" (")[0]
            codigo, clase = _codigo_tareo(estado_base, row["comentario"])
            titulo = row["estado"]
        else:
            candidatos = [(row, _codigo_tareo(row["estado"].split(" (")[0], row["comentario"])) for row in grupo]
            codigo, clase = min((par[1] for par in candidatos), key=lambda cc: _severidad_codigo_tareo.get(cc[0], 9))
            titulo = " / ".join(sorted({row["estado"] for row in grupo}))
        tareo_mes.append({
            "fecha": fecha_cursor, "dia": fecha_cursor.day, "dia_semana": DIAS_ES[fecha_cursor.weekday()][:2],
            "codigo": codigo, "clase": clase, "titulo": titulo,
        })
        fecha_cursor += dt.timedelta(days=1)

    # Vacaciones (últimos 180 días) -- reusa el mismo agrupador en "viajes"
    # que ya usa el Dashboard.
    session = get_session()
    try:
        filas_periodo = (
            session.query(ClasificacionDiaria.dni, Persona.nombre_completo, ClasificacionDiaria.fecha, ClasificacionDiaria.estado)
            .join(Persona, Persona.dni == ClasificacionDiaria.dni)
            .filter(ClasificacionDiaria.dni == dni, ClasificacionDiaria.fecha >= ventana_desde, ClasificacionDiaria.fecha <= hoy)
            .all()
        )
        r_periodo = pd.DataFrame(filas_periodo, columns=["dni", "nombre", "fecha", "estado"])
        if len(r_periodo):
            r_periodo["fecha"] = pd.to_datetime(r_periodo["fecha"])
            r_periodo["estado_base"] = r_periodo["estado"].apply(lambda s: s.split(" (")[0])
        viajes_vacaciones = calcular_viajes_vacaciones(session, r_periodo, hoy) if len(r_periodo) else []

        # Descansos médicos (últimos 180 días) -- cualquier día cuyo
        # comentario del supervisor menciona "descanso médico". Filtro EN
        # PYTHON, no ILIKE en SQL (Davor, 2026-10-06, dos bugs reales que
        # dejaban este panel SIEMPRE vacío aunque hubiera descansos médicos
        # de verdad, visibles en el Tareo de abajo como "DM"):
        # 1) estado.ilike("FALTA%") es de antes de que "DESCANSO" existiera
        #    como estado_base propio (2026-09-14) -- un descanso médico ya
        #    clasificado como DESCANSO (no FALTA) nunca entraba acá.
        # 2) comentario_supervisor.ilike("%descanso%medic%") compara sin
        #    tilde contra texto real CON tilde ("médico") -- ILIKE de
        #    Postgres es insensible a mayúsculas pero NO a tildes, así que
        #    "medic" nunca matchea "médico". Mismo criterio ya usado y
        #    probado en alertas.py::MOTIVOS_CON_SUSTENTO (ambas variantes,
        #    con y sin tilde, por las dudas de cómo lo haya tipeado cada
        #    supervisor).
        candidatos_descanso = (
            session.query(ClasificacionDiaria.fecha, ClasificacionDiaria.comentario_supervisor)
            .filter(
                ClasificacionDiaria.dni == dni,
                ClasificacionDiaria.fecha >= ventana_desde, ClasificacionDiaria.fecha <= hoy,
                ClasificacionDiaria.comentario_supervisor.isnot(None),
            )
            .order_by(ClasificacionDiaria.fecha.desc())
            .all()
        )
        descansos = [
            (fecha, _homologar_motivo(comentario)) for fecha, comentario in candidatos_descanso
            if "descanso médico" in comentario.lower() or "descanso medico" in comentario.lower()
        ]

        # Historial de cambios (overrides de horario/canal/supervisor/zona/
        # refrigerio) vigentes para esta persona -- ya se validó el scope de
        # `persona` arriba, no hace falta repetirlo acá.
        historial_persona = (
            session.query(HistorialCambio)
            .filter(HistorialCambio.dni == dni)
            .order_by(HistorialCambio.fecha_desde.desc())
            .all()
        )

    finally:
        session.close()

    # Cumplimiento semanal, últimas 6 semanas ISO (incluye la actual) --
    # mismo cálculo de Horas semanales, una corrida por semana. Cada semana
    # queda linkeable (?semana=) para ver su detalle día a día abajo.
    anio_actual, num_actual, _ = hoy.isocalendar()
    cumplimiento_semanal = []
    for i in range(5, -1, -1):
        fecha_ref = hoy - dt.timedelta(weeks=i)
        anio_s, num_s, _ = fecha_ref.isocalendar()
        desde_s, hasta_s = semana_iso(anio_s, num_s)
        detalle_s = calcular_detalle_semana(desde_s, hasta_s, current_user, dni_filtro=dni)
        resumen_s = resumen_por_persona(detalle_s)
        pct = resumen_s.iloc[0]["pct_cumplimiento_sin_faltas"] if len(resumen_s) else None
        cumplimiento_semanal.append({
            # Rango de fechas en vez de "S41" (Davor, 2026-10-06) -- "qué
            # semana es la 41" no se lee de un vistazo, el rango sí.
            "semana": f"{desde_s.strftime('%d.%m')} al {hasta_s.strftime('%d.%m')}",
            "semana_str": f"{anio_s}-W{num_s:02d}",
            "desde": desde_s, "pct": None if pct is None or pd.isna(pct) else pct,
        })

    # Tendencia de cobertura, últimas 6 semanas, día por día -- mismo
    # cálculo que Reportes > Cobertura (PDVs distintos por día, Punto Censo
    # aparte, ver cobertura.matriz_cobertura) y mismos símbolos T/A/F/C de
    # ahí, pero en tira diaria como "Tareo del mes" en vez de barras
    # semanales (Davor, 2026-08-29: "que sea asi como el tareo, de forma
    # diaria... la cantidad de PDVs visitados, con su simbolo").
    cobertura_desde = hoy - dt.timedelta(days=41)
    v_cob = _cargar_visitas(cobertura_desde, hoy, None, dni_filtro=dni)
    if len(v_cob):
        v_normal = v_cob[v_cob["geofence_ok"] & ~v_cob["es_censo"]]
        total_normal = v_normal.groupby("fecha_inicio")["punto_venta_id"].nunique()
        v_censo = v_cob[v_cob["es_censo"]]
        total_censo = v_censo.groupby("fecha_inicio").size()
        total_por_dia = total_normal.add(total_censo, fill_value=0)
        dias_au = set(v_normal[v_normal["tipo_negocio"] == "AUTOSERVICIOS"]["fecha_inicio"].dt.date)
        dias_farma = set(v_normal[v_normal["tipo_negocio"] == "FARMACIA"]["fecha_inicio"].dt.date)
        dias_tradicional = set(v_normal[v_normal["tipo_negocio"] == "TRADICIONAL"]["fecha_inicio"].dt.date)
        dias_censo = set(total_censo.index.date) if len(total_censo) else set()
    else:
        total_por_dia = pd.Series(dtype=float)
        dias_au = dias_farma = dias_tradicional = dias_censo = set()

    valores_no_cero = [int(v) for v in total_por_dia if v > 0]
    prom_cobertura = (sum(valores_no_cero) / len(valores_no_cero)) if valores_no_cero else 0

    tendencia_cobertura = []
    fecha_cursor = cobertura_desde
    while fecha_cursor <= hoy:
        total = int(total_por_dia.get(pd.Timestamp(fecha_cursor), 0))
        tags = []
        if fecha_cursor in dias_tradicional:
            tags.append("tradicional")
        if fecha_cursor in dias_au:
            tags.append("au")
        if fecha_cursor in dias_farma:
            tags.append("farma")
        if fecha_cursor in dias_censo:
            tags.append("censo")
        clase = "muted" if total == 0 else (
            "bad" if prom_cobertura > 0 and total < prom_cobertura * 0.5 else "ok"
        )
        tendencia_cobertura.append({
            "fecha": fecha_cursor, "dia": fecha_cursor.day, "dia_semana": DIAS_ES[fecha_cursor.weekday()][:2],
            "total": total, "clase": clase, "tags": tags,
        })
        fecha_cursor += dt.timedelta(days=1)

    # Detalle día a día -- para ver DÓNDE está el cuello de botella detrás
    # de un % bajo (Davor, 2026-08-23), no solo el número agregado. Semana
    # seleccionable igual que Horas semanales (?semana=2026-W34); si no se
    # pasa, la última semana con datos reales (no necesariamente la
    # calendario actual, que puede no tener nada cargado todavía).
    semana_str_qs = request.args.get("semana", "")
    if len(semana_str_qs) == 8 and semana_str_qs[4] == "-" and semana_str_qs[5] == "W":
        try:
            anio_v, num_v = int(semana_str_qs[:4]), int(semana_str_qs[6:])
        except ValueError:
            anio_v, num_v = anio_actual, num_actual
    else:
        anio_v, num_v = anio_actual, num_actual
    desde_v, hasta_v = semana_iso(anio_v, num_v)
    detalle_semana_vista = calcular_detalle_semana(desde_v, hasta_v, current_user, dni_filtro=dni)
    detalle_dias = []
    if len(detalle_semana_vista):
        for _, row in detalle_semana_vista.sort_values("fecha").iterrows():
            estado_base = row["estado"].split(" (")[0]
            detalle_dias.append({
                "fecha": row["fecha"].strftime("%d/%m"),
                "dia_semana": DIAS_ES[row["fecha"].weekday()],
                "estado": row["estado"],
                "estado_base": estado_base,
                "estado_corto": _estado_corto(estado_base, row["comentario"]),
                "motivo": _homologar_motivo(row["comentario"]) if estado_base == "FALTA" else None,
                "entrada_real": row["entrada_real"] or "—",
                "entrada_esperada": row["entrada_esperada"] or "—",
                "salida_real": row["salida_real"] or "—",
                "salida_esperada": row["salida_esperada"] or "—",
                "horas_trabajadas": row["horas_trabajadas"] if pd.notna(row["horas_trabajadas"]) else None,
                "horas_a_trabajar": row["horas_a_trabajar"],
            })
    semana_vista_str = f"{anio_v}-W{num_v:02d}"

    # Tardanzas Y salidas anticipadas del mes, combinadas en una sola tabla
    # con las 4 horas (entrada/salida real y programada) -- Davor,
    # 2026-08-26: "deberia salir detalle de las salidas anticipadas quiza
    # junto con tardanzas... Detalle entrada, entrada programada, salida,
    # salida programada". Usa directamente detalle_mes["salida_anticipada_min"]
    # (ya viene de la MISMA columna en la query de calcular_detalle_semana())
    # en vez de una consulta+dict aparte por fecha -- esa consulta separada
    # pisaba en silencio un turno con el otro para un Multicanal de 2 turnos
    # el mismo día (Davor, 2026-09-22); por fila, sin dict-por-fecha
    # intermedio, no hay nada que pisar.
    tardanzas_mes = []
    if len(detalle_mes):
        for _, row in detalle_mes.sort_values("fecha", ascending=False).iterrows():
            estado_base = row["estado"].split(" (")[0]
            es_tardanza = estado_base == "TARDANZA"
            sal_ant = row["salida_anticipada_min"] if pd.notna(row["salida_anticipada_min"]) else None
            es_salida_temprana = sal_ant is not None and sal_ant > SALIDA_ANTICIPADA_MIN
            if not es_tardanza and not es_salida_temprana:
                continue
            horas_trabajadas = row["horas_trabajadas"] if pd.notna(row["horas_trabajadas"]) else None
            horas_a_trabajar = row["horas_a_trabajar"]
            # Motivo + qué compensa (Davor, 2026-11-06) -- comp_estado: None
            # sin motivo cargado; "no" motivo sin compensar; "total" cubre
            # TODO lo que aplica ese día; "parcial" solo una de las dos cosas.
            motivo_comp = row["motivo_compensacion"] if isinstance(row["motivo_compensacion"], str) else ""
            comp_t, comp_s = bool(row["comp_tardanza"]), bool(row["comp_salida"])
            if not motivo_comp:
                comp_estado = None
            elif not (comp_t or comp_s):
                comp_estado = "no"
            elif (not es_tardanza or comp_t) and (not es_salida_temprana or comp_s):
                comp_estado = "total"
            else:
                comp_estado = "parcial"
            tardanzas_mes.append({
                "fecha_iso": row["fecha"].date().isoformat(),
                "fecha": row["fecha"].strftime("%d/%m"),
                "estado": row["estado"],
                "estado_corto": ESTADO_CORTO.get(estado_base, estado_base.title()),
                "canal": _canal_del_dia(row["canal_esperado"], row["canales_marcados"]),
                "tardanza": es_tardanza, "salida_temprana": es_salida_temprana,
                "entrada_real": row["entrada_real"] or "—", "entrada_esperada": row["entrada_esperada"] or "—",
                "salida_real": row["salida_real"] or "—", "salida_esperada": row["salida_esperada"] or "—",
                "horas_trabajadas": horas_trabajadas, "horas_a_trabajar": horas_a_trabajar,
                # Davor, 2026-09-18: "colocar horas trabajadas y horas a
                # trabajar, teniendo en cuenta para saber si recuperó o no
                # sus horas" -- llegó tarde/se fue antes pero si de todos
                # modos cerró sus horas programadas ese día (se quedó
                # después, por ejemplo), no es lo mismo que si además le
                # faltaron horas.
                "recupero": (
                    horas_trabajadas is not None and horas_a_trabajar is not None
                    and horas_trabajadas >= horas_a_trabajar
                ) if horas_trabajadas is not None else None,
                "motivo_comp": motivo_comp, "comp_tardanza": comp_t, "comp_salida": comp_s, "comp_estado": comp_estado,
            })

    # Tabla inferior de compensaciones del mes con su detalle (Davor,
    # 2026-11-06) -- lo mismo que se registra arriba, con horas compensadas y
    # pendientes por día y quién/cuándo lo registró.
    compensaciones_mes = compensaciones_del_mes(dni, mes_desde, mes_hasta, detalle_mes)
    total_comp_h = round(sum(c["horas_compensadas"] for c in compensaciones_mes), 2)
    total_pend_h = round(sum(c["horas_pendientes"] for c in compensaciones_mes), 2)

    # Faltas del mes -- mismo criterio que Tardanzas del mes (Davor,
    # 2026-08-24: "tiene una falta pero no me sale en el detalle del
    # perfil" -- el indicador de arriba ya contaba la falta, pero "Detalle
    # día a día" solo muestra la semana seleccionada, y esta era la única
    # sección que le faltaba su propia lista explícita). Cuenta TODAS las
    # faltas del mes (con o sin sustento), igual que indicador_mes.dias_falta_vacante.
    faltas_mes = []
    if len(detalle_mes):
        for _, row in detalle_mes[detalle_mes["estado"].str.startswith("FALTA")].sort_values("fecha", ascending=False).iterrows():
            faltas_mes.append({
                "fecha": row["fecha"].strftime("%d/%m"),
                "fecha_iso": row["fecha"].date().isoformat(),
                "motivo": _homologar_motivo(row["comentario"]) or "Sin motivo",
            })

    alertas_mes = alertas_periodo(mes_desde, mes_hasta, None, dni_filtro=dni)
    insights = insights_equipo(None, dni_filtro=dni, hasta=hoy)

    return render_template(
        "reportes_ficha.html", usuario=current_user, activo="ficha",
        persona=persona, nombre_supervisor=nombre_supervisor, mes_str=mes_str,
        indicador_mes=indicador_mes, tareo_mes=tareo_mes, viajes_vacaciones=viajes_vacaciones,
        descansos=descansos, cumplimiento_semanal=cumplimiento_semanal, tendencia_cobertura=tendencia_cobertura,
        umbral_cumplimiento_bajo=UMBRAL_CUMPLIMIENTO_BAJO,
        detalle_dias=detalle_dias, semana_vista_str=semana_vista_str,
        desde_v=desde_v, hasta_v=hasta_v, tardanzas_mes=tardanzas_mes, faltas_mes=faltas_mes,
        compensaciones_mes=compensaciones_mes, total_comp_h=total_comp_h, total_pend_h=total_pend_h,
        alertas_mes=alertas_mes, insights=insights,
        historial_persona=historial_persona, campos_historial=CAMPOS_VALIDOS, dias_semana_historial=DIAS_SEMANA_HISTORIAL,
        patron_semanal=patron_semanal, motivos=_motivos_falta(), motivos_descanso=_motivos_descanso(),
    )


HISTORICO_MAX_DIAS_RANGO = 31  # ~1 mes -- cada dia es una consulta aparte (ver mas abajo), un rango gigante seria muy lento

# Mismo mapeo que ya usa reportes_historico.html/asistencia.html en Jinja
# para el badge de Estado -- copiado acá para el filtro server-side de
# "Estado" (Davor, 2026-09-05: "Agregar filtro estado").
_EB_CORTO = {"ASISTIÓ A TIEMPO": "Asistió", "TARDANZA": "Tardanza", "FALTA": "Falta"}


def _eb_corto(estado):
    eb = (estado or "").split(" (")[0]
    return _EB_CORTO.get(eb, eb.title())


@bp.get("/historico")
@requiere_pagina("reportes_historico")
def historico():
    """"Histórico de asistencia diaria" (Davor, 2026-08-29) -- copia de
    "Reporte diario" (asistencia.py) pero viviendo en Reportes, con dos
    diferencias a propósito: la Salida es del MISMO día que la entrada
    (ver _cargar_reporte(..., salida_mismo_dia=True) -- "Reporte diario"
    usa la de ayer porque se manda al cliente a media tarde, antes de que
    el turno de hoy cierre; acá se mira un día puntual del pasado, así que
    hace falta ver SU PROPIA salida), y se puede editar la Hora entrada/
    salida PROGRAMADA para ese día puntual con un boton chico ("solo un
    boton que salga editar y abajo se escriba la nueva hora, algo mas
    pequeño") -- postea directo a historial.crear(), mismo motor que ya
    usa "Historial de cambios" para forzar un horario distinto al Maestro/
    Patrón, sin duplicar esa lógica acá.

    Modo mercaderista (Davor, 2026-09-01: "debo poner un rango de fechas y
    me debe salir un filtro de mercaderista... me debe salir de forma
    diaria en modo horizontal cada día su detalle") -- si se elige una
    persona puntual, la vista cambia de "todos en un solo día" a "un día
    por fila para esa sola persona", en el rango elegido (tope
    HISTORICO_MAX_DIAS_RANGO). Reusa _cargar_reporte(dni_filtro=...) UNA
    VEZ POR DÍA -- cada llamada ya es barata (acotada a un solo DNI), pero
    son varias consultas por día, por eso el tope al rango."""
    fecha_str = request.args.get("fecha") or dt.date.today().isoformat()
    try:
        fecha = dt.date.fromisoformat(fecha_str)
    except ValueError:
        fecha = dt.date.today()
        fecha_str = fecha.isoformat()

    filtro_args, roles_disponibles, regiones_disponibles, supervisores_disponibles, ciudades_disponibles, canales_disponibles = _filtros_admin()
    solo_incidencias = request.args.get("solo_incidencias") == "1"
    # Estado (Davor, 2026-09-05: "Agregar filtro estado") -- mismo criterio
    # que solo_incidencias: filtra las filas YA cargadas, no la consulta a
    # la base. Las opciones salen de lo que realmente aparece ese día/rango
    # (mismo criterio que el resto de los desplegables acá), no una lista
    # fija -- así no se ofrece "Vacante"/"Descanso" si nunca aparecen.
    estado_filtro = request.args.get("estado") or ""

    # El filtro de mercaderista y el rango de fechas son solo para quien YA
    # tiene los demas filtros (admin/analista) -- mismo criterio que
    # _filtros_admin(). Davor, 2026-09-01: "falta las fechas de rango" --
    # desde/hasta se muestran SIEMPRE para admin/analista (no solo despues
    # de elegir mercaderista), asi se pueden elegir ambos en un solo paso.
    mercaderista_filtro = (request.args.get("mercaderista") or "") if roles_disponibles else ""
    mercaderistas_disponibles = []
    if roles_disponibles:
        session = get_session()
        try:
            cond_scope = condicion_scope(Persona, current_user)
            query_m = session.query(Persona.dni, Persona.nombre_completo)
            if cond_scope is not None:
                query_m = query_m.filter(cond_scope)
            mercaderistas_disponibles = sorted(
                ((dni, nombre) for dni, nombre in query_m.all()), key=lambda p: (p[1] or "").title(),
            )
        finally:
            session.close()

    if roles_disponibles:
        desde_str = request.args.get("desde") or fecha_str
        hasta_str = request.args.get("hasta") or fecha_str
        try:
            desde, hasta = dt.date.fromisoformat(desde_str), dt.date.fromisoformat(hasta_str)
        except ValueError:
            desde = hasta = fecha
        if hasta < desde:
            desde, hasta = hasta, desde
        if mercaderista_filtro and (hasta - desde).days > HISTORICO_MAX_DIAS_RANGO:
            desde = hasta - dt.timedelta(days=HISTORICO_MAX_DIAS_RANGO)
        desde_str, hasta_str = desde.isoformat(), hasta.isoformat()
    else:
        desde = hasta = fecha
        desde_str = hasta_str = fecha_str

    if mercaderista_filtro:
        filas, ultima_sync = historico_persona(mercaderista_filtro, desde, hasta, usuario_actual=current_user)
        hay_datos_del_dia = bool(filas)
        estados_disponibles = sorted({_eb_corto(f["estado"]) for f in filas}) if filas else []
        if solo_incidencias and filas:
            filas = [f for f in filas if _estado_base(f["estado"]) == "TARDANZA" or f["salida_temprana"]]
        if estado_filtro and filas:
            filas = [f for f in filas if _eb_corto(f["estado"]) == estado_filtro]
        mercaderista_nombre = dict(mercaderistas_disponibles).get(mercaderista_filtro, mercaderista_filtro)
        return render_template(
            "reportes_historico.html", usuario=current_user, activo="historico",
            modo_mercaderista=True, mercaderista_filtro=mercaderista_filtro, mercaderistas_disponibles=mercaderistas_disponibles,
            mercaderista_nombre=mercaderista_nombre,
            desde_str=desde_str, hasta_str=hasta_str,
            fecha_str=fecha_str, resumen=None, filas=filas, frescura={"ultima_sync": ultima_sync} if ultima_sync else None,
            fecha_reciente=None, hay_datos_del_dia=hay_datos_del_dia,
            filtro_args=filtro_args, roles_disponibles=roles_disponibles, regiones_disponibles=regiones_disponibles,
            supervisores_disponibles=supervisores_disponibles, ciudades_disponibles=ciudades_disponibles,
            canales_disponibles=canales_disponibles, solo_incidencias=solo_incidencias,
            estado_filtro=estado_filtro, estados_disponibles=estados_disponibles,
            motivos=_motivos_falta(),
        )

    # Sin mercaderista elegido: "todos en un solo dia" -- para admin/analista
    # ese dia es `hasta` (el rango de fechas sigue visible en pantalla, pero
    # sin una persona puntual mostrar varios dias x todas las personas seria
    # una tabla gigante, no lo que se pidio); para supervisor sigue siendo
    # el selector simple de un dia (`fecha`, sin rango).
    dia_efectivo = hasta if roles_disponibles else fecha
    resumen, filas, frescura = _cargar_reporte(
        dia_efectivo, usuario_actual=current_user,
        rol_filtro=filtro_args["rol"], region_filtro=filtro_args["region"], supervisor_filtro=filtro_args["supervisor"],
        ciudad_filtro=filtro_args["ciudad"], canal_filtro=filtro_args["canal"],
        salida_mismo_dia=True,
    )
    hay_datos_del_dia = bool(filas)
    estados_disponibles = sorted({_eb_corto(f["estado"]) for f in filas}) if filas else []
    # "Solo tardanzas y salidas antes de hora" (Davor, 2026-08-29) --
    # checkbox sobre las filas ya cargadas, no un filtro de _cargar_reporte()
    # (no acota qué se trae de la base, solo qué se muestra) -- el resumen
    # de arriba (asistio/tardanza/falta) sigue mostrando el total del día
    # completo, sin importar el check.
    if solo_incidencias and filas:
        filas = [f for f in filas if _estado_base(f["estado"]) == "TARDANZA" or f["salida_temprana"]]
    if estado_filtro and filas:
        filas = [f for f in filas if _eb_corto(f["estado"]) == estado_filtro]
    fecha_reciente = None if hay_datos_del_dia else _fecha_mas_reciente_con_datos()
    fecha_str_efectiva = dia_efectivo.isoformat()
    return render_template(
        "reportes_historico.html", usuario=current_user, activo="historico",
        modo_mercaderista=False, mercaderista_filtro=mercaderista_filtro, mercaderistas_disponibles=mercaderistas_disponibles,
        desde_str=desde_str, hasta_str=hasta_str,
        fecha_str=fecha_str_efectiva, resumen=resumen, filas=filas, frescura=frescura, fecha_reciente=fecha_reciente,
        hay_datos_del_dia=hay_datos_del_dia,
        filtro_args=filtro_args, roles_disponibles=roles_disponibles, regiones_disponibles=regiones_disponibles,
        supervisores_disponibles=supervisores_disponibles, ciudades_disponibles=ciudades_disponibles,
        canales_disponibles=canales_disponibles, solo_incidencias=solo_incidencias,
        estado_filtro=estado_filtro, estados_disponibles=estados_disponibles,
        motivos=_motivos_falta(),
    )


@bp.get("/perfil")
@requiere_pagina("reportes_perfil")
def perfil():
    """Punto de entrada para abrir la Ficha de un mercaderista puntual sin
    tener que encontrarlo antes en otra lista y hacerle clic al nombre
    (Davor, 2026-08-29: "esta vista del mercaderista no hay una parte
    donde visualizarla, solo cuando damos click... deberia haber en
    reportes una pestaña... donde pongo el mercaderista y se activa toda
    esa ventana"). Mismo scope que el resto del sitio -- un supervisor solo
    ve su propio equipo en el desplegable, igual que ya le pasa en
    cualquier otra lista.

    `ciudad` (Davor, 2026-08-29: "agregale un filtro ciudad") -- acota el
    desplegable/buscador antes de tipear, útil cuando dos personas
    comparten nombre o hay muchas para una sola ciudad."""
    ciudad_filtro = request.args.get("ciudad") or ""
    session = get_session()
    try:
        cond_scope = condicion_scope(Persona, current_user)

        query_ciudades = session.query(Persona.ciudad).filter(Persona.ciudad.isnot(None))
        if cond_scope is not None:
            query_ciudades = query_ciudades.filter(cond_scope)
        ciudades_disponibles = sorted({c for (c,) in query_ciudades.distinct().all() if c})

        query = session.query(Persona.dni, Persona.nombre_completo)
        if cond_scope is not None:
            query = query.filter(cond_scope)
        if ciudad_filtro:
            query = query.filter(Persona.ciudad == ciudad_filtro)
        # Tupla plana (no el Row de SQLAlchemy que devuelve .all()) -- hace
        # falta para que |tojson la pueda serializar tal cual en el buscador
        # con sugerencias del template.
        personas_disponibles = sorted(
            ((dni, nombre) for dni, nombre in query.all()), key=lambda p: (p[1] or "").title(),
        )
    finally:
        session.close()
    return render_template(
        "reportes_perfil.html", usuario=current_user, activo="perfil",
        personas_disponibles=personas_disponibles,
        ciudad_filtro=ciudad_filtro, ciudades_disponibles=ciudades_disponibles,
    )
