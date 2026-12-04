# -*- coding: utf-8 -*-
"""Filtra qué Personas puede ver cada usuario logueado. Dos niveles:

- **Analista**: acotado a su cliente_id_athena (ver admin.py -- "un
  analista = un cliente fijo"). Sin esto, cualquier analista veía
  nombres/DNI de clientes que no eran el suyo.
- **Supervisor**: acotado a su equipo directo (Persona.supervisor_dni ==
  su propio DNI, via Usuario.dni_asociado). Sin esto, un supervisor veía
  todo el equipo del cliente, no solo el suyo.
- **Cliente / Coordinador** (Davor, 2026-10-06): acotado al equipo de UNO
  O VARIOS supervisores elegidos por un admin (UsuarioSupervisorVisible,
  ver models.py) -- mismo alcance de datos para ambos roles, la diferencia
  es qué páginas/permisos tienen por default (permisos.py). "Cliente":
  alguien externo (ej. Essity/Sancela) que solo debe ver ciertos equipos
  puntuales. "Coordinador": la versión interna del mismo mecanismo, con
  más páginas habilitadas por default (como Supervisor).

- **Analista de canal**: acotado a su canal_asignado (Diego=Farmacia,
  Yeny=Autoservicio, Kevin=Tradicional -- 2026-08-27). Antes todos los
  analistas del mismo cliente_id_athena veían TODO ese grupo sin importar
  canal (por eso Diego veía headcount Tradicional). Ve una Persona si su
  canal principal coincide O si tiene algún día de PatronRecurrente en ese
  canal -- esto último es lo que deja que un mercaderista compartido entre
  canales (ej. canal="MULTICANAL", unos días Farmacia otros Autoservicio)
  aparezca para CADA analista de canal en el suyo, sin duplicar la fila
  (Persona sigue siendo una sola fila por DNI -- admin la ve una sola vez).
  Un analista puede tener VARIOS canales (Davor, 2026-11-05) -- ve la unión
  de todos, ver canales_asignados_de().

Admin ve todo (supervisión cruzada). Un usuario sin nada de esto asignado
todavía también ve todo -- para no romper accesos existentes en silencio;
asignale un cliente_id_athena/dni_asociado en Usuarios para acotarlo."""
from sqlalchemy import func, select

from dimension_models import PatronRecurrente, PersonaSupervisorCanal, PersonaZonaCanal
from models import Usuario, UsuarioSupervisorVisible


def condicion_scope(persona_model, usuario_actual):
    """None = sin restricción. Si no es None, es una condición SQLAlchemy
    lista para pasarle a .filter(...) sobre una query que ya tenga
    `persona_model` (dimension_models.Persona) unida/consultada."""
    if usuario_actual.rol == "admin":
        return None
    if usuario_actual.rol == "supervisor" and usuario_actual.dni_asociado:
        # Candidatos por ceros a la izquierda (Davor, 2026-12-04, hallazgo
        # real: Edith Camacho, supervisora, viendo 0 personas) -- el ETL de
        # carga masiva ANTES le quitaba cualquier cero a la izquierda a
        # Persona.supervisor_dni (ya corregido, ver parseo_headcount.py/
        # motor_clasificacion.py), así que admin.py ANTES le quitaba el
        # mismo cero a dni_asociado al guardarlo, para que ambos lados
        # calzaran. Eso se rompe apenas uno de los dos lados queda con el
        # cero real y el otro sin él (el caso real de Edith: su equipo
        # trae supervisor_dni="09919446", pero su dni_asociado había
        # quedado guardado como "9919446"). En vez de adivinar cuál
        # convención tiene cada dato (viejo truncado vs. nuevo sin tocar),
        # se arman las 2 variantes razonables de dni_asociado (tal cual se
        # guardó, y rellenado a 8 dígitos) y se matchea contra CUALQUIERA
        # de las dos -- tolera ambas convenciones sin tener que migrar
        # datos viejos.
        dni_tal_cual = usuario_actual.dni_asociado.strip()
        candidatos = {dni_tal_cual, dni_tal_cual.zfill(8)}
        # Excluir al propio supervisor de su equipo -- en el Maestro
        # Headcount algunos supervisores quedaron con su propio DNI como
        # supervisor_dni (auto-referenciado), y sin este filtro se veían a
        # sí mismos en su propia lista de mercaderistas (Davor, 2026-08-24:
        # "no tendria sentido").
        return persona_model.supervisor_dni.in_(candidatos) & persona_model.dni.notin_(candidatos)
    if usuario_actual.rol in ("cliente", "coordinador"):
        # A diferencia de "supervisor" (un solo dni_asociado, el propio),
        # un cliente/coordinador puede tener VARIOS supervisores asignados
        # (Davor, 2026-10-06) -- ve el equipo de CADA UNO, supervisor
        # incluido (acá sí tiene sentido mostrarlo: a diferencia de un
        # supervisor mirando su propia pantalla, alguien viendo "el equipo
        # del supervisor X" espera ver también a X). "coordinador" es la
        # versión INTERNA de este mismo mecanismo (más páginas por default,
        # ver permisos.py) -- el alcance de datos es idéntico a "cliente".
        # Sin ningún supervisor asignado todavía: no ve a NADIE -- a
        # propósito, distinto del fallback "sin nada asignado ve todo" de
        # más abajo (ese existe para no romper usuarios YA EXISTENTES de
        # otros roles; un cliente/coordinador nuevo sin configurar es
        # justamente el caso donde hay que pecar de restrictivo, no de
        # expuesto).
        # Mismas 2 variantes por DNI que el branch de "supervisor" de arriba
        # (tal cual se guardó + relleno a 8 dígitos) -- mismo motivo, mismo
        # arreglo (Davor, 2026-12-04).
        dnis = set()
        for s in UsuarioSupervisorVisible.query.filter_by(usuario_id=usuario_actual.id).all():
            dni_tal_cual = s.supervisor_dni.strip()
            dnis.update({dni_tal_cual, dni_tal_cual.zfill(8)})
        return (persona_model.supervisor_dni.in_(dnis)) | (persona_model.dni.in_(dnis))
    canales = canales_asignados_de(usuario_actual)
    if canales:
        return condicion_canal(persona_model, canales)
    if usuario_actual.cliente_id_athena is not None:
        correos = [
            u.email for u in Usuario.query.filter_by(cliente_id_athena=usuario_actual.cliente_id_athena).all()
        ]
        return persona_model.analista_propietario.in_(correos)
    return None


# Canales asignables/filtrables -- mismo vocabulario que admin.py::CANALES_ASIGNABLES
# (canal_asignado de Usuario) y Persona.canal. Compartido acá porque tanto
# scoping como el nuevo filtro de canal para admin (2026-08-29, Davor: "en
# mi caso que soy admin, debo tener un filtro para ver Tradicional,
# Farmacia y AU") necesitan la misma lista.
CANALES_FILTRABLES = ["FARMACIA", "AUTOSERVICIO", "TRADICIONAL"]

# Persona.canal es texto libre tipeado en el Excel de Headcount -- "AUTOSERVICIOS"
# (plural) y "AUTOSERVICIO" (singular, la forma que usa el resto del sistema:
# CANALES_FILTRABLES, canal_asignado de Usuario, canales_marcados normalizado
# por el motor) conviven en la base como si fueran canales distintos (Davor,
# 2026-09-04: "Homologa autoservicio y autoservicios" -- salían como 2
# opciones separadas en el filtro de Canal de Reporte diario). Ambas formas
# deben tratarse como EL MISMO canal en cualquier comparación/filtro/scoping.
CANAL_VARIANTES = {
    "AUTOSERVICIO": ("AUTOSERVICIO", "AUTOSERVICIOS"),
    "FARMACIA": ("FARMACIA", "FARMACIAS"),
    "TRADICIONAL": ("TRADICIONAL", "TRADICIONALES"),
}


def canonizar_canal(valor):
    """Devuelve la forma canónica (singular, MAYÚSCULAS) de un canal tipeado
    libremente -- "Autoservicios"/"AUTOSERVICIOS" -> "AUTOSERVICIO", etc.
    None/vacío se devuelve tal cual."""
    if not valor:
        return valor
    v = valor.strip().upper()
    for canonico, variantes in CANAL_VARIANTES.items():
        if v in variantes:
            return canonico
    return v


def canales_asignados_de(usuario):
    """Lista de canales asignados a `usuario`, canonizados y sin repetir --
    [] si no tiene ninguno. Usuario.canal_asignado guarda varios separados
    por coma (Davor, 2026-11-05: "que sea opción múltiple los canales"), en
    la misma columna de texto para no necesitar migración: una cuenta con un
    solo canal ya guardado se lee igual que antes."""
    valor = getattr(usuario, "canal_asignado", None) if usuario else None
    if not valor:
        return []
    canales = (canonizar_canal(c) for c in valor.split(","))
    return list(dict.fromkeys(c for c in canales if c))


def canal_del_dia_coincide(canal_esperado, canales_marcados, canales_objetivo):
    """¿Esta fila (ClasificacionDiaria, u otro reporte que lea las mismas 2
    columnas) corresponde a un día realmente trabajado en ALGUNO de
    `canales_objetivo` (set, ya canonizados -- el filtro de Canal admite
    selección múltiple en el Dashboard)? -- "Canal: solo días trabajados en
    ese canal" (Davor, 2026-10-09, Dashboard; 2026-10-16, llevado también a
    Horas programadas vs trabajadas): el Canal de arriba ya filtra PERSONAS
    (condicion_canal()/aplicar_filtros_extra() -- alguien que ALGUNA vez
    trabaja ese canal), pero un Multicanal de Tradicional que cubrió
    Autoservicio un día puntual seguía sumando ESE día a las stats de
    Tradicional. Prioriza canales_marcados (canal REAL de la visita GPS,
    mismo criterio que asistencia.py::_canal_para_mostrar(), con "Otro"
    descartado) y cae a canal_esperado (lo programado) cuando no hay
    marcación real (Falta/Vacante/Descanso/Vacaciones).

    Movido acá desde app.py (era `_canal_del_dia_coincide`, uso exclusivo
    del Dashboard) para poder reusarlo sin import circular desde
    horas_semanales.py -- `isinstance(..., str)` en vez de solo
    `if canales_marcados:` (bug real encontrado al reusarlo ahí, 2026-10-16):
    app.py arma `filas` desde tuplas de SQLAlchemy, donde NULL llega como
    None (falsy, `if canales_marcados:` alcanzaba); horas_semanales.py arma
    un DataFrame de pandas con esas mismas filas, y una columna CON ALGÚN
    valor NULL en el lote puede terminar como NaN (float), no None -- NaN
    es *truthy* en Python, así que `if canales_marcados:` lo dejaba pasar
    y `.split(",")` reventaba con AttributeError."""
    if isinstance(canales_marcados, str) and canales_marcados:
        marcados = {
            canonizar_canal(p.strip()) for p in canales_marcados.split(",")
            if p.strip() and p.strip() != "Otro"
        }
        if marcados:
            return bool(marcados & canales_objetivo)
    return canonizar_canal(canal_esperado) in canales_objetivo


def _como_lista(valor):
    """Normaliza un filtro que puede llegar como un solo valor (string,
    la mayoría de los llamadores existentes) o como varios (lista/tupla,
    Davor 2026-09-04: "Agregar opción multiple en los filtros", ver
    Personal) -- así el resto del código no necesita distinguir los dos
    casos."""
    if not valor:
        return []
    return [valor] if isinstance(valor, str) else list(valor)


def condicion_canal(persona_model, canal):
    """Misma condición que el branch de canal_asignado en condicion_scope(),
    factorizada para reusar en el filtro de canal de admin (aplicar_filtros_extra) --
    ve una Persona si su canal principal coincide (tolerando variantes de
    CANAL_VARIANTES) O si tiene algún día de PatronRecurrente en ese canal
    (mercaderistas compartidos entre canales).

    NO se usa PersonaZonaCanal acá (Davor, 2026-10-07: se probó y se
    revirtió el mismo día) -- el campo "Farmacia/AU" de la pantalla
    Personal es una sola caja combinada que app.py escribe en los canales
    FARMACIA y AUTOSERVICIO a la vez (ver personal_editar_masivo()), así
    que casi cualquier Multicanal con algo ahí termina con una fila
    PersonaZonaCanal(canal="FARMACIA") aunque nunca trabaje farmacia --
    usarla como criterio de visibilidad exponía mercaderistas 100%
    Autoservicio al analista de Farmacia. La señal confiable de "esta
    persona trabaja este canal" sigue siendo el canal principal o un día
    real en PatronRecurrente, no el override de zona/supervisor.

    `canal` acepta un solo canal (string) o varios (lista/tupla) -- con
    varios, es "cualquiera de ellos" (unión de variantes de todos)."""
    variantes = set()
    for c in _como_lista(canal):
        canal_norm = canonizar_canal(c)
        variantes.update(CANAL_VARIANTES.get(canal_norm, (canal_norm,)))
    dnis_con_ese_canal = select(PatronRecurrente.dni).where(func.upper(PatronRecurrente.canal_dia).in_(variantes))
    return (func.upper(persona_model.canal).in_(variantes)) | persona_model.dni.in_(dnis_con_ese_canal)


def overrides_supervisor_canal(session, dnis, usuario_actual):
    """{dni: supervisor_dni} para las Personas de `dnis` que tengan un
    supervisor DISTINTO para el canal_asignado de `usuario_actual` -- caso
    puntual (Davor, 2026-08-29): un mercaderista compartido entre canales
    puede tener un supervisor real distinto por Tradicional que por
    Farmacia/AU, fijo por canal (no varía según qué canal le toque
    trabajar ese día puntual, por eso no es PatronRecurrente). {} si no hay
    `dnis` que consultar -- la inmensa mayoría de personas nunca tiene fila
    en persona_supervisor_canal, así que en ese caso simplemente seguí
    usando Persona.supervisor_dni.

    Sin canal_asignado (admin, o un analista sin canal fijo -- ve TODOS los
    canales a la vez, ej. Reporte diario de Davor): no hay un solo canal
    para elegir la fila correcta, pero si TODOS los canales de esa persona
    ya apuntan al MISMO supervisor no hace falta desambiguar -- se usa ese
    (Davor, 2026-09-22: Chaupi Cuba Marilin Cecilia, Multicanal
    Farmacia+Autoservicio con el mismo supervisor Jesús Marquez en los 2,
    aparecía SIN supervisor en Reporte diario porque antes esta función
    devolvía {} entero para cualquiera sin canal_asignado). Si los
    supervisores difieren entre canales, sigue sin resolver acá -- elegir
    CUÁL de los 2 mostrar sin saber qué canal trabajó ese día puntual sería
    inventar un dato, no resolver la ambigüedad."""
    if not dnis:
        return {}
    canales = canales_asignados_de(usuario_actual)
    if canales:
        filas = (
            session.query(PersonaSupervisorCanal.dni, PersonaSupervisorCanal.supervisor_dni)
            .filter(
                PersonaSupervisorCanal.dni.in_(dnis),
                func.upper(PersonaSupervisorCanal.canal).in_(canales),
            )
            .all()
        )
        # Con varios canales asignados, misma regla que abajo: si difieren
        # los supervisores entre esos canales no se elige uno inventando.
        supervisores = {}
        for dni, supervisor_dni in filas:
            supervisores.setdefault(dni, set()).add(supervisor_dni)
        return {dni: next(iter(s)) for dni, s in supervisores.items() if len(s) == 1}
    todos = todos_overrides_supervisor_canal(session, dnis)
    return {
        dni: pares[0][1]
        for dni, pares in todos.items()
        if len({supervisor_dni for _canal, supervisor_dni in pares}) == 1
    }


def todos_overrides_supervisor_canal(session, dnis):
    """{dni: [(canal, supervisor_dni), ...]} SIN filtrar por el canal del
    usuario que mira -- a diferencia de overrides_supervisor_canal() (pensada
    para pintar UN reporte ya acotado a un canal), esto es para la pantalla
    Personal (Davor, 2026-08-29: "que aparezca el nombre y también si hay 2
    supers para ese mercaderista"), donde admin/analista necesitan ver TODOS
    los supervisores por canal de un compartido de un vistazo, no solo el
    que aplicaría a su propio canal_asignado."""
    if not dnis:
        return {}
    filas = (
        session.query(PersonaSupervisorCanal.dni, PersonaSupervisorCanal.canal, PersonaSupervisorCanal.supervisor_dni)
        .filter(PersonaSupervisorCanal.dni.in_(dnis))
        .all()
    )
    resultado = {}
    for dni, canal, supervisor_dni in filas:
        resultado.setdefault(dni, []).append((canal, supervisor_dni))
    return resultado


def todos_overrides_zona_canal(session, dnis):
    """{dni: [(canal, zona), ...]} -- mismo patrón que
    todos_overrides_supervisor_canal(), para la pantalla Personal (Davor,
    2026-09-04: "Misma lógica para zonas, ya que tienen zonas por canal
    también")."""
    if not dnis:
        return {}
    filas = (
        session.query(PersonaZonaCanal.dni, PersonaZonaCanal.canal, PersonaZonaCanal.zona)
        .filter(PersonaZonaCanal.dni.in_(dnis))
        .all()
    )
    resultado = {}
    for dni, canal, zona in filas:
        resultado.setdefault(dni, []).append((canal, zona))
    return resultado


def aplicar_filtros_extra(query, persona_model, rol_filtro=None, region_filtro=None, supervisor_filtro=None, ciudad_filtro=None, canal_filtro=None, subcanal_filtro=None, estado_filtro=None):
    """Filtros de Rol/Región/Supervisor/Ciudad de Reportes y Marcar
    asistencia (Davor, 2026-08-24/25) -- encima del scope de acceso
    (condicion_scope), no en vez de. Solo admin/analista le pasan valores
    acá ("para supervisor no debería aparecer filtros"); para supervisor
    estos argumentos quedan en None y esta función no hace nada.

    `canal_filtro` (Davor, 2026-08-29) -- SOLO para admin: un analista de
    canal ya está acotado a su canal_asignado por condicion_scope(), no
    necesita elegir; el admin ve todo por defecto y con esto puede acotarse
    a un canal puntual para revisar, igual que ya podía por Rol/Región/etc.

    `estado_filtro` (Davor, 2026-09-04, "Personal" -- filtrar solo Activos):
    Persona.estado es Activo/Inactivo/Vacante ("Vacante" = alguien de baja
    cuya posición sigue sin reemplazo, ver dar_de_baja_submit() -- no es un
    error de datos, la fila se mantiene visible A PROPÓSITO para no perder
    el hilo hasta que "Agregar reemplazo" la cubra).

    Cada filtro acepta un solo valor (string, uso histórico) o varios
    (lista/tupla, Davor 2026-09-04: "Agregar opción multiple en los
    filtros", ver Personal) -- via _como_lista()/condicion_canal(), sin
    cambio para los llamadores que siguen pasando un solo valor."""
    if rol_filtro:
        query = query.filter(persona_model.rol.in_(_como_lista(rol_filtro)))
    if region_filtro:
        query = query.filter(persona_model.region.in_(_como_lista(region_filtro)))
    if supervisor_filtro:
        query = query.filter(persona_model.supervisor_dni.in_(_como_lista(supervisor_filtro)))
    if ciudad_filtro:
        query = query.filter(persona_model.ciudad.in_(_como_lista(ciudad_filtro)))
    if canal_filtro:
        query = query.filter(condicion_canal(persona_model, canal_filtro))
    if subcanal_filtro:
        query = query.filter(persona_model.subcanal.in_(_como_lista(subcanal_filtro)))
    if estado_filtro:
        query = query.filter(persona_model.estado.in_(_como_lista(estado_filtro)))
    return query
