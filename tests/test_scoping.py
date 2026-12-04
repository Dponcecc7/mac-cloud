# -*- coding: utf-8 -*-
"""condicion_scope()/condicion_canal() arman una expresión SQLAlchemy y la
devuelven SIN ejecutarla -- construir un BinaryExpression no toca la base,
así que se puede probar la lógica de qué expresión sale para cada rol sin
Postgres. Se usa el modelo Persona real (dimension_models) en vez de un
mock -- comparar Persona.dni == "123" ya funciona sin conexión, es
exactamente lo que hace la app antes de pasarlo a .filter()."""
from dimension_models import Persona
from scoping import canal_del_dia_coincide, canales_asignados_de, condicion_canal, condicion_scope


class UsuarioFalso:
    def __init__(self, rol, dni_asociado=None, canal_asignado=None, cliente_id_athena=None):
        self.rol = rol
        self.dni_asociado = dni_asociado
        self.canal_asignado = canal_asignado
        self.cliente_id_athena = cliente_id_athena


def test_admin_no_tiene_restriccion():
    admin = UsuarioFalso("admin")
    assert condicion_scope(Persona, admin) is None


def test_supervisor_sin_dni_asociado_no_tiene_restriccion():
    # Comportamiento explicito documentado: "un usuario sin nada de esto
    # asignado todavia tambien ve todo -- para no romper accesos existentes
    # en silencio".
    supervisor = UsuarioFalso("supervisor", dni_asociado=None)
    assert condicion_scope(Persona, supervisor) is None


def test_supervisor_con_dni_asociado_se_acota_a_su_equipo():
    supervisor = UsuarioFalso("supervisor", dni_asociado="9919446")
    cond = condicion_scope(Persona, supervisor)
    assert cond is not None
    sql = str(cond)
    assert "supervisor_dni" in sql
    # Se excluye a si mismo de su propio equipo (auto-referencia real en
    # el Maestro Headcount, Davor 2026-08-24: "no tendria sentido") -- via
    # NOT IN (ver test_dni_asociado_tolera_con_o_sin_cero_a_la_izquierda),
    # no "!=", desde que se toleran 2 variantes de DNI a la vez.
    assert "personas.dni NOT IN" in sql


def test_dni_asociado_tolera_con_o_sin_cero_a_la_izquierda():
    # Hallazgo real (Davor, 2026-12-04): Edith Camacho, supervisora, veía 0
    # personas -- su equipo trae supervisor_dni="09919446" (con el cero
    # real), pero su dni_asociado había quedado guardado como "9919446"
    # (sin él, por una normalización vieja en admin.py que ya no corre).
    # Ahora se arman las 2 variantes (tal cual + zfill(8)) y se matchea
    # contra CUALQUIERA de las dos -- zfill(8) solo RELLENA, nunca recorta,
    # así que con dni_asociado="9919446" (sin el cero) salen las 2 formas;
    # con "09919446" (ya con el cero) zfill(8) es un no-op y sale solo esa,
    # que de todos modos matchea directo contra lo que Edith tiene guardado
    # de verdad en supervisor_dni.
    supervisor_sin_cero = UsuarioFalso("supervisor", dni_asociado="9919446")
    compilado_sin_cero = str(condicion_scope(Persona, supervisor_sin_cero).compile(compile_kwargs={"literal_binds": True}))
    assert "'9919446'" in compilado_sin_cero
    assert "'09919446'" in compilado_sin_cero

    supervisor_con_cero = UsuarioFalso("supervisor", dni_asociado="09919446")
    compilado_con_cero = str(condicion_scope(Persona, supervisor_con_cero).compile(compile_kwargs={"literal_binds": True}))
    assert "'09919446'" in compilado_con_cero


def test_analista_de_canal_usa_condicion_canal():
    analista_canal = UsuarioFalso("analista", canal_asignado="FARMACIA")
    cond = condicion_scope(Persona, analista_canal)
    assert cond is not None
    assert str(cond) == str(condicion_canal(Persona, "FARMACIA"))


def test_canales_asignados_lee_uno_o_varios():
    assert canales_asignados_de(UsuarioFalso("analista")) == []
    assert canales_asignados_de(None) == []
    assert canales_asignados_de(UsuarioFalso("analista", canal_asignado="FARMACIA")) == ["FARMACIA"]
    multiple = UsuarioFalso("analista", canal_asignado="FARMACIA, autoservicios,FARMACIA,")
    assert canales_asignados_de(multiple) == ["FARMACIA", "AUTOSERVICIO"]


def test_analista_con_varios_canales_ve_la_union():
    analista = UsuarioFalso("analista", canal_asignado="FARMACIA,TRADICIONAL")
    cond = condicion_scope(Persona, analista)
    compilado = str(cond.compile(compile_kwargs={"literal_binds": True}))
    assert "'FARMACIA'" in compilado
    assert "'TRADICIONAL'" in compilado
    assert "'AUTOSERVICIO'" not in compilado


def test_condicion_canal_normaliza_mayusculas_y_espacios():
    cond1 = condicion_canal(Persona, "farmacia")
    cond2 = condicion_canal(Persona, "  Farmacia  ")
    cond3 = condicion_canal(Persona, "FARMACIA")
    assert str(cond1) == str(cond2) == str(cond3)


def test_usuario_sin_nada_asignado_no_tiene_restriccion():
    # cliente_id_athena=None hace que la funcion nunca llegue a consultar
    # Usuario.query (esa rama solo se ejecuta si NO es None) -- por eso se
    # puede probar sin base de datos.
    usuario = UsuarioFalso("analista", cliente_id_athena=None)
    assert condicion_scope(Persona, usuario) is None


# canal_del_dia_coincide() -- Davor, 2026-10-09 (Dashboard) / 2026-10-16
# (llevado también a Horas programadas vs trabajadas, "agregar la
# condicional del dashboard, solo días trabajados en ese canal"). Prioriza
# canales_marcados (visita GPS real) sobre canal_esperado (lo programado),
# y descarta "Otro" de canales_marcados.
def test_canal_del_dia_prioriza_marcado_sobre_esperado():
    # Multicanal programado en Tradicional, pero la visita GPS real de ese
    # día fue a un PDV de Autoservicio -- el día cuenta como Autoservicio,
    # no como lo programado.
    assert canal_del_dia_coincide("Tradicional", "Autoservicios", {"AUTOSERVICIO"}) is True
    assert canal_del_dia_coincide("Tradicional", "Autoservicios", {"TRADICIONAL"}) is False


def test_canal_del_dia_cae_a_esperado_sin_marcacion_real():
    # Falta/Vacante/Descanso/Vacaciones -- sin visita GPS, usa lo programado.
    assert canal_del_dia_coincide("Farmacia", None, {"FARMACIA"}) is True
    assert canal_del_dia_coincide("Farmacia", "", {"TRADICIONAL"}) is False


def test_canal_del_dia_descarta_otro_de_los_marcados():
    # "Otro" en canales_marcados no cuenta como coincidencia con nada --
    # si ESE es el único marcado, cae a canal_esperado igual que sin marcación.
    assert canal_del_dia_coincide("Tradicional", "Otro", {"TRADICIONAL"}) is True
    assert canal_del_dia_coincide("Autoservicio", "Otro", {"TRADICIONAL"}) is False


def test_canal_del_dia_no_revienta_con_nan_de_pandas():
    # Bug real encontrado contra producción (2026-10-16): un DataFrame de
    # pandas armado desde filas con canales_marcados=None puede terminar
    # representando esa columna como NaN (float), no None -- NaN es
    # *truthy* en Python, así que un "if canales_marcados:" simple dejaba
    # pasar un float a .split(",") y reventaba con AttributeError.
    assert canal_del_dia_coincide("Tradicional", float("nan"), {"TRADICIONAL"}) is True
    assert canal_del_dia_coincide("Tradicional", float("nan"), {"FARMACIA"}) is False


def test_canal_del_dia_multicanal_con_2_turnos_coincide_si_cualquiera_matchea():
    # canales_marcados puede traer varios canales separados por coma (2
    # turnos reales el mismo día) -- coincide si CUALQUIERA de los
    # objetivo está entre los marcados.
    assert canal_del_dia_coincide("Multicanal", "Farmacia, Autoservicios", {"TRADICIONAL"}) is False
    assert canal_del_dia_coincide("Multicanal", "Farmacia, Autoservicios", {"TRADICIONAL", "FARMACIA"}) is True
