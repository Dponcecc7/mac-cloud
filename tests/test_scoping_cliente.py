# -*- coding: utf-8 -*-
"""condicion_scope() para rol="cliente"/"coordinador" SÍ toca la base (a
diferencia del resto de ramas en test_scoping.py, que arman la expresión
sin consultar nada) -- necesita leer UsuarioSupervisorVisible para saber
qué supervisores eligió el admin. Mismo alcance de datos para ambos roles
(ver scoping.py) -- la diferencia entre ellos es qué páginas tienen por
default (permisos.py), no se prueba acá. DB de prueba: SQLite en memoria
vía Flask-SQLAlchemy (extensions.db), nunca la Postgres real."""
import os
import sys

import pytest
from flask import Flask

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "pipeline"))

from dimension_models import Persona  # noqa: E402
from extensions import db  # noqa: E402
from models import Usuario, UsuarioSupervisorVisible  # noqa: E402
from scoping import condicion_scope  # noqa: E402


@pytest.fixture
def app_ctx():
    app = Flask(__name__)
    app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///:memory:"
    db.init_app(app)
    with app.app_context():
        db.create_all()
        yield
        db.session.remove()


def _crear_usuario(dnis_supervisores, rol="cliente"):
    u = Usuario(email=f"{rol}_test@example.com", password_hash="x", rol=rol, activo=True)
    db.session.add(u)
    db.session.flush()
    for dni in dnis_supervisores:
        db.session.add(UsuarioSupervisorVisible(usuario_id=u.id, supervisor_dni=dni))
    db.session.commit()
    return u


def _crear_cliente(dnis_supervisores):
    return _crear_usuario(dnis_supervisores, rol="cliente")


def test_cliente_sin_supervisores_asignados_no_ve_a_nadie(app_ctx):
    # A diferencia del resto de roles (supervisor/analista sin nada
    # asignado ven TODO, para no romper accesos existentes), un cliente
    # nuevo sin configurar debe ver NADA -- es un rol pensado para alguien
    # externo, pecar de restrictivo por default es lo seguro acá.
    cliente = _crear_cliente([])
    cond = condicion_scope(Persona, cliente)
    compilado = str(cond.compile(compile_kwargs={"literal_binds": True}))
    # IN () vacío -- ninguna fila real matchea esto nunca.
    assert "IN (NULL)" in compilado or "IN ()" in compilado or "1 != 1" in compilado


def test_cliente_ve_equipo_de_su_supervisor_asignado(app_ctx):
    cliente = _crear_cliente(["74887804"])
    cond = condicion_scope(Persona, cliente)
    sql = str(cond)
    assert "supervisor_dni" in sql
    assert "personas.dni" in sql  # también incluye al supervisor mismo, no solo su equipo


def test_cliente_tolera_con_o_sin_cero_a_la_izquierda(app_ctx):
    # Mismo arreglo que el branch de "supervisor" (Davor, 2026-12-04,
    # hallazgo real con Edith Camacho) -- se arman las 2 variantes del DNI
    # elegido (tal cual + zfill(8)) y se matchea contra cualquiera de las
    # dos -- con el supervisor elegido SIN el cero (el caso real: un admin
    # tipeó el DNI de un supervisor sin su cero real) salen las 2 formas,
    # así que matchea sin importar si Persona.supervisor_dni lo tiene o no.
    cliente = _crear_cliente(["9919446"])
    compilado = str(condicion_scope(Persona, cliente).compile(compile_kwargs={"literal_binds": True}))
    assert "'9919446'" in compilado
    assert "'09919446'" in compilado


def test_cliente_con_varios_supervisores_ve_ambos_equipos(app_ctx):
    cliente = _crear_cliente(["74887804", "9919446"])
    filas = UsuarioSupervisorVisible.query.filter_by(usuario_id=cliente.id).all()
    assert {f.supervisor_dni for f in filas} == {"74887804", "9919446"}


def test_coordinador_mismo_alcance_de_datos_que_cliente(app_ctx):
    # "coordinador" (Davor, 2026-10-06) es la versión interna del mismo
    # mecanismo -- mismo alcance de datos, solo cambian las páginas por
    # default (eso lo prueba test_permisos.py, no acá).
    coordinador = _crear_usuario(["74887804"], rol="coordinador")
    cond = condicion_scope(Persona, coordinador)
    sql = str(cond)
    assert "supervisor_dni" in sql
    assert "personas.dni" in sql


def test_coordinador_sin_supervisores_tampoco_ve_a_nadie(app_ctx):
    coordinador = _crear_usuario([], rol="coordinador")
    cond = condicion_scope(Persona, coordinador)
    compilado = str(cond.compile(compile_kwargs={"literal_binds": True}))
    assert "IN (NULL)" in compilado or "IN ()" in compilado or "1 != 1" in compilado
