# -*- coding: utf-8 -*-
import json
from functools import wraps

from flask import Blueprint, flash, redirect, render_template, request, url_for
from flask_login import current_user, login_required
from werkzeug.security import generate_password_hash

from extensions import db
from models import Usuario, UsuarioSupervisorVisible
from permisos import PAGINAS_REPORTES, PAGINAS_TOP, TODAS_LAS_CLAVES, paginas_de

bp = Blueprint("admin", __name__, url_prefix="/admin")


def _supervisores_disponibles():
    """[(dni, nombre), ...] -- todo DNI que aparece como supervisor_dni de
    alguien en Persona, con su nombre (mismo criterio que app.py::q_sup
    para el dashboard: "supervisor real" es quien alguien más tiene cargado
    como tal, no un Rol de texto libre que puede estar mal tipeado)."""
    from dimension_models import Persona, get_session
    from sqlalchemy.orm import aliased

    session = get_session()
    try:
        Supervisor = aliased(Persona)
        filas = (
            session.query(Supervisor.dni, Supervisor.nombre_completo)
            .join(Persona, Persona.supervisor_dni == Supervisor.dni)
            .distinct()
            .all()
        )
        return sorted(filas, key=lambda t: (t[1] or "").title())
    finally:
        session.close()


def admin_required(f):
    """Igual que @login_required, pero además exige rol admin -- separado de
    login_required (en vez de un solo decorator con parámetro) para que quede
    explícito en cada ruta cuál protección aplica."""
    @wraps(f)
    @login_required
    def wrapper(*args, **kwargs):
        if current_user.rol != "admin":
            flash("No tienes permiso para ver esta página.", "error")
            return redirect(url_for("dashboard"))
        return f(*args, **kwargs)
    return wrapper


@bp.route("/usuarios", methods=["GET", "POST"])
@admin_required
def usuarios():
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        rol = request.form.get("rol", "supervisor")
        # Davor, 2026-12-04 (hallazgo real: Edith Camacho, supervisora,
        # viendo 0 personas) -- esto ANTES le quitaba el cero a la
        # izquierda acá mismo ("09919446" -> "9919446"), asumiendo que
        # Persona.supervisor_dni nunca lo tenía (cierto solo mientras el
        # ETL de carga masiva lo truncaba -- ya corregido, ver
        # parseo_headcount.py/motor_clasificacion.py). Edith SÍ tiene un
        # cero real (su DNI es 09919446, coincide con lo que su equipo
        # trae en supervisor_dni), pero quedó guardada como "9919446" --
        # nunca volvía a calzar. Ahora se guarda TAL CUAL se tipeó, sin
        # tocar ceros -- scoping.py tolera ambas formas al comparar, así
        # que no hace falta adivinar acá cuál es la "correcta".
        dni_asociado = request.form.get("dni_asociado", "").strip() or None
        cliente_id_athena = request.form.get("cliente_id_athena", "").strip() or None
        supervisores_visibles = [d.strip() for d in request.form.getlist("supervisores_visibles") if d.strip()]

        if not email or not password:
            flash("Correo y contraseña son obligatorios.", "error")
        elif len(password) < 8:
            flash("La contraseña debe tener al menos 8 caracteres.", "error")
        elif Usuario.query.filter_by(email=email).first():
            flash(f"Ya existe un usuario con el correo {email}.", "error")
        elif cliente_id_athena and not cliente_id_athena.isdigit():
            flash("El cliente ID de Athena tiene que ser un número.", "error")
        else:
            nuevo = Usuario(
                email=email,
                password_hash=generate_password_hash(password),
                rol=rol,
                dni_asociado=dni_asociado,
                cliente_id_athena=int(cliente_id_athena) if cliente_id_athena else None,
            )
            db.session.add(nuevo)
            db.session.flush()  # nuevo.id ya disponible antes del commit, para las filas de abajo
            if rol in ("cliente", "coordinador"):
                for dni in supervisores_visibles:
                    db.session.add(UsuarioSupervisorVisible(usuario_id=nuevo.id, supervisor_dni=dni))
            db.session.commit()
            flash(f"Usuario {email} creado.", "ok")
        return redirect(url_for("admin.usuarios"))

    todos = Usuario.query.order_by(Usuario.created_at.desc()).all()
    supervisores_visibles_de = {
        usuario_id: {s.supervisor_dni for s in filas}
        for usuario_id, filas in _agrupar_por_usuario(UsuarioSupervisorVisible.query.all()).items()
    }
    return render_template(
        "admin_usuarios.html", usuario=current_user, usuarios=todos,
        paginas_top=PAGINAS_TOP, paginas_reportes=PAGINAS_REPORTES, permisos_de=paginas_de,
        supervisores_disponibles=_supervisores_disponibles(), supervisores_visibles_de=supervisores_visibles_de,
    )


def _agrupar_por_usuario(filas):
    agrupado = {}
    for f in filas:
        agrupado.setdefault(f.usuario_id, []).append(f)
    return agrupado


@bp.route("/usuarios/<int:usuario_id>/toggle", methods=["POST"])
@admin_required
def toggle_usuario(usuario_id):
    usuario = Usuario.query.get_or_404(usuario_id)
    if usuario.id == current_user.id:
        flash("No puedes desactivarte a ti mismo.", "error")
    else:
        usuario.activo = not usuario.activo
        db.session.commit()
        flash(f"Usuario {usuario.email} {'activado' if usuario.activo else 'desactivado'}.", "ok")
    return redirect(url_for("admin.usuarios"))


CANALES_ASIGNABLES = ["FARMACIA", "AUTOSERVICIO", "TRADICIONAL"]


@bp.route("/usuarios/<int:usuario_id>/acceso", methods=["POST"])
@admin_required
def set_acceso_usuario(usuario_id):
    """Un solo formulario para los 3 campos que controlan qué Personas ve
    cada usuario (Davor, 2026-08-28: "puedo seleccionar cada campo que
    quiero darle acceso... ahora lo veo muy general" -- antes solo se podía
    tocar Cliente ID desde acá, canal_asignado (ver scoping.py) y DNI
    asociado no tenían forma de editarse sin entrar a la base a mano)."""
    usuario = Usuario.query.get_or_404(usuario_id)

    cliente_id_athena = request.form.get("cliente_id_athena", "").strip()
    # Varios canales por usuario (Davor, 2026-11-05) -- se guardan separados
    # por coma, en el orden fijo de CANALES_ASIGNABLES. Ver
    # scoping.py::canales_asignados_de().
    canales = {c.strip().upper() for c in request.form.getlist("canal_asignado") if c.strip()}
    canales_invalidos = canales - set(CANALES_ASIGNABLES)
    canal_asignado = ",".join(c for c in CANALES_ASIGNABLES if c in canales) or None
    # Mismo motivo que en el alta (arriba) -- ya no se le quita el cero a la
    # izquierda acá, scoping.py tolera ambas formas.
    dni_asociado = request.form.get("dni_asociado", "").strip() or None

    if cliente_id_athena and not cliente_id_athena.isdigit():
        flash("El cliente ID de Athena tiene que ser un número.", "error")
    elif canales_invalidos:
        flash(f"Canal inválido -- tiene que ser uno de: {', '.join(CANALES_ASIGNABLES)}.", "error")
    else:
        usuario.cliente_id_athena = int(cliente_id_athena) if cliente_id_athena else None
        usuario.canal_asignado = canal_asignado
        usuario.dni_asociado = dni_asociado
        db.session.commit()
        flash(f"Acceso de {usuario.email} actualizado.", "ok")
    return redirect(url_for("admin.usuarios"))


@bp.route("/usuarios/<int:usuario_id>/supervisores-visibles", methods=["POST"])
@admin_required
def set_supervisores_visibles(usuario_id):
    """Qué supervisores puede ver un usuario rol="cliente" o "coordinador"
    -- ver scoping.py::condicion_scope() y models.py::UsuarioSupervisorVisible.
    Reemplaza la lista entera (borra y vuelve a crear), igual que
    guardar_permisos() con paginas_permitidas."""
    usuario = Usuario.query.get_or_404(usuario_id)
    if usuario.rol not in ("cliente", "coordinador"):
        flash("Solo aplica a usuarios con rol Cliente o Coordinador.", "error")
        return redirect(url_for("admin.usuarios"))

    # Mismo motivo que en set_acceso_usuario()/usuarios() de arriba -- ya no
    # se le quita el cero a la izquierda, scoping.py tolera ambas formas.
    dnis = [d.strip() for d in request.form.getlist("supervisores_visibles") if d.strip()]
    UsuarioSupervisorVisible.query.filter_by(usuario_id=usuario.id).delete()
    for dni in dnis:
        db.session.add(UsuarioSupervisorVisible(usuario_id=usuario.id, supervisor_dni=dni))
    db.session.commit()
    flash(f"Supervisores visibles de {usuario.email} actualizados ({len(dnis)}).", "ok")
    return redirect(url_for("admin.usuarios"))


@bp.route("/usuarios/<int:usuario_id>/permisos", methods=["POST"])
@admin_required
def guardar_permisos(usuario_id):
    """Qué pestañas/subpestañas ve este usuario (Davor, 2026-08-30: "yo
    como admin debo seleccionar que accesos doy") -- ver permisos.py.
    Guarda la selección explícita aunque venga vacía (== "sacale todo",
    distinto de nunca haber tocado esta pantalla, que sigue usando el
    default de su rol)."""
    usuario = Usuario.query.get_or_404(usuario_id)
    seleccion = [c for c in request.form.getlist("paginas") if c in TODAS_LAS_CLAVES]
    # tiene_acceso() exige "reportes" (el top-level) para CUALQUIER
    # subpágina "reportes_*" -- sin esto, tildar una subpágina puntual sin
    # acordarse de tildar también "Reportes" arriba la dejaba bloqueada en
    # silencio pese a aparecer marcada.
    if any(c.startswith("reportes_") for c in seleccion) and "reportes" not in seleccion:
        seleccion.append("reportes")
    usuario.paginas_permitidas = json.dumps(seleccion)
    db.session.commit()
    flash(f"Permisos de {usuario.email} actualizados.", "ok")
    return redirect(url_for("admin.usuarios"))
