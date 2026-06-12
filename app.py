# -*- coding: utf-8 -*-
"""
Plataforma pastoral — Iglesia Bautista Bethel Echegaray
Gestión de personas, asistencia, importación de Excel, reportes y usuarios.
"""
import io
import os
from datetime import date, datetime, timedelta

from flask import (Flask, render_template, request, redirect, url_for,
                   flash, send_file, abort)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (LoginManager, UserMixin, login_user, logout_user,
                         login_required, current_user)
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ────────────────────────── Configuración ──────────────────────────
app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "cambia-esta-clave-en-produccion")

_db_url = os.environ.get("DATABASE_URL", "sqlite:///bethel.db")
if _db_url.startswith("postgres://"):  # compatibilidad con Render
    _db_url = _db_url.replace("postgres://", "postgresql://", 1)
app.config["SQLALCHEMY_DATABASE_URI"] = _db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 10 MB máx. por archivo

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Inicia sesión para continuar."

ESTADOS = ["Miembro", "Asistente", "Visitante"]
TIPOS_SERVICIO = ["Culto dominical", "Estudio bíblico", "Reunión de oración",
                  "Célula", "Evento especial"]

# ────────────────────────── Modelos ──────────────────────────
class Usuario(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(120), nullable=False)
    usuario = db.Column(db.String(60), unique=True, nullable=False)
    password_hash = db.Column(db.String(256), nullable=False)
    rol = db.Column(db.String(20), default="lider")  # admin | lider

    def set_password(self, p):
        self.password_hash = generate_password_hash(p)

    def check_password(self, p):
        return check_password_hash(self.password_hash, p)

    @property
    def es_admin(self):
        return self.rol == "admin"


class Persona(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nombre = db.Column(db.String(150), nullable=False)
    telefono = db.Column(db.String(30))
    email = db.Column(db.String(120))
    estado = db.Column(db.String(20), default="Miembro")
    ministerio = db.Column(db.String(80))
    fecha_nacimiento = db.Column(db.Date)
    fecha_registro = db.Column(db.Date, default=date.today)
    notas = db.Column(db.Text)
    asistencias = db.relationship("Asistencia", backref="persona",
                                  cascade="all, delete-orphan")


class Servicio(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    fecha = db.Column(db.Date, nullable=False, default=date.today)
    tipo = db.Column(db.String(60), default="Culto dominical")
    notas = db.Column(db.String(200))
    asistencias = db.relationship("Asistencia", backref="servicio",
                                  cascade="all, delete-orphan")

    @property
    def total(self):
        return len(self.asistencias)


class Asistencia(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    servicio_id = db.Column(db.Integer, db.ForeignKey("servicio.id"), nullable=False)
    persona_id = db.Column(db.Integer, db.ForeignKey("persona.id"), nullable=False)
    __table_args__ = (db.UniqueConstraint("servicio_id", "persona_id"),)


@login_manager.user_loader
def cargar_usuario(uid):
    return db.session.get(Usuario, int(uid))


def init_db():
    """Crea tablas y el usuario administrador inicial si no existe."""
    db.create_all()
    if not Usuario.query.first():
        admin = Usuario(nombre="Administrador", usuario="admin", rol="admin")
        admin.set_password(os.environ.get("ADMIN_PASSWORD", "bethel2026"))
        db.session.add(admin)
        db.session.commit()


with app.app_context():
    init_db()

# ────────────────────────── Utilidades ──────────────────────────
def _parse_fecha(valor):
    """Acepta date, datetime o texto DD/MM/AAAA · AAAA-MM-DD."""
    if valor is None or valor == "":
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(texto, fmt).date()
        except ValueError:
            continue
    return None


def _norm(texto):
    t = str(texto or "").strip().lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"), ("ñ", "n")):
        t = t.replace(a, b)
    return t


def _hoja_estilizada(ws, encabezados):
    azul = PatternFill("solid", fgColor="21386B")
    for col, titulo in enumerate(encabezados, 1):
        c = ws.cell(row=1, column=col, value=titulo)
        c.font = Font(color="FFFFFF", bold=True, size=11)
        c.fill = azul
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[c.column_letter].width = max(16, len(titulo) + 4)
    ws.freeze_panes = "A2"


def _enviar_xlsx(wb, nombre):
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=nombre,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def solo_admin():
    if not current_user.es_admin:
        abort(403)

# ────────────────────────── Autenticación ──────────────────────────
@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        u = Usuario.query.filter_by(usuario=request.form.get("usuario", "").strip()).first()
        if u and u.check_password(request.form.get("password", "")):
            login_user(u)
            return redirect(url_for("dashboard"))
        flash("Usuario o contraseña incorrectos.", "error")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))


@app.route("/cambiar-password", methods=["GET", "POST"])
@login_required
def cambiar_password():
    if request.method == "POST":
        actual = request.form.get("actual", "")
        nueva = request.form.get("nueva", "")
        if not current_user.check_password(actual):
            flash("La contraseña actual no es correcta.", "error")
        elif len(nueva) < 8:
            flash("La nueva contraseña debe tener al menos 8 caracteres.", "error")
        else:
            current_user.set_password(nueva)
            db.session.commit()
            flash("Contraseña actualizada.", "ok")
            return redirect(url_for("dashboard"))
    return render_template("cambiar_password.html")

# ────────────────────────── Panel principal ──────────────────────────
@app.route("/")
@login_required
def dashboard():
    hoy = date.today()
    hace30 = hoy - timedelta(days=30)
    total_miembros = Persona.query.filter(Persona.estado != "Visitante").count()
    visitantes_recientes = (Persona.query.filter_by(estado="Visitante")
                            .filter(Persona.fecha_registro >= hace30)
                            .order_by(Persona.fecha_registro.desc()).all())
    ultimos_servicios = (Servicio.query.order_by(Servicio.fecha.desc())
                         .limit(8).all())[::-1]
    max_asistencia = max([s.total for s in ultimos_servicios], default=0)
    cumple_mes = [p for p in Persona.query.filter(Persona.fecha_nacimiento.isnot(None)).all()
                  if p.fecha_nacimiento.month == hoy.month]
    cumple_mes.sort(key=lambda p: p.fecha_nacimiento.day)
    return render_template("dashboard.html", total_miembros=total_miembros,
                           visitantes=visitantes_recientes,
                           servicios=ultimos_servicios,
                           max_asistencia=max_asistencia,
                           cumple_mes=cumple_mes, hoy=hoy)

# ────────────────────────── Personas ──────────────────────────
@app.route("/personas")
@login_required
def personas():
    q = request.args.get("q", "").strip()
    estado = request.args.get("estado", "")
    consulta = Persona.query
    if q:
        consulta = consulta.filter(Persona.nombre.ilike(f"%{q}%"))
    if estado in ESTADOS:
        consulta = consulta.filter_by(estado=estado)
    lista = consulta.order_by(Persona.nombre).all()
    return render_template("personas.html", personas=lista, q=q,
                           estado=estado, estados=ESTADOS)


@app.route("/personas/nueva", methods=["GET", "POST"])
@app.route("/personas/<int:pid>/editar", methods=["GET", "POST"])
@login_required
def persona_form(pid=None):
    p = db.session.get(Persona, pid) if pid else None
    if pid and not p:
        abort(404)
    if request.method == "POST":
        nombre = request.form.get("nombre", "").strip()
        if not nombre:
            flash("El nombre es obligatorio.", "error")
        else:
            if not p:
                p = Persona()
                db.session.add(p)
            p.nombre = nombre
            p.telefono = request.form.get("telefono", "").strip()
            p.email = request.form.get("email", "").strip()
            p.estado = request.form.get("estado", "Miembro")
            p.ministerio = request.form.get("ministerio", "").strip()
            p.fecha_nacimiento = _parse_fecha(request.form.get("fecha_nacimiento"))
            p.notas = request.form.get("notas", "").strip()
            db.session.commit()
            flash("Guardado.", "ok")
            return redirect(url_for("personas"))
    return render_template("persona_form.html", p=p, estados=ESTADOS)


@app.route("/personas/<int:pid>/eliminar", methods=["POST"])
@login_required
def persona_eliminar(pid):
    p = db.session.get(Persona, pid) or abort(404)
    db.session.delete(p)
    db.session.commit()
    flash("Persona eliminada.", "ok")
    return redirect(url_for("personas"))

# ────────────────────────── Importar Excel ──────────────────────────
COLUMNAS_PLANTILLA = ["Nombre", "Teléfono", "Email", "Estado",
                      "Ministerio", "Fecha de nacimiento (DD/MM/AAAA)", "Notas"]


@app.route("/importar", methods=["GET", "POST"])
@login_required
def importar():
    resultado = None
    if request.method == "POST":
        archivo = request.files.get("archivo")
        if not archivo or not archivo.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("Sube un archivo de Excel (.xlsx).", "error")
            return redirect(url_for("importar"))
        try:
            wb = load_workbook(archivo, data_only=True)
            ws = wb.active
        except Exception:
            flash("No pude leer el archivo. Verifica que sea un Excel válido.", "error")
            return redirect(url_for("importar"))

        filas = list(ws.iter_rows(values_only=True))
        if not filas:
            flash("El archivo está vacío.", "error")
            return redirect(url_for("importar"))

        encabezados = [_norm(c) for c in filas[0]]

        def col(*nombres):
            for n in nombres:
                if n in encabezados:
                    return encabezados.index(n)
            return None

        i_nombre = col("nombre", "nombre completo")
        if i_nombre is None:
            flash('El archivo necesita una columna llamada "Nombre". '
                  "Descarga la plantilla para ver el formato.", "error")
            return redirect(url_for("importar"))
        i_tel = col("telefono", "tel", "celular", "whatsapp")
        i_mail = col("email", "correo", "correo electronico")
        i_estado = col("estado", "tipo")
        i_min = col("ministerio", "grupo")
        i_nac = col("fecha de nacimiento (dd/mm/aaaa)", "fecha de nacimiento",
                    "nacimiento", "cumpleanos")
        i_notas = col("notas", "observaciones")

        creados, actualizados, errores = 0, 0, []
        for n_fila, fila in enumerate(filas[1:], start=2):
            nombre = str(fila[i_nombre] or "").strip() if i_nombre < len(fila) else ""
            if not nombre:
                continue

            def val(i):
                return str(fila[i]).strip() if i is not None and i < len(fila) and fila[i] is not None else ""

            telefono = val(i_tel)
            # Buscar existente: primero por teléfono, luego por nombre
            p = None
            if telefono:
                p = Persona.query.filter_by(telefono=telefono).first()
            if not p:
                p = Persona.query.filter(db.func.lower(Persona.nombre) == nombre.lower()).first()

            es_nuevo = p is None
            if es_nuevo:
                p = Persona(nombre=nombre)
                db.session.add(p)
            else:
                p.nombre = nombre

            if telefono:
                p.telefono = telefono
            if val(i_mail):
                p.email = val(i_mail)
            estado = val(i_estado).capitalize()
            if estado in ESTADOS:
                p.estado = estado
            elif estado:
                errores.append(f'Fila {n_fila}: estado "{estado}" no válido '
                               f"(usa Miembro, Asistente o Visitante); se dejó el anterior.")
            if val(i_min):
                p.ministerio = val(i_min)
            if i_nac is not None and i_nac < len(fila) and fila[i_nac] not in (None, ""):
                f = _parse_fecha(fila[i_nac])
                if f:
                    p.fecha_nacimiento = f
                else:
                    errores.append(f"Fila {n_fila}: fecha de nacimiento no válida (usa DD/MM/AAAA).")
            if val(i_notas):
                p.notas = val(i_notas)

            creados += es_nuevo
            actualizados += not es_nuevo

        db.session.commit()
        resultado = {"creados": creados, "actualizados": actualizados, "errores": errores}
    return render_template("importar.html", resultado=resultado)


@app.route("/importar/plantilla")
@login_required
def plantilla():
    wb = Workbook()
    ws = wb.active
    ws.title = "Personas"
    _hoja_estilizada(ws, COLUMNAS_PLANTILLA)
    ws.append(["Juan Pérez García", "5512345678", "juan@correo.com",
               "Miembro", "Varones", "15/03/1985", "Ejemplo — borra esta fila"])
    return _enviar_xlsx(wb, "plantilla_personas_bethel.xlsx")

# ────────────────────────── Asistencia ──────────────────────────
@app.route("/asistencia", methods=["GET", "POST"])
@login_required
def asistencia():
    if request.method == "POST":
        s = Servicio(fecha=_parse_fecha(request.form.get("fecha")) or date.today(),
                     tipo=request.form.get("tipo", "Culto dominical"),
                     notas=request.form.get("notas", "").strip())
        db.session.add(s)
        db.session.commit()
        return redirect(url_for("asistencia_tomar", sid=s.id))
    servicios = Servicio.query.order_by(Servicio.fecha.desc()).limit(30).all()
    return render_template("asistencia.html", servicios=servicios,
                           tipos=TIPOS_SERVICIO, hoy=date.today())


@app.route("/asistencia/<int:sid>", methods=["GET", "POST"])
@login_required
def asistencia_tomar(sid):
    s = db.session.get(Servicio, sid) or abort(404)
    if request.method == "POST":
        ids = set(map(int, request.form.getlist("presente")))
        Asistencia.query.filter_by(servicio_id=s.id).delete()
        for pid in ids:
            db.session.add(Asistencia(servicio_id=s.id, persona_id=pid))
        db.session.commit()
        flash(f"Asistencia guardada: {len(ids)} presentes.", "ok")
        return redirect(url_for("asistencia"))
    todas = Persona.query.order_by(Persona.nombre).all()
    presentes = {a.persona_id for a in s.asistencias}
    return render_template("asistencia_tomar.html", s=s, personas=todas,
                           presentes=presentes)


@app.route("/asistencia/<int:sid>/eliminar", methods=["POST"])
@login_required
def asistencia_eliminar(sid):
    s = db.session.get(Servicio, sid) or abort(404)
    db.session.delete(s)
    db.session.commit()
    flash("Servicio eliminado.", "ok")
    return redirect(url_for("asistencia"))

# ────────────────────────── Reportes ──────────────────────────
@app.route("/reportes")
@login_required
def reportes():
    return render_template("reportes.html", hoy=date.today())


@app.route("/reportes/personas.xlsx")
@login_required
def reporte_personas():
    wb = Workbook()
    ws = wb.active
    ws.title = "Personas"
    _hoja_estilizada(ws, ["Nombre", "Teléfono", "Email", "Estado", "Ministerio",
                          "Fecha de nacimiento", "Fecha de registro", "Notas"])
    for p in Persona.query.order_by(Persona.nombre).all():
        ws.append([p.nombre, p.telefono, p.email, p.estado, p.ministerio,
                   p.fecha_nacimiento.strftime("%d/%m/%Y") if p.fecha_nacimiento else "",
                   p.fecha_registro.strftime("%d/%m/%Y") if p.fecha_registro else "",
                   p.notas])
    return _enviar_xlsx(wb, f"personas_bethel_{date.today():%Y%m%d}.xlsx")


@app.route("/reportes/visitantes.xlsx")
@login_required
def reporte_visitantes():
    wb = Workbook()
    ws = wb.active
    ws.title = "Visitantes"
    _hoja_estilizada(ws, ["Nombre", "Teléfono", "Email", "Llegó el", "Notas"])
    visitantes = (Persona.query.filter_by(estado="Visitante")
                  .order_by(Persona.fecha_registro.desc()).all())
    for p in visitantes:
        ws.append([p.nombre, p.telefono, p.email,
                   p.fecha_registro.strftime("%d/%m/%Y") if p.fecha_registro else "",
                   p.notas])
    return _enviar_xlsx(wb, f"visitantes_bethel_{date.today():%Y%m%d}.xlsx")


@app.route("/reportes/asistencia.xlsx")
@login_required
def reporte_asistencia():
    desde = _parse_fecha(request.args.get("desde")) or (date.today() - timedelta(days=90))
    hasta = _parse_fecha(request.args.get("hasta")) or date.today()
    servicios = (Servicio.query.filter(Servicio.fecha >= desde, Servicio.fecha <= hasta)
                 .order_by(Servicio.fecha).all())
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    _hoja_estilizada(ws, ["Fecha", "Servicio", "Asistentes", "Notas"])
    for s in servicios:
        ws.append([s.fecha.strftime("%d/%m/%Y"), s.tipo, s.total, s.notas])
    if servicios:
        ws.append([])
        ws.append(["", "Promedio", round(sum(s.total for s in servicios) / len(servicios), 1)])
        ws.cell(row=ws.max_row, column=2).font = Font(bold=True)

    ws2 = wb.create_sheet("Detalle")
    _hoja_estilizada(ws2, ["Fecha", "Servicio", "Nombre", "Estado"])
    for s in servicios:
        for a in sorted(s.asistencias, key=lambda x: x.persona.nombre):
            ws2.append([s.fecha.strftime("%d/%m/%Y"), s.tipo,
                        a.persona.nombre, a.persona.estado])
    return _enviar_xlsx(wb, f"asistencia_bethel_{desde:%Y%m%d}_{hasta:%Y%m%d}.xlsx")


@app.route("/reportes/resumen.pdf")
@login_required
def reporte_resumen_pdf():
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import mm
    from reportlab.lib.colors import HexColor
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                    Table, TableStyle)
    from reportlab.lib.styles import ParagraphStyle

    mes_txt = request.args.get("mes") or date.today().strftime("%Y-%m")
    try:
        anio, mes = map(int, mes_txt.split("-"))
        inicio = date(anio, mes, 1)
    except Exception:
        inicio = date.today().replace(day=1)
        anio, mes = inicio.year, inicio.month
    fin = (inicio.replace(year=anio + 1, month=1) if mes == 12
           else inicio.replace(month=mes + 1)) - timedelta(days=1)

    MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
             "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    AZUL = HexColor("#21386B")
    CIELO = HexColor("#7EAFE0")
    GRIS = HexColor("#5A6472")

    servicios = (Servicio.query.filter(Servicio.fecha >= inicio, Servicio.fecha <= fin)
                 .order_by(Servicio.fecha).all())
    visitantes = (Persona.query.filter_by(estado="Visitante")
                  .filter(Persona.fecha_registro >= inicio, Persona.fecha_registro <= fin)
                  .order_by(Persona.fecha_registro).all())
    cumple = sorted([p for p in Persona.query.filter(Persona.fecha_nacimiento.isnot(None)).all()
                     if p.fecha_nacimiento.month == mes],
                    key=lambda p: p.fecha_nacimiento.day)

    st_t = ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=18,
                          textColor=AZUL, spaceAfter=2)
    st_s = ParagraphStyle("s", fontName="Helvetica", fontSize=10,
                          textColor=GRIS, spaceAfter=12)
    st_h = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=12,
                          textColor=AZUL, spaceBefore=14, spaceAfter=5)
    st_c = ParagraphStyle("c", fontName="Helvetica", fontSize=9.5, leading=13)

    buf = io.BytesIO()
    docpdf = SimpleDocTemplate(buf, pagesize=letter, leftMargin=18 * mm,
                               rightMargin=18 * mm, topMargin=16 * mm, bottomMargin=16 * mm)
    flujo = [Paragraph("Iglesia Bautista Bethel Echegaray", st_t),
             Paragraph(f"Resumen pastoral — {MESES[mes - 1].capitalize()} {anio}", st_s)]

    flujo.append(Paragraph("Asistencia", st_h))
    if servicios:
        datos = [["Fecha", "Servicio", "Asistentes"]]
        datos += [[s.fecha.strftime("%d/%m/%Y"), s.tipo, str(s.total)] for s in servicios]
        promedio = round(sum(s.total for s in servicios) / len(servicios), 1)
        datos.append(["", "Promedio del mes", str(promedio)])
        t = Table(datos, colWidths=[32 * mm, 90 * mm, 28 * mm])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), AZUL),
            ("TEXTCOLOR", (0, 0), (-1, 0), HexColor("#FFFFFF")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("GRID", (0, 0), (-1, -1), 0.4, HexColor("#C9D6E8")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [HexColor("#FFFFFF"), HexColor("#EFF5FC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        flujo.append(t)
    else:
        flujo.append(Paragraph("Sin servicios registrados en el mes.", st_c))

    flujo.append(Paragraph(f"Visitantes nuevos ({len(visitantes)})", st_h))
    if visitantes:
        for v in visitantes:
            tel = f" · {v.telefono}" if v.telefono else ""
            flujo.append(Paragraph(
                f"• <b>{v.nombre}</b>{tel} — llegó el {v.fecha_registro.strftime('%d/%m/%Y')}", st_c))
    else:
        flujo.append(Paragraph("Sin visitantes nuevos registrados.", st_c))

    flujo.append(Paragraph("Cumpleaños del mes", st_h))
    if cumple:
        for p in cumple:
            flujo.append(Paragraph(f"• Día {p.fecha_nacimiento.day} — {p.nombre}", st_c))
    else:
        flujo.append(Paragraph("Sin cumpleaños registrados este mes.", st_c))

    flujo.append(Spacer(1, 18))
    flujo.append(Paragraph(
        f"Generado el {date.today().strftime('%d/%m/%Y')} · Plataforma pastoral Bethel",
        ParagraphStyle("p", fontName="Helvetica-Oblique", fontSize=8, textColor=CIELO)))
    docpdf.build(flujo)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"resumen_bethel_{anio}{mes:02d}.pdf",
                     mimetype="application/pdf")

# ────────────────────────── Usuarios (solo admin) ──────────────────────────
@app.route("/usuarios", methods=["GET", "POST"])
@login_required
def usuarios():
    solo_admin()
    if request.method == "POST":
        usuario = request.form.get("usuario", "").strip().lower()
        nombre = request.form.get("nombre", "").strip()
        password = request.form.get("password", "")
        rol = request.form.get("rol", "lider")
        if not usuario or not nombre or len(password) < 8:
            flash("Completa todos los campos. La contraseña necesita 8+ caracteres.", "error")
        elif Usuario.query.filter_by(usuario=usuario).first():
            flash("Ese nombre de usuario ya existe.", "error")
        else:
            u = Usuario(usuario=usuario, nombre=nombre,
                        rol=rol if rol in ("admin", "lider") else "lider")
            u.set_password(password)
            db.session.add(u)
            db.session.commit()
            flash(f"Usuario {usuario} creado.", "ok")
        return redirect(url_for("usuarios"))
    lista = Usuario.query.order_by(Usuario.nombre).all()
    return render_template("usuarios.html", usuarios=lista)


@app.route("/usuarios/<int:uid>/eliminar", methods=["POST"])
@login_required
def usuario_eliminar(uid):
    solo_admin()
    u = db.session.get(Usuario, uid) or abort(404)
    if u.id == current_user.id:
        flash("No puedes eliminar tu propia cuenta.", "error")
    else:
        db.session.delete(u)
        db.session.commit()
        flash("Usuario eliminado.", "ok")
    return redirect(url_for("usuarios"))


@app.route("/usuarios/<int:uid>/reset", methods=["POST"])
@login_required
def usuario_reset(uid):
    solo_admin()
    u = db.session.get(Usuario, uid) or abort(404)
    nueva = request.form.get("password", "")
    if len(nueva) < 8:
        flash("La contraseña necesita 8+ caracteres.", "error")
    else:
        u.set_password(nueva)
        db.session.commit()
        flash(f"Contraseña de {u.usuario} actualizada.", "ok")
    return redirect(url_for("usuarios"))


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
