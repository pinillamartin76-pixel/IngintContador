from flask import Flask, render_template, request, redirect, url_for, send_file, session, flash
from excel_utils import CATEGORIAS_BASE, crear_excel_usuario, actualizar_excel
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

app = Flask(__name__)
app.secret_key = os.urandom(24)

# Colores (para plantilla)
COLORS = {
    'PRIMARY_BLUE': '#1f3c88',
    'SECONDARY_RED': '#e63946',
    'WHITE': '#ffffff',
    'LIGHT_BG': '#f4f6ff'
}

# ================================
# HOME
# ================================
@app.route('/', methods=['GET'])
def home():
    if 'usuario' not in session:
        return redirect(url_for('login'))
    if 'categorias' not in session:
        session['categorias'] = CATEGORIAS_BASE.copy()

    conteos = session.get('conteos', {c: 0 for c in CATEGORIAS_BASE})
    return render_template('index.html',
                           categorias=session.get('categorias', CATEGORIAS_BASE),
                           conteos=conteos,
                           colors=COLORS,
                           usuario=session.get('usuario'),
                           ruta=session.get('ruta'))



# ================================
# LOGIN
# ================================
@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        usuario = request.form.get('usuario').strip()
        ruta = request.form.get('ruta').strip()

        if not usuario or not ruta:
            flash('Debe completar Usuario y Ruta', 'error')
            return redirect(url_for('login'))

        session['usuario'] = usuario
        session['ruta'] = ruta
        session['conteos'] = {c: 0 for c in CATEGORIAS_BASE}

        # Crear excel para usuario
        crear_excel_usuario(usuario)
        return redirect(url_for('home'))

    return render_template('login.html', colors=COLORS)


# ================================
# ACCIONES (SUMAR/RESTAR/GUARDAR)
# ================================
@app.route('/accion', methods=['POST'])
def accion():
    if 'usuario' not in session:
        return redirect(url_for('login'))

    conteos = session.get('conteos', {c:0 for c in CATEGORIAS_BASE})
    data = request.form

    for key, value in data.items():
        if key == 'guardar':
            usuario = session['usuario']
            ruta = session['ruta']

            # GUARDAR EN EXCEL
            for c, n in conteos.items():
                if n > 0:
                    actualizar_excel(usuario, ruta, c, n)

            session['conteos'] = {c:0 for c in CATEGORIAS_BASE}
            flash('Datos guardados correctamente', 'success')
            return redirect(url_for('home'))

        if key.startswith('sumar_'):
            cat = key.replace('sumar_', '')
            conteos[cat] = conteos.get(cat,0) + 1

        if key.startswith('restar_'):
            cat = key.replace('restar_', '')
            if conteos.get(cat,0) > 0:
                conteos[cat] -= 1

    session['conteos'] = conteos
    return redirect(url_for('home'))

# ================================
# AGREGAR NUEVA CATEGORÍA
# ================================
@app.route('/agregar_categoria', methods=['POST'])
def agregar_categoria():
    if 'usuario' not in session:
        return redirect(url_for('login'))

    nueva = request.form.get('nueva_categoria', '').strip()

    if not nueva:
        flash("Debe ingresar un nombre de categoría", "error")
        return redirect(url_for('home'))

    # Obtener categorías actuales (base + nuevas)
    categorias = session.get('categorias', CATEGORIAS_BASE.copy())

    # Verificar duplicados
    if nueva in categorias:
        flash("Esa categoría ya existe", "error")
        return redirect(url_for('home'))

    # Agregar nueva categoría a la sesión
    categorias.append(nueva)
    session['categorias'] = categorias

    # Inicializar contador de la nueva categoría
    conteos = session.get('conteos', {})
    conteos[nueva] = 0
    session['conteos'] = conteos

    flash(f"Categoría '{nueva}' agregada correctamente.", "success")
    return redirect(url_for('home'))


# ================================
# DESCARGAR
# ================================
@app.route('/descargar')
def descargar():
    if 'usuario' not in session:
        return redirect(url_for('login'))

    archivo = crear_excel_usuario(session['usuario'])
    return send_file(archivo, as_attachment=True)


# ================================
# LOGOUT — ENVÍA AUTOMÁTICAMENTE EL EXCEL
# ================================
@app.route('/logout')
def logout():
    if 'usuario' not in session:
        return redirect(url_for('login'))

    usuario = session['usuario']
    archivo = crear_excel_usuario(usuario)

    # ======= ENVÍO AUTOMÁTICO =======
    remitente = "pinillamartin76@gmail.com"
    clave = "uuli gnbs cecy tdod"   # contraseña app Gmail
    destinatario = "pinillamartin76@gmail.com"

    asunto = "Backup Registro de Vehículos"
    cuerpo = f"Adjunto el Excel del usuario: {usuario}."

    try:
        msg = MIMEMultipart()
        msg["From"] = remitente
        msg["To"] = destinatario
        msg["Subject"] = asunto
        msg.attach(MIMEText(cuerpo, "plain"))

        # adjuntar archivo
        with open(archivo, "rb") as f:
            parte = MIMEBase("application", "octet-stream")
            parte.set_payload(f.read())
            encoders.encode_base64(parte)
            parte.add_header("Content-Disposition", f"attachment; filename={os.path.basename(archivo)}")
            msg.attach(parte)

        servidor = smtplib.SMTP("smtp.gmail.com", 587)
        servidor.starttls()
        servidor.login(remitente, clave)
        servidor.send_message(msg)
        servidor.quit()

        flash("Excel enviado al correo correctamente.", "success")

    except Exception as e:
        flash(f"No se pudo enviar el correo: {e}", "error")

    # limpiar sesión
    session.clear()
    return redirect(url_for('login'))


# ================================
# RUN
# ================================
if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)

