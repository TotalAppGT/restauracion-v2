from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse
from app.database import engine, Base, SessionLocal
from app.routers import reportes, hermanos, seguimientos, auth, telegram, dispatch
from app.models import Usuario
import bcrypt
import os
# Crear tablas en BD
Base.metadata.create_all(bind=engine)

import os
def _get_system_url():
    return os.getenv("SISTEMA_URL", "https://redilrestauracion.totalappgt.com").rstrip("/")

# Migración: agregar columnas nuevas si no existen
try:
    from sqlalchemy import inspect, text
    inspector = inspect(engine)
    cols_u = [c["name"] for c in inspector.get_columns("usuarios")]
    cols_r = [c["name"] for c in inspector.get_columns("reportes")]
    cols_g = [c["name"] for c in inspector.get_columns("gastos")]
    cols_gen = [c["name"] for c in inspector.get_columns("generadores_reporte")]
    cols_h = [c["name"] for c in inspector.get_columns("hermanos")]
    with engine.connect() as conn:
        if "estado_grupo" not in cols_h:
            conn.execute(text("ALTER TABLE hermanos ADD COLUMN estado_grupo VARCHAR(20) DEFAULT 'Activo'"))
        if "cubierto_por" not in cols_h:
            conn.execute(text("ALTER TABLE hermanos ADD COLUMN cubierto_por VARCHAR(200) DEFAULT ''"))
        if "observaciones_grupo" not in cols_h:
            conn.execute(text("ALTER TABLE hermanos ADD COLUMN observaciones_grupo TEXT DEFAULT ''"))
        if "menu_permitido" not in cols_u:
            conn.execute(text("ALTER TABLE usuarios ADD COLUMN menu_permitido TEXT"))
        if "puede_ver_bitacora" not in cols_u:
            conn.execute(text("ALTER TABLE usuarios ADD COLUMN puede_ver_bitacora BOOLEAN DEFAULT TRUE"))
        if "puede_editar" not in cols_u:
            conn.execute(text("ALTER TABLE usuarios ADD COLUMN puede_editar BOOLEAN DEFAULT TRUE"))
        for col in ["hora_inicio","hora_final","ofrenda_iglesia","ofrenda_bus","martes","jueves","domingo","otros","total_cultos","reporte_origen","sup_sector","sup_area","pastor_zona","anfitrion","seguimientos_count"]:
            if col not in cols_r:
                t = "INTEGER DEFAULT 0" if col in ("martes","jueves","domingo","otros","total_cultos","seguimientos_count") else "NUMERIC(12,2) DEFAULT 0" if col in ("ofrenda_iglesia","ofrenda_bus") else "VARCHAR(200) DEFAULT ''"
                conn.execute(text(f"ALTER TABLE reportes ADD COLUMN {col} {t}"))
        if "direccion" not in cols_r:
            conn.execute(text("ALTER TABLE reportes ADD COLUMN direccion TEXT DEFAULT ''"))
        if "evento" not in cols_g:
            conn.execute(text("ALTER TABLE gastos ADD COLUMN evento VARCHAR(200) DEFAULT ''"))
        if "pdf_data" not in cols_gen:
            conn.execute(text("ALTER TABLE generadores_reporte ADD COLUMN pdf_data TEXT"))
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS bautizos (
                id SERIAL PRIMARY KEY,
                fecha DATE,
                nombre VARCHAR(200),
                edad INTEGER DEFAULT 0,
                telefono VARCHAR(50),
                direccion TEXT,
                pastor_oficiante VARCHAR(200),
                lugar VARCHAR(200),
                observaciones TEXT,
                activo BOOLEAN DEFAULT TRUE,
                timestamp TIMESTAMP DEFAULT NOW()
            )
        """))
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS notificaciones (
                id SERIAL PRIMARY KEY,
                titulo VARCHAR(200) DEFAULT '',
                mensaje TEXT NOT NULL,
                tipo VARCHAR(30) DEFAULT 'general',
                evento VARCHAR(200) DEFAULT '',
                lugar VARCHAR(200) DEFAULT '',
                hora_evento VARCHAR(10) DEFAULT '',
                info_extra VARCHAR(300) DEFAULT '',
                cita_biblica VARCHAR(300) DEFAULT '',
                fecha_evento VARCHAR(20) DEFAULT '',
                frecuencia VARCHAR(20) DEFAULT 'una_vez',
                dia_semana INTEGER,
                dia_mes INTEGER,
                hora_envio VARCHAR(10) DEFAULT '08:00',
                activo BOOLEAN DEFAULT TRUE,
                destinatarios TEXT DEFAULT '[]',
                ultimo_envio TIMESTAMP,
                proximo_envio TIMESTAMP,
                creado_por VARCHAR(200) DEFAULT '',
                timestamp TIMESTAMP DEFAULT NOW()
            )
        """))
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS notificaciones_log (
                id SERIAL PRIMARY KEY,
                notificacion_id INTEGER,
                titulo VARCHAR(200) DEFAULT '',
                destino VARCHAR(50),
                wamid VARCHAR(200),
                estado VARCHAR(50),
                error_msg VARCHAR(300) DEFAULT '',
                fecha TIMESTAMP DEFAULT NOW()
            )
        """))
        # Migrar columnas nuevas de notificaciones
        try:
            cols_notif = [c["name"] for c in inspector.get_columns("notificaciones")]
            for col, defn in [("tipo","VARCHAR(30) DEFAULT 'general'"),
                              ("evento","VARCHAR(200) DEFAULT ''"),
                              ("lugar","VARCHAR(200) DEFAULT ''"),
                              ("hora_evento","VARCHAR(10) DEFAULT ''"),
                              ("info_extra","VARCHAR(300) DEFAULT ''"),
                              ("cita_biblica","VARCHAR(300) DEFAULT ''"),
                              ("fecha_evento","VARCHAR(20) DEFAULT ''")]:
                if col not in cols_notif:
                    conn.execute(text(f"ALTER TABLE notificaciones ADD COLUMN {col} {defn}"))
            cols_log = [c["name"] for c in inspector.get_columns("notificaciones_log")]
            if "canal" not in cols_log:
                conn.execute(text("ALTER TABLE notificaciones_log ADD COLUMN canal VARCHAR(20) DEFAULT 'whatsapp'"))
            conn.commit()
        except Exception:
            pass
        # Asegurar tabla bitacora
        try:
            conn.execute(text("""
                CREATE TABLE IF NOT EXISTS bitacora (
                    id SERIAL PRIMARY KEY,
                    fecha TIMESTAMP DEFAULT NOW(),
                    usuario VARCHAR(200),
                    email VARCHAR(200),
                    rol VARCHAR(50),
                    accion VARCHAR(200),
                    detalle TEXT
                )
            """))
            conn.commit()
        except Exception:
            pass
        # Asegurar tabla pastores_distrito
        try:
            conn.execute(text("""
                CREATE TABLE IF NOT EXISTS pastores_distrito (
                    id SERIAL PRIMARY KEY,
                    codigo_pastor_distrito VARCHAR(50) UNIQUE,
                    nombre_pastor_distrito VARCHAR(200),
                    distrito VARCHAR(10),
                    telefono VARCHAR(50),
                    email VARCHAR(200),
                    direccion TEXT,
                    activo BOOLEAN DEFAULT TRUE
                )
            """))
            conn.commit()
        except Exception:
            pass
        conn.commit()
except Exception as e:
    print(f"⚠️ Migración: {e}")

# Seed: crear admin por defecto
try:
    db = SessionLocal()
    admin = db.query(Usuario).filter(Usuario.email == "totalappgt@gmail.com").first()
    if not admin:
        admin = Usuario(
            nombre="TotalAppGT",
            email="totalappgt@gmail.com",
            password=bcrypt.hashpw("admintotal".encode(), bcrypt.gensalt()).decode(),
            rol="propietario",
            activo=True,
            menu_permitido=None,
            puede_ver_bitacora=True
        )
        db.add(admin)
        db.commit()
        print("✅ Admin creado: totalappgt@gmail.com")
    db.close()
except Exception as e:
    print(f"⚠️ Seed admin: {e}")

# Migración: agregar módulos nuevos al menú guardado de usuarios existentes
# (para que módulos como "Informe Detallado" aparezcan marcados y visibles sin re-editar usuarios)
try:
    import json as _json
    from app.routers.dispatch import AUTO_MODULOS_NUEVOS, ROL_DEFAULT_MENU, DB_TO_GAS_ROLE
    db = SessionLocal()
    cambios = 0
    for u in db.query(Usuario).all():
        if not u.menu_permitido or u.rol == "propietario":
            continue
        try:
            menu = _json.loads(u.menu_permitido) if isinstance(u.menu_permitido, str) else u.menu_permitido
        except Exception:
            menu = None
        if not isinstance(menu, list):
            continue
        rol_lower = str(u.rol or "").lower().strip()
        gas_role = DB_TO_GAS_ROLE.get(rol_lower, "Solo Lectura")
        rol_default = ROL_DEFAULT_MENU.get(gas_role, ROL_DEFAULT_MENU["Solo Lectura"])
        modificado = False
        for m in AUTO_MODULOS_NUEVOS:
            if m in rol_default and m not in menu:
                menu.append(m)
                modificado = True
        if modificado:
            u.menu_permitido = _json.dumps(menu)
            cambios += 1
    if cambios:
        db.commit()
        print(f"✅ Módulos nuevos agregados a {cambios} usuario(s) existente(s)")
    db.close()
except Exception as e:
    print(f"⚠️ Migración módulos nuevos: {e}")

app = FastAPI(title="REDIL API", version="7.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(auth.router, prefix="/api/auth", tags=["Auth"])
app.include_router(hermanos.router, prefix="/api/hermanos", tags=["Hermanos"])
app.include_router(reportes.router, prefix="/api/reportes", tags=["Reportes"])
app.include_router(seguimientos.router, prefix="/api/seguimientos", tags=["Seguimientos"])
app.include_router(telegram.router, prefix="/api/telegram", tags=["Telegram"])
app.include_router(dispatch.router, prefix="/api", tags=["Dispatch"])

@app.get("/api/health")
def health():
    return {"status": "ok", "version": "7.0"}

# ── WHATSAPP WEBHOOK (estado real de entrega + mensajes entrantes) ──
@app.get("/api/whatsapp/webhook")
def wa_webhook_verify(request: Request):
    hub_mode = request.query_params.get("hub.mode", "")
    hub_token = request.query_params.get("hub.verify_token", "")
    hub_challenge = request.query_params.get("hub.challenge", "")
    verify_token = os.getenv("WHATSAPP_VERIFY_TOKEN", "redil_verify_2026")
    if hub_mode == "subscribe" and hub_token == verify_token:
        return hub_challenge
    return "Verificacion fallida", 403

@app.post("/api/whatsapp/webhook")
async def wa_webhook(data: dict, request: Request):
    try:
        import json
        from app.database import SessionLocal
        from app.models import EnvioWhatsapp, MensajeRecibido
        db = SessionLocal()
        try:
            proxy_forwarded = request.headers.get("X-Proxy-Forwarded", "")
            internal_user_id = data.get("_internal_user_id") if isinstance(data, dict) else None

            entry = data.get("entry", [{}])[0] if isinstance(data, dict) else {}
            changes = entry.get("changes", [])

            for ch in changes:
                value = ch.get("value", {})

                # Statuses de entrega
                statuses = value.get("statuses", [])
                for st in statuses:
                    db.add(EnvioWhatsapp(
                        wamid=st.get("id", ""),
                        numero=st.get("recipient_id", ""),
                        estado=st.get("status", ""),
                        timestamp=str(st.get("timestamp", "")),
                        error=json.dumps(st.get("errors", [])) if st.get("errors") else "",
                    ))

                # Mensajes entrantes (respuestas de usuarios)
                messages = value.get("messages", [])
                for msg in messages:
                    msg_type = msg.get("type", "text")
                    content = ""
                    if msg_type == "text":
                        content = msg.get("text", {}).get("body", "")
                    elif msg_type == "button":
                        content = msg.get("button", {}).get("text", "")
                    elif msg_type == "interactive":
                        interactive = msg.get("interactive", {})
                        if interactive.get("type") == "button_reply":
                            content = interactive.get("button_reply", {}).get("title", "")
                        elif interactive.get("type") == "list_reply":
                            content = interactive.get("list_reply", {}).get("title", "")
                    else:
                        content = json.dumps(msg.get(msg_type, {}))

                    db.add(MensajeRecibido(
                        wamid=msg.get("id", ""),
                        remitente=msg.get("from", ""),
                        internal_user_id=str(internal_user_id) if internal_user_id else None,
                        tipo=msg_type,
                        contenido=content,
                        raw_json=json.dumps(data, ensure_ascii=False),
                    ))

            db.commit()
        finally:
            db.close()
        return {"status": "ok"}
    except Exception as e:
        return {"status": "ok", "error": str(e)}

# ── PDF DOWNLOAD (PDF real desde DB) ──
@app.get("/api/pdf/{no_serie}")
def descargar_pdf(no_serie: str):
    from app.database import SessionLocal
    from app.models import GeneradorReporte
    from fastapi.responses import Response
    import base64
    db = SessionLocal()
    try:
        gr = db.query(GeneradorReporte).filter(GeneradorReporte.no_serie == no_serie).first()
        if not gr: return Response(b"PDF no encontrado",404)
        if gr.pdf_data:
            pdf_bytes = base64.b64decode(gr.pdf_data)
            fname = f"{gr.titulo_reporte or 'Reporte'}_{no_serie}.pdf".replace(' ','_').replace('/','-')
            return Response(pdf_bytes, media_type="application/pdf",
                headers={"Content-Disposition": f'inline; filename="{fname}"'})
        return Response(b"PDF no disponible",404)
    except Exception as e:
        return Response(f"Error: {e}".encode(),500)
    finally:
        db.close()

@app.get("/form", response_class=HTMLResponse)
async def form_redirect():
    activo = True
    prueba = True
    try:
        from app.database import SessionLocal
        from app.models import Configuracion
        db = SessionLocal()
        try:
            c = db.query(Configuracion).filter(Configuracion.clave == "formulario_digital_activo").first()
            if c and c.valor is not None and str(c.valor).strip().lower() in ("false", "no", "0", "off"):
                activo = False
            c2 = db.query(Configuracion).filter(Configuracion.clave == "formulario_modo_prueba").first()
            if c2 and c2.valor is not None and str(c2.valor).strip().lower() in ("false", "no", "0", "off"):
                prueba = False
        finally:
            db.close()
    except Exception:
        pass
    if not activo and not prueba:
        return HTMLResponse('<html><head><meta charset="UTF-8"></head><body style="font-family:Arial,sans-serif;text-align:center;padding:60px;color:#555"><div style="font-size:60px">📵</div><h1>Formulario desactivado</h1><p>El formulario digital está desactivado temporalmente.</p></body></html>')
    modo = "prueba" if prueba else "oficial"
    with open("static/formulario_digital.html", "r", encoding="utf-8") as f:
        html = f.read()
    inject = "<script>window.__FORM_MODE__='%s';</script>" % modo
    if "<!--FORM_MODE-->" in html:
        html = html.replace("<!--FORM_MODE-->", inject)
    else:
        html = html.replace("</body>", inject + "</body>")
    return HTMLResponse(html)

# ── SCHEDULER DE NOTIFICACIONES ──
import threading, time, json as json_mod
from datetime import datetime, timedelta

def _construir_html_notificacion(n, cuerpo_texto, church_name="Iglesia Restauracion"):
    """HTML profesional para correos de notificacion con el nombre de la iglesia."""
    esc_html = lambda s: (s or "").replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;")
    titulo = esc_html(n.titulo or "Notificacion")
    cuerpo = esc_html(cuerpo_texto or "").replace("\n", "<br>")
    cn = esc_html(church_name or "Iglesia Restauracion")
    sys_url = _get_system_url()
    return f"""
    <div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">
      <div style="background:linear-gradient(135deg,#1a3a5c,#2563a8);color:#fff;padding:24px 28px">
        <div style="font-size:20px;font-weight:bold">&#128141; {cn}</div>
        <div style="font-size:13px;opacity:.9;margin-top:2px">Restaurando vidas y familias</div>
      </div>
      <div style="padding:28px">
        <h2 style="margin:0 0 16px;color:#1a3a5c;font-size:18px">{titulo}</h2>
        <div style="background:#f8fafc;border:1px solid #eef0f5;border-radius:8px;padding:18px;color:#374151;line-height:1.55;font-size:14px;white-space:pre-line">{cuerpo}</div>
        <div style="margin-top:24px;padding-top:16px;border-top:1px solid #eef0f5;font-size:12px;color:#9ca3af;text-align:center">
          {cn} &middot; <a href="{sys_url}" style="color:#2563a8">{sys_url.replace("https://","")}</a>
        </div>
      </div>
    </div>"""

def _procesar_notificaciones_pendientes():
    while True:
        time.sleep(60)
        try:
            from app.database import SessionLocal
            from app.models import Notificacion, NotificacionLog, Configuracion
            from app.whatsapp_utils import send_whatsapp_template
            from app.routers.dispatch import _construir_mensaje_notificacion
            from app.email_utils import send_email
            db = SessionLocal()
            try:
                church_name = "Iglesia Restauracion"
                try:
                    c2 = db.query(Configuracion).filter(Configuracion.clave == "nombre").first()
                    if c2 and c2.valor: church_name = c2.valor
                except: pass
                ahora_utc = datetime.utcnow()
                ahora = ahora_utc - timedelta(hours=6)  # Guatemala UTC-6
                notifs = db.query(Notificacion).filter(Notificacion.activo == True).all()
                for n in notifs:
                    hora_e = str(n.hora_envio or "08:00")
                    hora_actual = ahora.strftime("%H:%M")
                    if hora_actual != hora_e:
                        continue
                    debe_enviar = False
                    if n.frecuencia == "una_vez":
                        if n.ultimo_envio:
                            continue
                        debe_enviar = True
                    elif n.frecuencia == "diaria":
                        debe_enviar = not n.ultimo_envio or n.ultimo_envio.date() < ahora.date()
                    elif n.frecuencia == "semanal":
                        if n.dia_semana is not None and ahora.weekday() == n.dia_semana:
                            debe_enviar = not n.ultimo_envio or n.ultimo_envio.date() < ahora.date()
                    elif n.frecuencia == "mensual":
                        if n.dia_mes is not None and ahora.day == n.dia_mes:
                            debe_enviar = not n.ultimo_envio or n.ultimo_envio.date() < ahora.date()
                    if not debe_enviar:
                        continue
                    try:
                        dests = json_mod.loads(n.destinatarios or "[]")
                    except:
                        dests = []
                    if not dests:
                        continue
                    wa_links = [d.get("walink", "") for d in dests if d.get("walink")]
                    msg_raw = _construir_mensaje_notificacion(
                        n.tipo or "general", n.titulo, n.mensaje,
                        n.evento, n.lugar, n.hora_evento, n.info_extra,
                        cita_biblica=n.cita_biblica, fecha_evento=n.fecha_evento
                    )
                    msg_wa = msg_raw
                    if wa_links:
                        msg_wa += " | " + " | ".join(wa_links[:2])
                    for d in dests:
                        raw_num = str(d.get("numero", "") or "").replace("+", "").replace(" ", "").replace("-", "")
                        num = ("502"+raw_num if len(raw_num)==8 and raw_num.isdigit() and not raw_num.startswith("502") else raw_num)
                        email = str(d.get("email", "") or d.get("correo", "") or "").strip()
                        grupo_id = str(d.get("grupo_id", "") or d.get("gid", "") or "").strip()
                        canal = str(d.get("canal") or "").lower()
                        quier_wa = canal in ("", "whatsapp", "ambos")
                        quier_email = canal in ("correo", "email", "ambos") or (canal == "" and email and not num and not grupo_id)
                        # Canal WHATSAPP (numero individual O grupo por ID)
                        wa_target = grupo_id if grupo_id else num
                        if quier_wa and wa_target and (len(wa_target) >= 8 or "@g.us" in wa_target):
                            try:
                                resp = send_whatsapp_template(wa_target, params=[church_name, msg_wa])
                                log_estado = "enviado" if resp.get("ok") else "fallo"
                                log_wamid = resp.get("wamid", "")
                                log_error = str(resp.get("msg", ""))[:300]
                            except Exception as e:
                                log_estado = "error"
                                log_wamid = ""
                                log_error = str(e)[:300]
                            db.add(NotificacionLog(
                                notificacion_id=n.id,
                                titulo=n.titulo,
                                destino=wa_target,
                                canal="whatsapp",
                                wamid=log_wamid,
                                estado=log_estado,
                                error_msg=log_error,
                            ))
                        # Canal CORREO
                        if quier_email and email:
                            try:
                                subject = f"{church_name or 'Iglesia Restauracion'} - {n.titulo or 'Notificacion'}"
                                html = _construir_html_notificacion(n, msg_raw, church_name)
                                send_email([email], subject, html)
                                log_estado = "enviado"
                                log_error = ""
                            except Exception as e:
                                log_estado = "fallo"
                                log_error = str(e)[:300]
                            db.add(NotificacionLog(
                                notificacion_id=n.id,
                                titulo=n.titulo,
                                destino=email,
                                canal="correo",
                                wamid="",
                                estado=log_estado,
                                error_msg=log_error,
                            ))
                    n.ultimo_envio = ahora
                    db.commit()
            finally:
                db.close()
        except Exception as e:
            print(f"ERROR scheduler notificaciones: {e}")

_scheduler_thread = threading.Thread(target=_procesar_notificaciones_pendientes, daemon=True)
_scheduler_thread.start()

# Servir frontend
app.mount("/", StaticFiles(directory="static", html=True), name="static")
