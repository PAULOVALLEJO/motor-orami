# -*- coding: utf-8 -*-
"""
Motor Control ORAMI
- Lee el buzón transacciones@nacionalissimo.com (IMAP)
- Correo del banco (Banorte, transferencia SPEI) -> crea recarga PENDIENTE + manda notificacion push
- Correo de ORAMI (xlsx estado de cuenta) -> agrega/actualiza movimientos y marca recargas VERIFICADAS por clave de rastreo
Se ejecuta en GitHub Actions (cron).
"""
import os, ssl, imaplib, email, re, json, io, zipfile, smtplib, socket, html, hashlib
socket.setdefaulttimeout(90)   # ninguna operacion de red se cuelga para siempre, html
import xml.etree.ElementTree as ET
from email.header import decode_header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from datetime import datetime, timedelta

import firebase_admin
from firebase_admin import credentials, firestore, messaging

# ---------- Config desde variables de entorno (GitHub Secrets) ----------
IMAP_HOST = os.environ.get("IMAP_HOST", "mail.nacionalissimo.com")
IMAP_PORT = int(os.environ.get("IMAP_PORT", "993"))
IMAP_USER = os.environ["IMAP_USER"]
IMAP_PASS = os.environ["IMAP_PASS"]
SA_JSON   = os.environ["FIREBASE_SA"]   # contenido JSON de la cuenta de servicio
SMTP_HOST = os.environ.get("SMTP_HOST", "mail.nacionalissimo.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "465"))
REENVIO_BBVA = os.environ.get("REENVIO_BBVA", "jgortizm@hotmail.com")  # a quien se reenvia el aviso de BBVA

SALDO_INICIAL = 23833.71  # saldo real al 1-jun-2026 (reconciliado con la lista completa de recargas + estado de cuenta ORAMI 30-jun-2026; no incluye el retenido). Se ajustara con el ciclo mensual.

# ---------- Firebase ----------
cred = credentials.Certificate(json.loads(SA_JSON))
firebase_admin.initialize_app(cred)
db = firestore.client()

def log(*a): print("[motor]", *a, flush=True)

def comision(t): return round((t/1.16)*0.055, 2)
def abono_neto(t): return round(t - comision(t), 2)

# ---------- CIERRE MENSUAL ----------
# Al iniciar cada mes: genera el estado de cuenta del mes anterior (Excel), lo manda al
# correo, borra los movimientos VERIFICADOS archivados y arrastra el saldo final como
# saldo inicial del mes nuevo (config/cierre, que la app lee en vivo). Los PENDIENTES se
# pasan al mes nuevo sin archivar. Los ids archivados se guardan en config/archivados
# para que un reporte reenviado de ORAMI no los resucite.
BOOTSTRAP_SALDO = 23833.71   # saldo real al 1-jun-2026 (reconciliado con ORAMI)
BOOTSTRAP_MES   = "2026-06"  # primer mes administrado por el cierre

MESES_NOMBRE = ["","Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio",
                "Agosto","Septiembre","Octubre","Noviembre","Diciembre"]
ARCHIVADOS = set()   # ids ya archivados en cierres previos (no re-crearlos jamas)
CORTE = 0.0          # serial del 1o del mes en curso: nada anterior puede volver a crearse

def ahora_mx():
    """Hora de Mexico (UTC-6 fijo); los runners de GitHub estan en UTC."""
    return datetime.utcnow() - timedelta(hours=6)

def _serial(dt): return (dt - datetime(1899,12,30)).total_seconds()/86400.0
def _mes_inicio(mes): a,m = mes.split("-"); return datetime(int(a), int(m), 1)
def _mes_siguiente(mes):
    a, m = int(mes[:4]), int(mes[5:7]) + 1
    if m == 13: a += 1; m = 1
    return "%04d-%02d" % (a, m)
def _mes_titulo(mes): return "%s %s" % (MESES_NOMBRE[int(mes[5:7])], mes[:4])

def cargar_cierre():
    ref = db.collection("config").document("cierre")
    s = ref.get()
    if s.exists: return s.to_dict()
    datos = {"saldoInicial": BOOTSTRAP_SALDO, "mesActual": BOOTSTRAP_MES,
             "fechaCierre": _serial(_mes_inicio(BOOTSTRAP_MES)),
             "actualizado": ahora_mx().strftime("%Y-%m-%d %H:%M:%S")}
    ref.set(datos)
    log("config/cierre inicializado:", datos)
    return datos

def cargar_archivados():
    global ARCHIVADOS
    try:
        s = db.collection("config").document("archivados").get()
        ARCHIVADOS = set((s.to_dict() or {}).get("ids", [])) if s.exists else set()
    except Exception as e:
        log("no se pudieron cargar archivados:", e); ARCHIVADOS = set()

def cargar_corte():
    """Serial del inicio del mes en curso. Todo movimiento con orden anterior pertenece a un
    mes YA CERRADO (archivado) y no debe volver a crearse."""
    global CORTE
    try:
        cfg = db.collection("config").document("cierre").get().to_dict() or {}
        CORTE = _serial(_mes_inicio(cfg.get("mesActual", BOOTSTRAP_MES)))
    except Exception as e:
        log("no se pudo cargar el corte:", e); CORTE = 0.0

def ya_archivado(doc_id, orden=None, solo_por_id=False):
    """Candado anti-resurreccion. Dos capas:
    1) por ID: lista de ids archivados en cierres previos.
    2) por FECHA: un movimiento anterior al mes en curso ya fue archivado en el cierre ->
       no re-crearlo. Hace falta ademas del ID porque un mismo movimiento puede llegar con
       DOS ids distintos: un cargo como fb-<ref> (recibo de Meta) o mov-<recibo> (reporte de
       ORAMI), y una recarga como rec-<folio> (banco) o mov-<recibo> (ORAMI). Por ID solo,
       resucitaban con el otro id.

    solo_por_id=True -> se SALTA la capa de fecha. Se usa para los CARGOS QUE NO SON DE
    FACEBOOK: esos solo pueden entrar por el reporte de ORAMI y siempre con el mismo id
    mov-<recibo>, asi que no hay segundo id posible y la lista de archivados ya es completa.
    Para esa clase, la capa de fecha no protegia de nada y en cambio PERDIA movimientos:
    si el reporte de ORAMI llegaba despues del cierre, sus cargos de fin de mes se tiraban
    para siempre. Paso el 3-nov-2026: el reporte traia UBER 68.95 (29-oct) y SHOPIFY
    3,636.31 (30-oct), octubre ya estaba cerrado y los dos se perdieron ($3,705.26)."""
    if doc_id in ARCHIVADOS:
        log("omitido (id de un mes ya cerrado):", doc_id); return True
    if solo_por_id:
        return False
    if orden is not None and CORTE and float(orden) < CORTE:
        log("omitido (fecha de un mes ya cerrado):", doc_id); return True
    return False

# ---------- Candado de reproceso (cuota de Firestore) ----------
# El escaneo de "correos de los ultimos 3 dias AUNQUE ya esten leidos" hacia que el MISMO
# reporte de ORAMI se volviera a procesar cada 15 minutos. Procesar un reporte cuesta cientos
# de lecturas y escrituras; con ~96 corridas al dia eso revienta la cuota gratis de Firestore
# (50,000 lecturas / 20,000 escrituras al dia) y la app se queda SIN DATOS hasta la medianoche.
# Ahora se guarda la huella (sha1) de cada adjunto ya procesado: volver a ver el mismo archivo
# cuesta cero. Si ORAMI manda un archivo CORREGIDO la huella cambia y si se procesa.
# ---------- Registro de recibos de ORAMI ya usados para sellar ----------
# Cada renglon de ORAMI puede confirmar UN solo cargo de Facebook. La verificacion de
# "ya se uso" miraba los recibos fb- VIVOS, pero el cierre mensual los ARCHIVA y los borra
# de la coleccion: entonces el recibo parecia libre y podia volver a sellar otro cargo.
# Paso el 1-dic-2026: el recibo 1870727032326 ya habia sellado fb-BPT8LGJ9P4; al cerrar
# noviembre ese doc se archivo y el mismo recibo sello ADEMAS fb-D59UHFW9P4, dando por
# confirmado un cargo que ORAMI nunca reporto. El saldo no cambia (sellar no mueve dinero)
# pero la app mentia sobre lo que ORAMI habia confirmado. Este registro sobrevive al cierre.
SELLOS_USADOS = []

def cargar_sellos_usados():
    global SELLOS_USADOS
    try:
        s = db.collection("config").document("sellos").get()
        if s.exists:
            SELLOS_USADOS = list(s.to_dict().get("recibos", []) or [])
            return
        # Primera vez: se siembra con lo que ya esta sellado en los movimientos vivos.
        usados = []
        for d in db.collection("movimientos").where("origen","==","facebook").stream():
            r = str((d.to_dict() or {}).get("reciboOrami","")).strip()
            if r and r not in usados: usados.append(r)
        SELLOS_USADOS = usados
        db.collection("config").document("sellos").set({"recibos": SELLOS_USADOS})
        log("registro de sellos sembrado con %d recibos" % len(SELLOS_USADOS))
    except Exception as e:
        log("no se pudieron cargar los sellos usados:", e)

def registrar_sello(recibo):
    global SELLOS_USADOS
    r = str(recibo or "").strip()
    if not r or r in SELLOS_USADOS: return
    SELLOS_USADOS = (SELLOS_USADOS + [r])[-500:]
    try:
        db.collection("config").document("sellos").set({"recibos": SELLOS_USADOS})
    except Exception as e:
        log("no se pudo registrar el sello:", e)

PROCESADOS = []   # huellas en orden de llegada; se conservan las ultimas 40

# Reportes que hay que VOLVER a leer una vez, aunque su huella ya este registrada: se
# procesaron cuando el candado de fecha todavia tiraba los movimientos de un mes cerrado.
# Al releerlos con el candado corregido, entran los que se habian perdido.
HUELLAS_REPROCESAR = {
    # reporte de ORAMI del 3-nov-2026 (consultademovimientos261031.xlsx): traia
    # UBER 68.95 del 29-oct y SHOPIFY 3,636.31 del 30-oct y los dos se tiraron.
    "4a1701de91d45837e2eaec0181e52d553423fc3f",
}
REPROCESADAS = []   # las de HUELLAS_REPROCESAR que ya se releyeron (para no repetir)

def cargar_procesados():
    global PROCESADOS, REPROCESADAS
    try:
        s = db.collection("config").document("procesados").get()
        if s.exists:
            d = s.to_dict()
            PROCESADOS = list(d.get("huellas", []) or [])
            REPROCESADAS = list(d.get("reprocesadas", []) or [])
    except Exception as e:
        log("no se pudieron cargar las huellas de reportes:", e)

def toca_reprocesar(huella):
    """True si este reporte hay que releerlo una vez. Deja constancia para no repetirlo."""
    global REPROCESADAS
    if huella not in HUELLAS_REPROCESAR or huella in REPROCESADAS:
        return False
    REPROCESADAS = REPROCESADAS + [huella]
    try:
        db.collection("config").document("procesados").set({"reprocesadas": REPROCESADAS}, merge=True)
    except Exception as e:
        log("no se pudo marcar el reproceso:", e)
    return True

def marcar_procesado(huella):
    global PROCESADOS
    if huella in PROCESADOS: return
    PROCESADOS = (PROCESADOS + [huella])[-40:]
    try:
        db.collection("config").document("procesados").set(
            {"huellas": PROCESADOS, "actualizado": ahora_mx().strftime("%Y-%m-%d %H:%M:%S")})
    except Exception as e:
        log("no se pudo guardar la huella del reporte:", e)

def limpiar_resucitados():
    """Red de seguridad contra movimientos de meses YA CERRADOS (ya contados en su cierre;
    si reaparecen inflan el saldo). En una pasada:
    1) PENDIENTE de mes cerrado -> se marca 'arrastrado': paso al mes en curso a proposito
       (espera confirmacion de ORAMI). Cuando ORAMI lo confirme NO debe borrarse; se archivara
       en el proximo cierre.
    2) VERIFICADO de mes cerrado y NO arrastrado -> es una resurreccion: se borra."""
    if not CORTE: return
    try:
        docs = list(db.collection("movimientos").stream())
    except Exception as e:
        log("limpieza: query fallo:", e); return
    borrados = 0; marcados = 0
    for d in docs:
        m = d.to_dict()
        if m.get("tipo") not in ("abono", "cargo"): continue
        if float(m.get("orden", 0) or 0) >= CORTE: continue      # es del mes en curso: se queda
        if m.get("estado") != "verificada":
            if not m.get("arrastrado"):
                d.reference.update({"arrastrado": True}); marcados += 1
            continue
        if m.get("arrastrado"): continue                          # arrastrado ya confirmado: se queda
        d.reference.delete(); borrados += 1
        log("limpieza: borrado resucitado %s (%s)" % (d.id, m.get("fechaFull","")))
    if marcados: log("limpieza: %d pendientes de meses cerrados marcados como arrastrados" % marcados)
    if borrados: log("limpieza: %d movimientos de meses cerrados eliminados" % borrados)

def _excel_mes(archivar, mes, saldo_ini, tot_ab, tot_ca, saldo_fin):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook(); ws = wb.active; ws.title = mes
    neg = Font(bold=True)
    ws.append(["Control ORAMI - Estado de cuenta", _mes_titulo(mes)]); ws["A1"].font = neg
    ws.append(["Saldo inicial del mes", saldo_ini])
    ws.append([])
    ws.append(["Fecha","Hora","Tipo","Servicio","Detalle","Recibo","Recibo ORAMI",
               "Transferencia","Comisión","Abono neto","Cargo","Estado"])
    for c in ws[4]: c.font = neg
    for d in sorted(archivar, key=lambda x: float(x.to_dict().get("orden",0))):
        m = d.to_dict()
        if m.get("tipo") == "abono":
            t = float(m.get("transferencia",0) or 0)
            ws.append([m.get("fechaFull",""), m.get("hora",""), "Recarga", m.get("servicio",""),
                       m.get("banco",""), str(m.get("recibo","")), str(m.get("reciboOrami","")),
                       t, comision(t), abono_neto(t), "", m.get("estado","")])
        else:
            ws.append([m.get("fechaFull",""), m.get("hora",""), "Cargo", m.get("servicio",""),
                       m.get("banco",""), str(m.get("recibo","")), str(m.get("reciboOrami","")),
                       "", "", "", float(m.get("monto",0) or 0), m.get("estado","")])
    ws.append([])
    ws.append(["","","","","","","Total recargas netas", "", "", tot_ab, "", ""])
    ws.append(["","","","","","","Total cargos", "", "", "", tot_ca, ""])
    ws.append(["","","","","","","SALDO FINAL DEL MES", "", "", saldo_fin, "", ""])
    for fila in (ws.max_row-2, ws.max_row-1, ws.max_row):
        for c in ws[fila]: c.font = neg
    anchos = [12,10,9,20,38,16,16,14,11,12,12,11]
    for i,a in enumerate(anchos,1):
        ws.column_dimensions[ws.cell(row=4,column=i).column_letter].width = a
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            if isinstance(c.value,(int,float)): c.number_format = "#,##0.00"
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()

def enviar_cierre(mes, adjunto, nombre, resumen):
    """Manda el estado de cuenta del mes al buzon. Si falla LANZA excepcion -> el cierre
    se aborta y se reintenta en la siguiente corrida (nunca se borra sin respaldo enviado)."""
    msg = MIMEMultipart()
    msg["Subject"] = "Cierre ORAMI - %s" % _mes_titulo(mes)
    msg["From"] = IMAP_USER; msg["To"] = IMAP_USER
    msg.attach(MIMEText(resumen, "plain", "utf-8"))
    adj = MIMEApplication(adjunto, Name=nombre)
    adj["Content-Disposition"] = 'attachment; filename="%s"' % nombre
    msg.attach(adj)
    s = _conectar_smtp()
    s.sendmail(IMAP_USER, [IMAP_USER], msg.as_string())
    s.quit()
    log("estado de cuenta de %s enviado al buzon" % mes)

def sembrar_cierres_historicos():
    """Carga una sola vez los cierres de junio y julio 2026 (reconstruidos de los respaldos y
    del reporte de ORAMI) para que aparezcan en la app; esos meses se cerraron antes de que el
    cierre guardara en la coleccion 'cierres'. No sobrescribe lo que ya exista."""
    ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cierres_historicos.json")
    if not os.path.exists(ruta): return
    try:
        datos = json.load(open(ruta, encoding="utf-8"))
    except Exception as e:
        log("no se pudo leer cierres_historicos.json:", e); return
    for mes, doc in datos.items():
        ref = db.collection("cierres").document(mes)
        if ref.get().exists: continue
        doc = dict(doc); doc["generado"] = ahora_mx().strftime("%Y-%m-%d %H:%M:%S")
        ref.set(doc)
        log("cierre historico sembrado:", mes, "(%d movimientos)" % doc.get("nMovimientos", 0))

def cierre_mensual():
    global ARCHIVADOS
    sembrar_cierres_historicos()
    cfg = cargar_cierre()
    hoy_mes = ahora_mx().strftime("%Y-%m")
    while cfg.get("mesActual","") < hoy_mes:
        mes = cfg["mesActual"]; sig = _mes_siguiente(mes)
        corte = _serial(_mes_inicio(sig))
        todos = list(db.collection("movimientos").stream())
        archivar = []
        for d in todos:
            m = d.to_dict()
            if m.get("tipo") not in ("abono","cargo"): continue
            if m.get("estado") != "verificada": continue          # pendientes pasan al mes nuevo
            if float(m.get("orden",0) or 0) >= corte: continue    # lo del mes nuevo se queda
            archivar.append(d)
        tot_ab = round(sum(abono_neto(float(d.to_dict().get("transferencia",0) or 0))
                           for d in archivar if d.to_dict().get("tipo")=="abono"), 2)
        tot_ca = round(sum(float(d.to_dict().get("monto",0) or 0)
                           for d in archivar if d.to_dict().get("tipo")=="cargo"), 2)
        saldo_ini = round(float(cfg.get("saldoInicial",0)), 2)
        saldo_fin = round(saldo_ini + tot_ab - tot_ca, 2)
        resumen = ("Cierre del mes %s\n\n"
                   "   Saldo inicial:        $%s\n"
                   "   + Recargas netas:     $%s\n"
                   "   - Cargos:             $%s\n"
                   "   = SALDO FINAL:        $%s   (saldo inicial de %s)\n\n"
                   "Movimientos archivados: %d (ver Excel adjunto).\n"
                   "Los movimientos pendientes de confirmar por ORAMI pasan al mes nuevo.\n\n"
                   "Mensaje automático del motor Control ORAMI.") % (
                   _mes_titulo(mes), "{:,.2f}".format(saldo_ini), "{:,.2f}".format(tot_ab),
                   "{:,.2f}".format(tot_ca), "{:,.2f}".format(saldo_fin), _mes_titulo(sig), len(archivar))
        # 1) GUARDAR el cierre en la base (coleccion 'cierres') -> la app lo puede descargar
        #    siempre, sin depender del correo. Esto es lo que hace seguro borrar despues.
        por_serv = {}
        movs = []
        for d in sorted(archivar, key=lambda x: float(x.to_dict().get("orden",0))):
            m = d.to_dict()
            serv = m.get("servicio","Otro")
            if m.get("tipo") == "cargo":
                c = round(float(m.get("monto",0) or 0), 2)
                agg = por_serv.setdefault(serv, {"n":0, "total":0.0})
                agg["n"] += 1; agg["total"] = round(agg["total"] + c, 2)
                movs.append({"fecha": m.get("fechaFull",""), "hora": m.get("hora",""), "tipo": "Cargo",
                             "servicio": serv, "detalle": str(m.get("banco",""))[:60],
                             "recibo": str(m.get("recibo","")), "cargo": c})
            else:
                t = round(float(m.get("transferencia",0) or 0), 2)
                movs.append({"fecha": m.get("fechaFull",""), "hora": m.get("hora",""), "tipo": "Recarga",
                             "servicio": serv, "detalle": "SPEI recibido",
                             "recibo": str(m.get("recibo","")), "transferencia": t,
                             "comision": comision(t), "neto": abono_neto(t)})
        db.collection("cierres").document(mes).set({
            "mes": mes, "titulo": _mes_titulo(mes),
            "saldoInicial": saldo_ini, "recargasNetas": tot_ab, "cargos": tot_ca, "saldoFinal": saldo_fin,
            "nMovimientos": len(archivar), "porServicio": por_serv, "movimientos": movs,
            "generado": ahora_mx().strftime("%Y-%m-%d %H:%M:%S")})
        log("cierre %s guardado en la base (%d movimientos)" % (mes, len(movs)))
        # 2) Mandarlo tambien por correo (si falla, NO se aborta: ya quedo guardado arriba)
        try:
            excel = _excel_mes(archivar, mes, saldo_ini, tot_ab, tot_ca, saldo_fin)
            enviar_cierre(mes, excel, "Cierre_ORAMI_%s.xlsx" % mes, resumen)
        except Exception as e:
            log("no se pudo enviar el cierre por correo (queda guardado en la app):", e)
        # 3) Registrar ids archivados y borrar
        nuevos_ids = {d.id for d in archivar}
        cargar_archivados()
        db.collection("config").document("archivados").set({"ids": sorted(ARCHIVADOS | nuevos_ids)})
        ARCHIVADOS |= nuevos_ids
        for d in archivar: d.reference.delete()
        cfg = {"saldoInicial": saldo_fin, "mesActual": sig, "fechaCierre": corte,
               "actualizado": ahora_mx().strftime("%Y-%m-%d %H:%M:%S"),
               "ultimoCierre": {"mes": mes, "saldoInicial": saldo_ini, "abonosNetos": tot_ab,
                                 "cargos": tot_ca, "saldoFinal": saldo_fin, "movimientos": len(archivar)}}
        db.collection("config").document("cierre").set(cfg)
        log("CIERRE %s: %d movimientos archivados, saldo final %.2f" % (mes, len(archivar), saldo_fin))
        enviar_push("Cierre de mes",
                    "Se cerró %s con saldo de $%s. Descarga su estado de cuenta desde la app. %s inicia con ese saldo." %
                    (_mes_titulo(mes), "{:,.2f}".format(saldo_fin), _mes_titulo(sig)))
    return cfg

# ---------- Utilidades de correo ----------
def decode(s):
    if not s: return ""
    parts = decode_header(s); out = ""
    for txt, enc in parts:
        out += txt.decode(enc or "utf-8", "ignore") if isinstance(txt, bytes) else txt
    return out

def get_body(msg):
    """Devuelve el texto plano del correo (quitando HTML si hace falta)."""
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            ct = part.get_content_type()
            if ct in ("text/plain", "text/html") and "attachment" not in str(part.get("Content-Disposition")):
                try: body += part.get_payload(decode=True).decode(part.get_content_charset() or "utf-8", "ignore")
                except Exception: pass
    else:
        try: body = msg.get_payload(decode=True).decode(msg.get_content_charset() or "utf-8", "ignore")
        except Exception: body = str(msg.get_payload())
    body = re.sub(r"(?is)<(style|script)\b[^>]*>.*?</\1>", " ", body)  # quitar CSS/JS embebido
    body = re.sub(r"<[^>]+>", " ", body)   # quitar tags HTML
    body = html.unescape(body)   # decodificar entidades: &#36;->$, &oacute;->o, &nbsp;->espacio
    return re.sub(r"\s+", " ", body)

def get_xlsx_attachment(msg):
    for part in msg.walk():
        fn = decode(part.get_filename())
        if fn and fn.lower().endswith(".xlsx"):
            return part.get_payload(decode=True)
    return None

# ---------- Notificaciones push ----------
def enviar_push(titulo, texto):
    tokens = [d.to_dict().get("token") for d in db.collection("tokens").stream()]
    tokens = [t for t in tokens if t]
    enviados = 0
    for t in tokens:
        try:
            messaging.send(messaging.Message(
                notification=messaging.Notification(title=titulo, body=texto),
                token=t,
                webpush=messaging.WebpushConfig(notification=messaging.WebpushNotification(icon="icon.svg"))
            ))
            enviados += 1
        except Exception as e:
            log("push fallo:", e)
    log(f"push enviado a {enviados}/{len(tokens)} dispositivos")

# ---------- Procesar correo del BANCO (transferencia) ----------
def procesar_banco(body):
    importe = re.search(r"Importe a Transferir:\s*\$?\s*([\d,]+\.\d{2})", body)
    clave   = re.search(r"Clave de Rastreo:\s*([A-Z0-9]+)", body)
    fechah  = re.search(r"Fecha y Hora de Operaci[oó]n:\s*([0-9]{1,2}/\w+/[0-9]{4}[^A-Za-z]*\d{2}:\d{2}:\d{2})", body)
    ref     = re.search(r"N[uú]mero de Referencia:\s*(\d+)", body)
    benef   = re.search(r"Nombre del Beneficiario:\s*([^N]+?)\s+(?:CLABE|RFC)", body)
    if not (importe and clave):
        log("correo banco sin importe/clave, ignorado"); return
    monto = float(importe.group(1).replace(",", ""))
    cve = clave.group(1)
    doc_id = "rec-" + cve
    if ya_archivado(doc_id): return
    ref_doc = db.collection("movimientos").document(doc_id)
    if ref_doc.get().exists:
        log("transferencia ya registrada:", cve); return
    fh = fechah.group(1).strip() if fechah else ""
    try:
        dt = datetime.strptime(re.sub(r"\s+", " ", fh)[:20], "%d/%b/%Y %H:%M:%S")
    except Exception:
        dt = datetime.now()
    orden = (dt - datetime(1899,12,30)).total_seconds()/86400.0
    if ya_archivado(doc_id, orden): return
    MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
    ref_doc.set({
        "tipo":"abono","servicio":"Recarga (transferencia)",
        "fecha":"%d-%s"%(dt.day, MESES[dt.month-1]),
        "fechaFull":"%d-%s-%d"%(dt.day, MESES[dt.month-1], dt.year),
        "hora":dt.strftime("%H:%M:%S"),"recibo":ref.group(1) if ref else "",
        "banco":"SPEI a ORAMI - Clave "+cve,
        "transferencia":monto,"estado":"pendiente","orden":orden,
        "comprobante":{
            "banco":"Banorte en su Empresa","operacion":"Transferencia SPEI",
            "fechaHora":fh,"ordenante":"MIGUEL ANGEL VALLEJO FLORES",
            "beneficiario":(benef.group(1).strip() if benef else "CONSULTORIA EMPRESARIAL ORAMI S.C."),
            "clabe":"","bancoDestino":"BAJIO","importe":"$%s MN"%importe.group(1),
            "referencia":ref.group(1) if ref else "","concepto":"ORAMI",
            "aplicacion":fh.split(" ")[0] if fh else "","clave":cve
        }
    })
    log("recarga creada:", cve, monto)
    enviar_push("Transferencia registrada", "Transferiste $%s a ORAMI. Recarga pendiente de confirmar." % importe.group(1))

# ---------- Procesar correo del BANCO BBVA (transferencia interbancaria) ----------
ES_MES = {'enero':1,'febrero':2,'marzo':3,'abril':4,'mayo':5,'junio':6,'julio':7,
          'agosto':8,'septiembre':9,'setiembre':9,'octubre':10,'noviembre':11,'diciembre':12}

def parse_bbva(body):
    """Extrae los datos de un aviso de transferencia de BBVA (clientes@bbva.mx).
    OJO: BBVA NO manda 'Clave de Rastreo' (solo 'Folio Internet') -> el cruce con ORAMI
    se hace luego por monto+fecha (ver casar_recarga)."""
    folio   = re.search(r"Folio Internet\s*:?\s*(\d+)", body)
    # Importe tolerante: BBVA a veces separa los centavos (superindice) -> permite espacios
    # alrededor del punto y el simbolo $ opcional. Ej: "Importe $ 32,000.00" / "32,000 .00".
    mimp    = re.search(r"Importe[^\d]*?([\d][\d,]*)(?:\s*\.\s*(\d{2}))?(?!\d)", body)
    if not (mimp and folio):
        return None
    entero = mimp.group(1).replace(",", "").replace(" ", "")
    monto  = float(entero + "." + (mimp.group(2) or "00"))
    importe_txt = "{:,.2f}".format(monto)
    fecha   = re.search(r"Fecha de operaci[oó]n\s*:?\s*(\d{1,2}\s+de\s+[A-Za-zÁÉÍÓÚáéíóúÑñ]+\s+de\s+\d{4},?\s*\d{1,2}:\d{2}:\d{2}\s*[AaPp]\.?\s*[Mm]\.?)", body)
    benef   = re.search(r"Nombre del beneficiario\s+(.+?)\s+Importe", body)
    titular = re.search(r"Titular de la cuenta de retiro\s+(.+?)\s+Banco", body)
    bancod  = re.search(r"Banco Destino\s+(.+?)\s+Cuenta", body)
    cuenta  = re.search(r"Cuenta de dep[oó]sito\s+([\*\dxX]+)", body)
    concepto= re.search(r"Concepto de pago\s+(.+?)\s+Folio", body)
    fh = fecha.group(1).strip() if fecha else ""
    dt = datetime.now()
    m = re.match(r"(\d{1,2})\s+de\s+([A-Za-zÁÉÍÓÚáéíóúÑñ]+)\s+de\s+(\d{4}),?\s*(\d{1,2}):(\d{2}):(\d{2})\s*([AaPp])", fh)
    if m:
        mo = ES_MES.get(m.group(2).lower(), datetime.now().month)
        hh = int(m.group(4)) % 12 + (12 if m.group(7).upper()=="P" else 0)
        try: dt = datetime(int(m.group(3)), mo, int(m.group(1)), hh, int(m.group(5)), int(m.group(6)))
        except Exception: dt = datetime.now()
    return {
        "folio": folio.group(1),
        "monto": monto,
        "importe_txt": importe_txt,
        "dt": dt, "fechaHora": fh,
        "beneficiario": benef.group(1).strip() if benef else "CONSULTORIA EMPRESARIAL ORAMI S.C.",
        "titular": titular.group(1).strip() if titular else "MIGUEL ANGEL VALLEJO FLORES",
        "bancoDestino": bancod.group(1).strip() if bancod else "BAJIO",
        "cuenta": cuenta.group(1).strip() if cuenta else "",
        "concepto": concepto.group(1).strip() if concepto else "ORAMI",
    }

def procesar_bbva(body):
    """Devuelve True SOLO si creo una recarga nueva (para reenviar/notificar una sola vez)."""
    d = parse_bbva(body)
    if not d:
        log("correo BBVA sin importe/folio, ignorado"); return False
    doc_id = "rec-" + d["folio"]
    dt = d["dt"]
    orden = (dt - datetime(1899,12,30)).total_seconds()/86400.0
    if ya_archivado(doc_id, orden): return False
    ref_doc = db.collection("movimientos").document(doc_id)
    MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
    payload = {
        "tipo":"abono","servicio":"Recarga (transferencia)",
        "fecha":"%d-%s"%(dt.day, MESES[dt.month-1]),
        "fechaFull":"%d-%s-%d"%(dt.day, MESES[dt.month-1], dt.year),
        "hora":dt.strftime("%H:%M:%S"),"recibo":d["folio"],
        "banco":"SPEI a ORAMI (BBVA) - Folio "+d["folio"],
        "transferencia":d["monto"],"estado":"pendiente","orden":orden,"folioBanco":d["folio"],
        "comprobante":{
            "banco":"BBVA México","operacion":"Transferencia interbancaria SPEI (mismo día)",
            "fechaHora":d["fechaHora"],"ordenante":d["titular"],
            "beneficiario":d["beneficiario"],"clabe":d["cuenta"],"bancoDestino":d["bancoDestino"],
            "importe":"$%s MN"%d["importe_txt"],"referencia":d["folio"],"concepto":d["concepto"],
            "aplicacion":d["fechaHora"].split(",")[0] if d["fechaHora"] else "","clave":"(BBVA no envía clave de rastreo)"
        }
    }
    snap = ref_doc.get()
    if snap.exists:
        cur = snap.to_dict()
        # Auto-correccion: si el monto/fecha guardados difieren de lo leido ahora (p.ej. se
        # creo con un parser viejo que leyo mal el importe), lo corrige sin duplicar.
        if round(float(cur.get("transferencia",0) or 0),2) != round(d["monto"],2):
            payload["estado"] = cur.get("estado","pendiente")   # no revertir si ORAMI ya la verifico
            ref_doc.set(payload, merge=True)
            log("recarga BBVA CORREGIDA:", d["folio"], d["monto"])
        else:
            log("transferencia BBVA ya registrada:", d["folio"])
        return False
    ref_doc.set(payload)
    log("recarga BBVA creada:", d["folio"], d["monto"])
    enviar_push("Transferencia registrada", "Transferiste $%s a ORAMI. Recarga pendiente de confirmar." % d["importe_txt"])
    return True

# ---------- Reenviar el aviso de BBVA a un tercero (ORAMI) ----------
def _cuerpo_para_reenvio(msg):
    if msg.is_multipart():
        html=""; plain=""
        for part in msg.walk():
            if "attachment" in str(part.get("Content-Disposition")): continue
            ct=part.get_content_type()
            if ct not in ("text/html","text/plain"): continue
            try: payload=part.get_payload(decode=True).decode(part.get_content_charset() or "utf-8","ignore")
            except Exception: continue
            if ct=="text/html" and not html: html=payload
            elif ct=="text/plain" and not plain: plain=payload
        return ("html",html) if html else ("plain", plain or "(sin contenido)")
    try: payload=msg.get_payload(decode=True).decode(msg.get_content_charset() or "utf-8","ignore")
    except Exception: payload=str(msg.get_payload())
    return ("html" if msg.get_content_type()=="text/html" else "plain", payload or "(sin contenido)")

def _conectar_smtp():
    """Intenta SSL directo (465) y si falla, STARTTLS (587). Devuelve la sesion logueada."""
    errores = []
    for modo, puerto in (("ssl", SMTP_PORT), ("starttls", 587)):
        try:
            if modo == "ssl":
                s = smtplib.SMTP_SSL(SMTP_HOST, puerto, context=ssl.create_default_context(), timeout=30)
            else:
                s = smtplib.SMTP(SMTP_HOST, puerto, timeout=30)
                s.ehlo(); s.starttls(context=ssl.create_default_context()); s.ehlo()
            s.login(IMAP_USER, IMAP_PASS)
            return s
        except Exception as e:
            errores.append("%s:%s -> %s" % (modo, puerto, e))
    raise RuntimeError(" | ".join(errores))

def reenviar_aviso(destino, d):
    """Manda a ORAMI un AVISO PROPIO con los datos de la transferencia (no el correo de
    BBVA tal cual: el filtro del servidor lo clasifica como SPAM/phishing por traer el
    contenido del banco desde otro remitente — error 550). Devuelve True o el error."""
    try:
        texto = (
            "Aviso de transferencia realizada\n\n"
            "Se realizó una transferencia SPEI a %s.\n\n"
            "   Importe:        $%s MXN\n"
            "   Fecha:          %s\n"
            "   Folio Internet: %s\n"
            "   Concepto:       %s\n"
            "   Ordenante:      %s\n"
            "   Banco origen:   BBVA México\n\n"
            "Mensaje automático del sistema Control ORAMI de Nacionalíssimo.\n"
            "Cualquier duda, responder a este correo."
        ) % (d["beneficiario"], d["importe_txt"], d["fechaHora"] or d["dt"].strftime("%d/%m/%Y %H:%M"),
             d["folio"], d["concepto"], d["titular"])
        fwd = MIMEText(texto, "plain", "utf-8")
        fwd["Subject"] = "Transferencia a ORAMI - $%s - folio %s" % (d["importe_txt"], d["folio"])
        fwd["From"] = IMAP_USER
        fwd["To"] = destino
        fwd["Reply-To"] = IMAP_USER
        s = _conectar_smtp()
        s.sendmail(IMAP_USER, [destino], fwd.as_string())
        s.quit()
        log("aviso de transferencia enviado a", destino)
        return True
    except Exception as e:
        log("aviso a ORAMI fallo:", e)
        return str(e)[:200]

# ---------- Procesar recibo de FACEBOOK / META ----------
def es_facebook(subj, body):
    s=(subj or "").lower(); b=(body or ""); bl=b.lower()
    # remitente real de los recibos: noreply@business-updates.facebook.com (Meta for Business)
    if "business-updates.facebook.com" in bl or "facebookmail.com" in bl: return True
    if "Meta Platforms Ireland" in b: return True
    if "Amount billed" in b and "Reference number" in b: return True
    if "meta ads and marketing messages receipt" in s: return True
    if ("receipt" in s or "recibo" in s) and ("facebook" in s or "meta" in s): return True
    return False

EN_MES = {'Jan':1,'Feb':2,'Mar':3,'Apr':4,'May':5,'Jun':6,'Jul':7,'Aug':8,'Sep':9,'Oct':10,'Nov':11,'Dec':12}

def procesar_facebook(body):
    importe = re.search(r"Amount billed\s*MX\$?\s*([\d,]+\.\d{2})", body)
    ref     = re.search(r"Reference number\s+(?:i\s+)?([A-Z0-9]{6,})", body)
    fecha   = re.search(r"Invoice Date\s*([A-Z][a-z]{2}\s+\d{1,2},\s*\d{4}(?:,\s*\d{1,2}:\d{2}\s*[AP]M)?)", body)
    # Meta tambien manda el recibo en ESPAÑOL (el comprobante PDF ya viene asi). Se aceptan
    # los dos idiomas: si no se encuentra importe o referencia, el recibo se ignora (no se
    # inventa un cargo), asi que agregar estos patrones no puede crear datos falsos.
    if not ref:
        ref = re.search(r"N[uú]mero de referencia\s*:?\s*([A-Z0-9]{6,})", body)
    if not importe:
        importe = (re.search(r"Importe (?:facturado|cobrado)\s*MX\$?\s*([\d,]+\.\d{2})", body)
                   or re.search(r"Pagado\s*MX?\$\s*([\d,]+\.\d{2})", body))
    if not (importe and ref):
        log("recibo Facebook sin importe/referencia, ignorado"); return
    monto = round(float(importe.group(1).replace(",", "")), 2)
    rid = ref.group(1)
    doc_id = "fb-" + rid
    if ya_archivado(doc_id): return
    ref_doc = db.collection("movimientos").document(doc_id)
    if ref_doc.get().exists:
        log("recibo Facebook ya registrado:", rid); return
    MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
    if fecha:
        p = re.match(r"([A-Z][a-z]{2})\s+(\d{1,2}),\s*(\d{4})(?:,\s*(\d{1,2}):(\d{2})\s*([AP])M)?", fecha.group(1))
        mo = EN_MES.get(p.group(1), datetime.now().month)
        hh = (int(p.group(4))%12 + (12 if p.group(6)=='P' else 0)) if p.group(4) else 0
        mm = int(p.group(5)) if p.group(5) else 0
        dt = datetime(int(p.group(3)), mo, int(p.group(2)), hh, mm)
    else:
        dt = datetime.now()
    orden = (dt - datetime(1899,12,30)).total_seconds()/86400.0
    if ya_archivado(doc_id, orden): return
    datos = {
        "tipo":"cargo","servicio":"Facebook","origen":"facebook",
        "monto":monto,"banco":"Facebook (Meta) - Recibo "+rid,
        "fecha":"%d-%s"%(dt.day,MESES[dt.month-1]),
        "fechaFull":"%d-%s-%d"%(dt.day,MESES[dt.month-1],dt.year),
        "hora":dt.strftime("%H:%M:%S"),"recibo":rid,
        "orden":orden,"estado":"pendiente"
    }
    ref_doc.set(datos)
    _fb_cache_add(datos, ref_doc)   # visible para el reporte de ORAMI de ESTA misma corrida
    log("cargo Facebook capturado:", rid, monto)
    enviar_push("Facebook te cobró",
                "Facebook cobró $%s. Pendiente de confirmar con ORAMI." % importe.group(1))

# ---------- Cargos capturados a mano del administrador de Meta ----------
# Cuando el recibo de Meta no llega al buzon, se toma la referencia del administrador de
# anuncios (es la MISMA que trae el recibo y la que ORAMI reporta como FACEBK *XXXX), asi el
# cargo entra bajo el id fb-<ref>: si despues llega el recibo o el reporte de ORAMI, se
# reconoce como el mismo movimiento y NO se duplica (solo pasa a verificada).
# (ref, dia, mes, anio, monto)
CARGOS_MANUALES = [
    ("9YD886J9P4", 5, 9, 2026, 15000.00),
    ("Y5K8Z4N9P4", 6, 9, 2026, 15000.00),
    ("B9YPF429P4", 8, 9, 2026, 15000.00),   # FBADS-544-106616796 (administrador de Meta)
    ("5AT9E5N9P4", 9, 9, 2026, 15000.00),   # del comprobante PDF FBADS-544-106624295
    ("K5YDZ669P4", 11, 9, 2026, 15000.00),  # FBADS-544-106633244 (administrador de Meta)
    ("DG9U66S9P4", 12, 9, 2026, 15000.00),  # FBADS-544-106639931 (administrador de Meta)
    ("MLDMA529P4", 14, 9, 2026, 15000.00),  # administrador de Meta
    ("5MJ2M6W9P4", 15, 9, 2026, 6345.58),   # administrador de Meta
    ("MWMQL529P4", 16, 9, 2026, 15000.00),  # administrador de Meta
    ("NQRQT9A9P4", 18, 9, 2026, 15000.00),  # administrador de Meta
    ("2N8JZ529P4", 19, 9, 2026, 15000.00),  # administrador de Meta
    ("B2DG9AA9P4", 21, 9, 2026, 15031.08),  # administrador de Meta
    ("VWZX57N9P4", 22, 9, 2026, 9558.93),   # administrador de Meta
    ("KYUWN869P4", 23, 9, 2026, 15000.00),  # administrador de Meta
    ("UKZG49E9P4", 25, 9, 2026, 15000.00),  # administrador de Meta
    ("K43PD8W9P4", 28, 9, 2026, 15000.00),  # administrador de Meta
    # Estos dos los cobro Meta el 29 y 30 de septiembre, pero se capturaron el 1-oct,
    # cuando SEPTIEMBRE YA ESTABA CERRADO. Como el candado anti-resurreccion bloquea
    # por FECHA todo lo anterior al mes en curso, van fechados en octubre: el saldo
    # queda correcto (el cargo si se descuenta) y solo cambia el mes al que pertenecen.
    ("76THG9J9P4", 1, 10, 2026, 1597.95),   # Meta lo cobro el 29-sep
    ("E8JPH969P4", 1, 10, 2026, 5385.11),   # Meta lo cobro el 30-sep (corte mensual)
    # OJO: TFN5C8J9P4 (21-sep, 15000) aparece con estado "Error" en el administrador
    # = Meta NO pudo cobrarlo. NO se captura: no es un cargo real.
    # --- noviembre 2026: Meta volvio a dejar de mandar el recibo de este cargo.
    # El diagnostico del motor (tokens/zdebug_motor) solo vio UN correo de Meta en la
    # ventana de 3 dias, el del 3-nov; el del 4-nov nunca llego al buzon. Se captura del
    # administrador de anuncios con su referencia, asi que si el recibo o el reporte de
    # ORAMI llegan despues, se reconocen como el mismo movimiento y NO duplican.
    ("GBRQNDW9P4", 4, 11, 2026, 15000.00),
    # 10-nov-2026: Meta lleva 3 dias sin mandar NINGUN recibo (el diagnostico del motor
    # reporta facebook.com:0 y receipt:0 en la ventana de 3 dias) y los correos de Gerardo
    # siguen llegando SIN adjunto. Las dos fuentes secas = la app no se entera de nada.
    # Se capturan del administrador de anuncios los que salen "Pagado".
    ("KS72VE69P4",  6, 11, 2026,  8275.11),   # FBADS-544-106945474
    ("K62E3HA9P4",  7, 11, 2026, 15000.00),   # FBADS-544-106953991
    ("3DAPHFE9P4",  9, 11, 2026, 15000.00),   # FBADS-544-106966741
    ("MV24JEW9P4", 10, 11, 2026,  1439.30),   # FBADS-544-106971355
    ("4SAWDD29P4", 10, 11, 2026,   205.62),   # FBADS-544-106970866
    # 13-nov-2026: Meta sigue sin mandar recibos (facebook.com:0 y receipt:0 por 4o dia).
    ("5W8YPES9P4", 11, 11, 2026, 15000.00),
    ("J3EWTEW9P4", 12, 11, 2026, 15000.00),
    ("JA8A4GE9P4", 13, 11, 2026,  8959.84),
    ("S4BX6GE9P4", 13, 11, 2026, 15000.00),   # 14-nov: 5o dia sin recibos de Meta
    ("PX9V2E29P4", 14, 11, 2026, 15000.00),
    ("4ZDBBFS9P4", 15, 11, 2026, 15000.00),
    # El reintento acumulado de 22,523.67 SI paso al tercer intento: entra UNA sola vez.
    ("6MRJDJA9P4", 16, 11, 2026, 22523.67),
    # 17-nov: ya con saldo, Meta cobro lo atrasado. D59UHFW9P4 y BPT8LGJ9P4 son del mismo
    # monto y del mismo dia pero con referencias DISTINTAS: son dos cargos reales, no un
    # reintento (los reintentos del 16-nov eran todos 22,523.67).
    ("BPT8LGJ9P4", 16, 11, 2026, 15000.00),
    ("D59UHFW9P4", 16, 11, 2026, 15000.00),
    ("ZAPFXG2AP4", 17, 11, 2026,   783.14),
    # 1-dic-2026: el reintento acumulado de 12,048.33 paso al SEPTIMO intento
    # (YD6WPJE9P4). Los otros seis del mismo monto y dia son "Error" = el MISMO cobro,
    # no se capturan: XTY9WJ2AP4 / HV72PJJ9P4 / EDGYJLA9P4 / J95RVJ2AP4 / QJXEKHS9P4 /
    # QVWLMJE9P4. Tampoco DC9TKLA9P4 (1,506.04, Error).
    ("YD6WPJE9P4",  1, 12, 2026, 12048.33),
    # OJO (16-nov): CINCO cobros con estado "Error" que NO se capturan porque nunca
    # salieron del saldo:
    #   15-nov UC99XEN9P4 15,000.00 / 65ST8E29P4 15,028.97 / KT8PAJA9P4 1,878.62
    #   16-nov 8LD2RG2AP4 22,523.67 / WEP7JGE9P4 22,523.67
    # El 15-nov un cobro de 15,000 PASO y otro de 15,000 FALLO el mismo dia: se acabo el
    # saldo a media jornada. Meta reintenta acumulando lo no cobrado, por eso los tres
    # intentos de 22,523.67 del 16-nov son EL MISMO cobro: dos fallaron y el tercero
    # (6MRJDJA9P4) paso. Capturar los tres restaria 45,047.34 que nunca salieron.
    # OJO: el 10-nov hay CUATRO cargos con estado "Error" que NO se capturan (Meta no
    # pudo cobrarlos, no salen del saldo): EVURJES9P4 1,439.30 / A4SNHEW9P4 1,439.30 /
    # 9RJRGF69P4 359.83 / FBBUDD29P4 1,644.92. Ojo que EVURJES9P4 y A4SNHEW9P4 son del
    # mismo monto que MV24JEW9P4 (1,439.30), que si entro: son reintentos del mismo
    # cobro, no tres cargos. Por eso se capturan por REFERENCIA y nunca por monto.
    # OJO: el cargo de MX$3.04 del 1-nov salio con metodo "Credito publicitario",
    # NO con la Mastercard 9535. NO se captura: no sale del saldo de ORAMI.
]

def sembrar_cargos_manuales():
    MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
    for rid, dia, mes, anio, monto in CARGOS_MANUALES:
        doc_id = "fb-" + rid
        dt = datetime(anio, mes, dia, 12, 0)
        orden = (dt - datetime(1899,12,30)).total_seconds()/86400.0
        if ya_archivado(doc_id, orden): continue
        ref_doc = db.collection("movimientos").document(doc_id)
        if ref_doc.get().exists: continue
        ref_doc.set({
            "tipo":"cargo","servicio":"Facebook","origen":"facebook",
            "monto":monto,"banco":"Facebook (Meta) - Recibo "+rid,
            "fecha":"%d-%s"%(dia,MESES[mes-1]),
            "fechaFull":"%d-%s-%d"%(dia,MESES[mes-1],anio),
            "hora":"12:00:00","recibo":rid,
            "orden":orden,"estado":"pendiente","capturadoManual":True
        })
        log("cargo Facebook capturado del administrador de Meta:", rid, monto)

# ---------- Procesar correo de ORAMI (xlsx) ----------
def parse_xlsx(data):
    ns = {'a':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    z = zipfile.ZipFile(io.BytesIO(data))
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        r = ET.fromstring(z.read('xl/sharedStrings.xml'))
        for si in r.findall('a:si', ns):
            shared.append(''.join(t.text or '' for t in si.findall('.//a:t', ns)))
    sheet = sorted([n for n in z.namelist() if n.startswith('xl/worksheets/sheet') and n.endswith('.xml')])[0]
    root = ET.fromstring(z.read(sheet))
    def ci(ref):
        L = ''.join(c for c in ref if c.isalpha()); idx=0
        for c in L: idx=idx*26+(ord(c)-64)
        return idx-1
    rows=[]
    for row in root.findall('.//a:row', ns):
        cells={}; mx=-1
        for c in row.findall('a:c', ns):
            v=c.find('a:v', ns); val=''
            if v is not None and v.text is not None:
                val = shared[int(v.text)] if c.get('t')=='s' else v.text
            k=ci(c.get('r')); cells[k]=val; mx=max(mx,k)
        rows.append([cells.get(i,'') for i in range(mx+1)])
    return rows

def servicio(d):
    d=d.upper()
    if 'SPEI RECIBIDO' in d: return 'Recarga (transferencia)'
    if 'FACEBK' in d or 'FACEBOOK' in d or 'METAPAY' in d: return 'Facebook'
    if 'SHOPIFY' in d: return 'Shopify'
    if 'ANTHROPIC' in d or 'CLAUDE' in d: return 'Claude (Anthropic)'
    if 'MICROSOFT' in d: return 'Microsoft'
    if 'MERCADOLIBRE' in d or 'MERPAGO' in d: return 'Mercado Libre'
    if 'RAILWAY' in d: return 'Railway'
    if 'ADOBE' in d: return 'Adobe'
    if 'MAILCHIMP' in d: return 'Mailchimp'
    return 'Otro'
def merchant(d):
    m=re.search(r'5161020004119535 (.+?) Tarjeta', d)
    return m.group(1).strip() if m else d[:50]

def casar_facebook(desc, monto, base, recibo):
    """Casa un cargo de Facebook del estado de cuenta de ORAMI con el recibo de Meta
    USANDO LA REFERENCIA (FACEBK *XXXXX en la descripcion), que es identica al
    'Reference number' del recibo de Meta -> el id del doc es fb-<ref>. Asi el cruce es
    100% confiable aunque varios cargos sean del mismo monto ($15,000). El monto YA NO se
    usa para emparejar (eso causaba duplicados).
    - Si ya existe fb-<ref> (recibo de Meta ya capturado): lo marca verificado por ORAMI.
    - Si NO existe (ORAMI llego antes que el recibo): crea el cargo bajo el id fb-<ref>
      para que el recibo posterior NO lo duplique (procesar_facebook ve que ya existe y se sale).
    Devuelve True si era un cargo FACEBK con referencia (manejado aqui); False si no la trae
    (p.ej. 'FACEBOOK MEXICO' o 'METAPAY' sin referencia -> sigue como cargo normal)."""
    m = re.search(r"FACEBK\s*\*?\s*([A-Z0-9]{6,})", (desc or "").upper())
    if not m:
        return False
    rid = m.group(1)
    ref_doc = db.collection("movimientos").document("fb-"+rid)
    snap = ref_doc.get()
    if snap.exists:
        if snap.to_dict().get("confirmadoOrami"):
            return "ya"   # ya estaba confirmado por ORAMI -> nada nuevo (no notificar)
        ref_doc.update({"estado":"verificada","reciboOrami":recibo,"confirmadoOrami":True})
        registrar_sello(recibo)
        log("cargo Facebook confirmado por ORAMI (ref %s):"%rid, recibo)
        return "nueva"
    else:
        if ya_archivado("fb-"+rid, base.get("orden")): return "ya"   # mes ya cerrado, no recrear
        nb = dict(base)
        nb.update({"tipo":"cargo","monto":monto,"banco":"FACEBK *"+rid,"servicio":"Facebook",
                   "origen":"orami","estado":"verificada","confirmadoOrami":True,
                   "reciboOrami":recibo,"refFb":rid})
        ref_doc.set(nb, merge=True)
        log("cargo Facebook creado desde ORAMI bajo id de referencia:", rid)
        return "nueva"

# CACHE de recibos de Meta para la corrida. Antes se consultaba la coleccion UNA VEZ POR CADA
# renglon de Facebook del reporte: ~20 renglones x ~25 recibos x 3 reportes x 96 corridas al dia
# = cientos de miles de lecturas = cuota gratis de Firestore reventada y la app sin datos.
# Ahora se consulta una sola vez por corrida y el cache se mantiene al dia a mano.
_FB_CACHE = None   # lista de [datos(dict mutable), referencia]

def _fb_docs():
    global _FB_CACHE
    if _FB_CACHE is None:
        _FB_CACHE = [[d.to_dict(), d.reference]
                     for d in db.collection("movimientos").where("origen","==","facebook").stream()]
    return _FB_CACHE

def _fb_cache_add(datos, ref):
    """Un recibo fb- recien creado entra al cache para que un renglon posterior del MISMO
    reporte no lo vuelva a crear ni lo case dos veces."""
    if _FB_CACHE is not None:
        _FB_CACHE.append([dict(datos), ref])

def casar_facebook_por_monto(monto, serial, recibo_orami):
    """Para cargos de Facebook que ORAMI reporta SIN referencia (descripcion 'FACEBOOK MEXICO'
    o 'METAPAY'): los casa con un recibo de Meta (fb-<ref>) PENDIENTE del MISMO monto exacto y
    fecha cercana. Solo toca recibos PENDIENTES: los ya confirmados por su propia referencia
    FACEBK no se tocan, asi NO se mezclan dos cargos distintos del mismo monto (p.ej. dos de
    $4,922.78, uno FACEBK y otro FACEBOOK MEXICO = dos cargos reales). Idempotente por reciboOrami."""
    # CANDADO (oct-2026): un cargo de ORAMI de un mes YA CERRADO no puede sellar un recibo
    # del mes en curso. Sin esto, la ventana de +-7 dias dejaba que un cargo de septiembre
    # "casara" con un recibo de Meta de octubre: el recibo quedaba sellado con el folio
    # equivocado y el folio bueno de ORAMI creaba despues un mov- DUPLICADO.
    # EXCEPCION (nov-2026): si el recibo candidato esta marcado 'arrastrado' SI se puede
    # sellar aunque el renglon de ORAMI sea de un mes cerrado. Un arrastrado es un
    # pendiente que ya venia de ese mes y que el cierre dejo pasar a proposito; nunca es
    # un recibo nuevo, asi que no hay riesgo de mezclar meses. Sin esta excepcion se
    # quedaban colgados PARA SIEMPRE los cargos que ORAMI reporta SIN referencia
    # (descripcion "FACEBOOK MEXICO S DE R" en vez de "FACEBK *<ref>"): paso con
    # fb-FS2DJFA9P4 (28-oct, 15,000), que ORAMI reporto el 29-oct ya con octubre cerrado.
    solo_arrastrados = bool(CORTE and serial < CORTE)
    try:
        fbs = _fb_docs()
    except Exception as e:
        log("query recibos fb fallo:", e); return False
    # idempotencia: un recibo de ORAMI confirma UN solo cargo. Se revisa el registro
    # persistente ANTES que los docs vivos, porque el cierre mensual archiva (y borra) los
    # ya sellados y sin el registro el recibo volveria a parecer libre.
    if str(recibo_orami).strip() in SELLOS_USADOS:
        return "ya"
    for m, _ref in fbs:
        if str(m.get("reciboOrami","")) == str(recibo_orami):
            return "ya"
    cand=[]
    for m, ref in fbs:
        if solo_arrastrados and not m.get("arrastrado"): continue
        if m.get("estado")=="pendiente" and abs(round(float(m.get("monto",0) or 0),2)-monto) < 0.01 and abs(float(m.get("orden",0))-serial) <= 7:
            cand.append((abs(float(m.get("orden",0))-serial), m, ref))
    if not cand: return False
    cand.sort(key=lambda x:x[0])
    _dist, m, ref = cand[0]
    sello = {"estado":"verificada","confirmadoOrami":True,"reciboOrami":str(recibo_orami)}
    ref.update(sello)
    m.update(sello)   # el cache queda al dia: este recibo ya no se puede casar otra vez
    registrar_sello(recibo_orami)
    log("cargo Facebook (sin ref) confirmado por ORAMI (monto+fecha):", monto, "recibo", recibo_orami)
    return "nueva"

# ---------- Reparacion puntual: duplicados de Facebook de octubre 2026 ----------
# Verificado contra la Actividad de pago de Meta Y el estado de cuenta de ORAMI: Meta
# cobro 3 veces (30-sep 5,385.11 / 2-oct 15,000 / 5-oct 15,000) y ORAMI reporto esos
# mismos 3 cargos. La app tenia 5 porque dos recibos quedaron sellados con el folio
# equivocado. Se corrigen los sellos y se borran los dos mov- duplicados.
SELLOS_CORREGIR = {                       # fb-<ref> : folio de ORAMI que le corresponde
    "fb-2BLUT8S9P4": "643832032326",      # Meta 2-oct  -> ORAMI 3-oct
    "fb-P2C4V8N9P4": "726220032326",      # Meta 5-oct  -> ORAMI 6-oct
    # Meta 28-oct 19:48 -> ORAMI 29-oct recibo 1670646032327. ORAMI lo describio
    # "FACEBOOK MEXICO S DE R" (sin la referencia FACEBK *FS2DJFA9P4), asi que no se
    # pudo casar por referencia, y el candado de fecha bloqueaba casarlo por monto
    # porque octubre ya estaba cerrado. Se sella a mano; la excepcion de 'arrastrado'
    # en casar_facebook_por_monto evita que vuelva a pasar.
    "fb-FS2DJFA9P4": "1670646032327",
}
DUPLICADOS_BORRAR = ["mov-643832032326", "mov-726220032326"]

# Movimientos mal creados que hay que BORRAR una sola vez. Idempotente: si ya no existe,
# no hace nada. No se vuelven a crear porque el blindaje de procesar_orami los corrige.
BORRAR_MAL_CREADOS = [
    # SPEI Recibido del 14-nov-2026 08:53 ($32,000, recarga de Paulo) que ORAMI exporto
    # con el importe en la columna de CARGOS y entro restando en vez de sumando.
    "mov-063239016255",
]

# Sellos FALSOS que hay que deshacer: el cargo vuelve a "pendiente" porque ORAMI en
# realidad nunca lo reporto. Idempotente: solo actua si el doc trae ese recibo.
DESELLAR = {                              # fb-<ref> : recibo que NO le correspondia
    # 1870727032326 ya habia confirmado fb-BPT8LGJ9P4. Al archivarse ese doc en el cierre
    # de noviembre, el mismo recibo volvio a sellar fb-D59UHFW9P4, que ORAMI nunca reporto.
    "fb-D59UHFW9P4": "1870727032326",
}

def deshacer_sellos_falsos():
    for doc_id, rec in DESELLAR.items():
        try:
            ref = db.collection("movimientos").document(doc_id)
            snap = ref.get()
            if not snap.exists: continue
            if str((snap.to_dict() or {}).get("reciboOrami","")).strip() != rec: continue
            ref.update({"estado": "pendiente",
                        "reciboOrami": firestore.DELETE_FIELD,
                        "confirmadoOrami": firestore.DELETE_FIELD})
            log("sello falso deshecho:", doc_id, "(recibo", rec + " era de otro cargo)")
        except Exception as e:
            log("no se pudo deshacer el sello de", doc_id, ":", e)

def borrar_mal_creados():
    for doc_id in BORRAR_MAL_CREADOS:
        try:
            ref = db.collection("movimientos").document(doc_id)
            if ref.get().exists:
                ref.delete(); log("movimiento mal creado borrado:", doc_id)
        except Exception as e:
            log("no se pudo borrar", doc_id, ":", e)

def reparar_duplicados_oct2026():
    for doc_id, rec in SELLOS_CORREGIR.items():
        try:
            ref = db.collection("movimientos").document(doc_id)
            snap = ref.get()
            if snap.exists and str(snap.to_dict().get("reciboOrami","")) != rec:
                ref.update({"reciboOrami": rec, "estado": "verificada", "confirmadoOrami": True})
                log("sello corregido:", doc_id, "->", rec)
        except Exception as e:
            log("no se pudo corregir el sello de", doc_id, e)
    for doc_id in DUPLICADOS_BORRAR:
        try:
            ref = db.collection("movimientos").document(doc_id)
            if ref.get().exists:
                ref.delete(); log("duplicado de Facebook borrado:", doc_id)
        except Exception as e:
            log("no se pudo borrar", doc_id, e)

# ---------- Ajuste de saldo contra ORAMI (12-oct-2026) ----------
# Reconciliacion COMPLETA contra los estados de cuenta de ORAMI de jun/jul/ago/sep/oct:
# septiembre y octubre cuadran al centavo movimiento por movimiento, pero el saldo
# arrastraba una diferencia historica de 5,834.28 anterior a septiembre: el saldo inicial
# que se fijo el 30-jun (23,833.71) quedo mal; con los movimientos de ORAMI el real era
# ~36,017.56. ORAMI, que es quien tiene el dinero, reporta 16,909.99 al 12-oct-2026.
# Se ajusta el saldo inicial de octubre una SOLA vez (marca ajusteAplicado en config).
# 19-oct-2026: se REEMPLAZA el ajuste del 13-oct (estaba anclado en un saldo que creimos
# reportado por ORAMI y resulto ser el calculo de su hoja, antes de entenderlo). Ancla
# definitiva = la hoja de control de ORAMI "ARCHIVO FACEBOOK.xlsx", celda K5 = C120-F459:
#   recargas netas acumuladas 6,617,803.76 - cargos acumulados 6,610,718.24 = 7,085.52
# Es una suma COMPLETA desde el inicio de la relacion, sin saldo inicial estimado (que es
# justo de donde venia el error de la app: el inicial de jun-2026 se estimo). Los
# movimientos de la app ya estan verificados contra el estado de cuenta de ORAMI.
AJUSTE_ID = "2026-10-19-orami-hoja"
AJUSTE_SALDO_INICIAL = 47471.96          # deja el saldo de octubre en 7,085.52

def aplicar_ajuste_saldo():
    ref = db.collection("config").document("cierre")
    snap = ref.get()
    if not snap.exists: return
    cfg = snap.to_dict()
    if cfg.get("ajusteAplicado") == AJUSTE_ID: return      # ya se aplico
    if cfg.get("mesActual") != "2026-10": return           # solo aplica a octubre
    ref.update({"saldoInicial": AJUSTE_SALDO_INICIAL,
                "ajusteAplicado": AJUSTE_ID,
                "ajusteNota": "Ajuste contra la hoja de control de ORAMI al 19-oct-2026 (K5 = C120-F459 = 7,085.52). Reemplaza el ajuste del 13-oct."})
    log("ajuste de saldo aplicado. saldo inicial de octubre ->", AJUSTE_SALDO_INICIAL)

# ---------- Correccion: el cargo de Google quedo restado dos veces (3-nov-2026) ----------
# El 19-oct se anclo el saldo de la app a la cifra de ORAMI (7,085.52), que YA traia restado
# su RETENIDO de 15,397.25 = Facebook 15,000 + Google 395.00 (los dos se postearon el 20-oct).
# El Facebook ya existia en la app como recibo pendiente y el motor lo CASO sin duplicar; el
# Google no tiene recibo directo, asi que cuando llego el renglon de ORAMI se creo
# mov-1090786032326 NUEVO -> ese cargo quedo restado DOS VECES.
# Se corrigio en el cierre? NO: el cierre arrastra la cifra que calcula la app, no la de ORAMI,
# asi que el error paso intacto a noviembre. Aqui se devuelven los 394.97.
# 5,755.66 + 394.97 = 6,150.63, que es exactamente lo que reportaba la hoja de ORAMI al 27-oct.
# LECCION: no anclar el saldo a la cifra de ORAMI mientras haya RETENIDO vivo sin desglosar,
# porque los cargos retenidos que la app todavia no tiene se acaban restando dos veces.
CORRECCION_ID = "2026-11-03-google-doble"
CORRECCION_MES = "2026-11"
CORRECCION_SALDO_INICIAL = 6150.63       # era 5,755.66

def aplicar_correccion_google():
    ref = db.collection("config").document("cierre")
    snap = ref.get()
    if not snap.exists: return
    cfg = snap.to_dict()
    if cfg.get("correccionAplicada") == CORRECCION_ID: return   # ya se aplico
    if cfg.get("mesActual") != CORRECCION_MES: return           # solo aplica a noviembre
    ref.update({"saldoInicial": CORRECCION_SALDO_INICIAL,
                "correccionAplicada": CORRECCION_ID,
                "correccionNota": "Devuelve $394.97: el cargo de Google del 20-oct (mov-1090786032326) quedo restado dos veces porque el ancla del 19-oct ya lo traia dentro del retenido de ORAMI."})
    log("correccion Google aplicada. saldo inicial de noviembre ->", CORRECCION_SALDO_INICIAL)

def casar_recarga(monto, serial, recibo_orami):
    """Casa un 'SPEI Recibido' del reporte de ORAMI con una recarga del banco.
    BBVA no manda clave de rastreo -> se empareja por monto bruto + fecha cercana.
    IDEMPOTENTE: sella la recarga casada con el recibo de ORAMI; si el reporte se
    REPROCESA (ORAMI lo reenvia o el motor corre otra vez), reconoce que esa linea ya
    se caso y NO crea un duplicado. Devuelve True si la linea ya quedo manejada."""
    try:
        abonos = list(db.collection("movimientos").where("tipo","==","abono").stream())
    except Exception as e:
        log("query recargas fallo:", e); return False
    # 1) idempotencia: ya hay una recarga sellada con este mismo recibo de ORAMI -> no dupliques
    for d in abonos:
        if str(d.to_dict().get("reciboOrami","")) == str(recibo_orami):
            return "ya"
    # 2) casar por monto + fecha una recarga PENDIENTE, o una recarga del banco (BBVA, con
    #    folioBanco) que haya quedado verificada SIN sellar -> asi el reproceso no la duplica.
    cand=[]
    for d in abonos:
        m=d.to_dict()
        sellada = str(m.get("reciboOrami","")).strip()
        disponible = (m.get("estado")=="pendiente") or (m.get("folioBanco") and not sellada)
        if disponible and abs(round(float(m.get("transferencia",0) or 0),2)-monto) < 0.01 and abs(float(m.get("orden",0))-serial) <= 6:
            cand.append((abs(float(m.get("orden",0))-serial), d))
    if not cand: return False
    cand.sort(key=lambda x:x[0])
    cand[0][1].reference.update({"estado":"verificada","reciboOrami":str(recibo_orami)})
    log("recarga confirmada por ORAMI (monto+fecha):", monto, "recibo", recibo_orami)
    return "nueva"

def dedup_recargas():
    """Red de seguridad: si una recarga del banco (rec-, con folioBanco/comprobante) y un
    'SPEI recibido' de ORAMI (mov-) quedaron como DOS docs del mismo monto y dia (p.ej.
    porque el monto estuvo mal leido cuando llego el reporte), los fusiona: sella el rec-
    con el recibo de ORAMI, lo marca verificada y borra el mov-. Se emparejan 1 a 1
    (zip), asi dos transferencias reales del mismo monto/dia no se pierden."""
    try:
        abonos = list(db.collection("movimientos").where("tipo","==","abono").stream())
    except Exception as e:
        log("dedup: query fallo:", e); return
    grupos = {}
    for d in abonos:
        m = d.to_dict()
        key = (round(float(m.get("transferencia",0) or 0),2), str(m.get("fechaFull")))
        grupos.setdefault(key, []).append(d)
    for key, g in grupos.items():
        if len(g) < 2: continue
        bancos = [d for d in g if d.to_dict().get("folioBanco") or d.to_dict().get("comprobante")]
        movs   = [d for d in g if d.id.startswith("mov-") and not d.to_dict().get("folioBanco")]
        for b, mv in zip(bancos, movs):
            rec_orami = str(mv.to_dict().get("recibo",""))
            b.reference.update({"estado":"verificada","reciboOrami":rec_orami})
            mv.reference.delete()
            log("dedup: recarga duplicada fusionada — conservo %s, borro %s (reciboOrami=%s)" % (b.id, mv.id, rec_orami))

def procesar_orami(data):
    rows = parse_xlsx(data)
    MESES = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic']
    nuevos=0; verif=0; verif_fb=0
    for r in rows:
        if not r or not str(r[0]).strip().isdigit(): continue
        serial=float(r[1]); dt=datetime(1899,12,30)+timedelta(days=serial)
        desc=r[4] if len(r)>4 else ''; cargo=r[5] if len(r)>5 else ''; abono=r[6] if len(r)>6 else ''
        # BLINDAJE: ORAMI a veces exporta un "SPEI Recibido" (una recarga de Paulo, dinero
        # que ENTRA) con el importe en la columna de CARGOS. Tomarlo al pie de la letra
        # RESTA el dinero en vez de sumarlo. Paso el 14-nov-2026: el SPEI de las 08:53 por
        # $32,000 entro como mov-063239016255 tipo "cargo" y dejo el saldo $32,000 abajo.
        # Una recarga NUNCA es un cargo, venga en la columna que venga.
        if cargo not in ('', None) and re.search(r'SPEI\s+Recibido', str(desc), re.I):
            log("SPEI Recibido con importe en la columna de cargos; se trata como abono:",
                str(r[3]) if len(r) > 3 else '')
            abono = cargo; cargo = ''
        recibo=str(r[3]) if len(r)>3 else ''
        base={"orden":serial,"servicio":servicio(desc),
              "fecha":"%d-%s"%(dt.day,MESES[dt.month-1]),
              "fechaFull":"%d-%s-%d"%(dt.day,MESES[dt.month-1],dt.year),
              "hora":(datetime(1899,12,30)+timedelta(days=float(r[2]))).strftime("%H:%M:%S") if len(r)>2 and r[2] else dt.strftime("%H:%M:%S"),
              "recibo":recibo}
        if cargo not in ('',None):
            monto=round(float(cargo),2)
            if servicio(desc)=='Facebook':
                # 1) casar por referencia FACEBK *xxx (lo mas confiable)
                r = casar_facebook(desc, monto, base, recibo)
                if r:
                    if r=="nueva": verif_fb+=1
                    continue
                # 2) sin referencia (FACEBOOK MEXICO / METAPAY): casar un recibo fb PENDIENTE por monto
                r = casar_facebook_por_monto(monto, serial, recibo)
                if r:
                    if r=="nueva": verif_fb+=1
                    continue
            doc_id="mov-"+recibo
            # Un cargo que no es de Facebook solo entra por aqui y siempre con este mismo
            # id, asi que basta la lista de archivados: la capa de fecha solo lo perderia
            # si el reporte de ORAMI llego despues del cierre.
            if ya_archivado(doc_id, serial, solo_por_id=(servicio(desc)!='Facebook')): continue
            ref = db.collection("movimientos").document(doc_id)
            snap = ref.get()
            base.update({"tipo":"cargo","monto":monto,"banco":merchant(desc),"estado":"verificada","origen":"orami"})
            if CORTE and serial < CORTE:
                # Llego tarde: su fecha es de un mes ya cerrado pero NUNCA se conto. Se marca
                # arrastrado para que la limpieza anti-resurreccion no lo borre; se archivara
                # en el proximo cierre.
                base["arrastrado"] = True
            if snap.exists:
                # Ya esta y no cambio nada -> NO se reescribe (ahorra escrituras de cuota)
                viejo = snap.to_dict() or {}
                if all(viejo.get(k) == v for k, v in base.items()): continue
            else:
                nuevos+=1
            ref.set(base, merge=True)
        elif abono not in ('',None):
            montoab=round(float(abono),2); hecho=False
            # 1) Banorte: casar por Clave de Rastreo (si viene en la descripcion)
            cve = re.search(r'Clave de Rastreo:\s*([A-Z0-9]+)', desc)
            if cve:
                rec = db.collection("movimientos").document("rec-"+cve.group(1))
                snap = rec.get()
                if snap.exists:
                    if snap.to_dict().get("estado")!="verificada": verif+=1   # solo cuenta si cambia
                    rec.update({"estado":"verificada"}); hecho=True
            # 2) BBVA (sin clave): casar por monto bruto + fecha (idempotente por recibo de ORAMI)
            if not hecho:
                r = casar_recarga(montoab, serial, recibo)
                if r:
                    if r=="nueva": verif+=1
                    hecho=True
            # 3) Si no caso con ninguna recarga del banco, crear el abono desde ORAMI
            if not hecho:
                doc_id="mov-"+recibo
                if ya_archivado(doc_id, serial): continue
                ref = db.collection("movimientos").document(doc_id)
                snap = ref.get()
                base.update({"tipo":"abono","transferencia":montoab,"banco":"SPEI recibido","estado":"verificada"})
                if snap.exists:
                    viejo = snap.to_dict() or {}
                    if all(viejo.get(k) == v for k, v in base.items()): continue
                else:
                    nuevos+=1
                ref.set(base, merge=True)
    log(f"ORAMI procesado: {nuevos} movimientos, {verif} recargas verificadas, {verif_fb} cargos Facebook confirmados")
    # Notificar SOLO si hubo algo nuevo (el reporte se reprocesa cada corrida por el escaneo
    # de 7 dias; sin este candado mandaria un push repetido en cada corrida).
    if nuevos or verif or verif_fb:
        extra = f" y {verif_fb} cargos de Facebook confirmados" if verif_fb else ""
        enviar_push("Estado de cuenta de ORAMI",
                    f"Llegó el reporte de ORAMI: {nuevos} movimientos y {verif} recargas verificadas{extra}.")

# ---------- Main ----------
def main():
    # 0) Cierre mensual (solo actua si ya cambio el mes). Si falla (p.ej. el correo del
    #    respaldo), NO se borra nada y se reintenta en la siguiente corrida.
    try:
        cfg_c = cierre_mensual()
        try:
            db.collection("tokens").document("zdebug_cierre").set({
                "ts": ahora_mx().strftime("%Y-%m-%d %H:%M:%S"), "ok": True,
                "mesActual": cfg_c.get("mesActual",""), "saldoInicial": cfg_c.get("saldoInicial",0)})
        except Exception: pass
    except Exception as e:
        log("cierre mensual fallo (se reintenta en la proxima corrida):", e)
        try:
            db.collection("tokens").document("zdebug_cierre").set({
                "ts": ahora_mx().strftime("%Y-%m-%d %H:%M:%S"), "ok": False, "error": str(e)[:400]})
        except Exception: pass
    cargar_archivados()   # ids de meses cerrados: jamas se re-crean
    cargar_corte()        # fecha de corte: nada anterior al mes en curso se re-crea
    cargar_procesados()   # huellas de reportes ya procesados: no se reprocesan (cuota)
    cargar_sellos_usados()   # recibos de ORAMI ya usados: no pueden sellar dos cargos
    try:
        sembrar_cargos_manuales()   # cargos tomados del administrador de Meta (idempotente)
    except Exception as e:
        log("sembrar cargos manuales fallo:", e)
    try:
        reparar_duplicados_oct2026()   # corrige sellos y borra los 2 duplicados (idempotente)
    except Exception as e:
        log("reparacion de duplicados fallo:", e)
    try:
        borrar_mal_creados()           # quita movimientos creados con el tipo equivocado
    except Exception as e:
        log("borrado de mal creados fallo:", e)
    try:
        deshacer_sellos_falsos()       # regresa a pendiente lo que ORAMI nunca confirmo
    except Exception as e:
        log("deshacer sellos falsos fallo:", e)
    try:
        aplicar_ajuste_saldo()         # empata el saldo con ORAMI (una sola vez)
    except Exception as e:
        log("ajuste de saldo fallo:", e)
    try:
        aplicar_correccion_google()    # devuelve los 394.97 del Google doble (una sola vez)
    except Exception as e:
        log("correccion Google fallo:", e)
    # Conexion IMAP con REINTENTOS: si el servidor de correo tiene un bache momentaneo
    # (no responde), se reintenta en vez de tumbar toda la corrida. Solo falla de verdad
    # si el correo esta caido en los 3 intentos.
    ctx = ssl.create_default_context()
    M = None
    for intento in range(3):
        try:
            M = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=ctx, timeout=45)
            M.login(IMAP_USER, IMAP_PASS)
            M.select("INBOX")
            break
        except Exception as e:
            log("conexion IMAP fallo (intento %d/3): %s" % (intento+1, e))
            try:
                if M: M.logout()
            except Exception: pass
            M = None
            if intento < 2:
                import time as _t; _t.sleep(15)
    if M is None:
        log("no se pudo conectar al correo tras 3 intentos; se reintenta en la proxima corrida")
        return
    try:
        typ, data = M.uid('search', None, "UNSEEN")   # UID: estable aunque Outlook mueva correos
        ids = list(data[0].split())
    except Exception as e:
        log("busqueda de no-leidos fallo (se reintenta la proxima corrida):", e)
        try: M.logout()
        except Exception: pass
        return
    # Latido/salud: cuando corrio y cuantos correos vio (se guarda en tokens/zdebug_motor).
    dbg = {"ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "unseen": len(ids), "scan": {}}
    # Ademas: correos del BANCO y de ORAMI de los ultimos 7 dias AUNQUE ya esten leidos
    # (Outlook los marca leidos con la vista previa antes de que el motor los alcance).
    # Reprocesar es idempotente (rec-<folio>/rec-<clave>/mov-<recibo>/fb-<ref>), no duplica.
    # 'jgortizm' = quien manda el estado de cuenta de ORAMI (reportes xlsx).
    seen_set = set(ids)
    since = (datetime.now() - timedelta(days=3)).strftime("%d-%b-%Y")   # 3 dias basta (reportes ORAMI son acumulativos)
    # "facebook.com" cubre el remitente REAL de los recibos
    # (noreply@business-updates.facebook.com) y tambien facebookmail.com
    for addr in ("bbva.mx", "banorte", "jgortizm", "facebook.com"):
        try:
            typ, d = M.uid('search', None, 'FROM', addr, 'SINCE', since)
            hits = d[0].split()
            dbg["scan"][addr] = len(hits)
            for n in hits:
                if n not in seen_set:
                    ids.append(n); seen_set.add(n)
            # De Meta guardamos ademas el ENCABEZADO de cada correo: un recibo cuya
            # referencia ya esta capturada a mano se ignora en silencio, asi que el
            # contador solo no permite distinguir "llego recibo" de "llego aviso".
            if addr == "facebook.com":
                metas = []
                for n in hits[-6:]:
                    try:
                        typ, dh = M.uid('fetch', n, '(BODY.PEEK[HEADER.FIELDS (FROM DATE SUBJECT)])')
                        if not dh or not dh[0]: continue
                        hh = email.message_from_bytes(dh[0][1])
                        metas.append("%s | %s | %s" % (decode(hh.get("Date",""))[:31],
                                     decode(hh.get("From",""))[:45], decode(hh.get("Subject",""))[:60]))
                    except Exception: pass
                dbg["meta_correos"] = metas
            # De ORAMI igual: el contador solo no distingue "llego el reporte" de "llego
            # un correo sin adjunto" ni de "es el MISMO archivo que ya se proceso" (el
            # candado de huella lo salta en silencio). Aqui se ve fecha, asunto, si trae
            # xlsx y si esa huella ya estaba procesada.
            if addr == "jgortizm":
                oramis = []
                for n in hits[-8:]:
                    try:
                        typ, dm = M.uid('fetch', n, '(RFC822)')
                        if not dm or not dm[0]: continue
                        mm = email.message_from_bytes(dm[0][1])
                        adj = get_xlsx_attachment(mm)
                        if adj is None:
                            est = "SIN xlsx"
                        else:
                            h = hashlib.sha1(adj).hexdigest()
                            est = ("xlsx ya procesado" if h in PROCESADOS else "xlsx NUEVO") + " " + h[:8]
                        oramis.append("%s | %s | %s" % (decode(mm.get("Date",""))[:31],
                                      decode(mm.get("Subject",""))[:45], est))
                    except Exception as e:
                        oramis.append("error al leer: %s" % str(e)[:60])
                dbg["orami_correos"] = oramis
        except Exception as e:
            dbg["scan"][addr] = "err"
            log("busqueda de correos recientes fallo:", e)
    # Recibos de Meta/Facebook: por ASUNTO ("receipt"), porque llegan reenviados (el remitente
    # cambia al de quien reenvia). Idempotente por fb-<ref>, no duplica.
    try:
        typ, d = M.uid('search', None, 'SUBJECT', 'receipt', 'SINCE', since)
        hits = d[0].split()
        dbg["scan"]["receipt"] = len(hits)
        recs = []
        for n in hits[-6:]:
            try:
                typ, dh = M.uid('fetch', n, '(BODY.PEEK[HEADER.FIELDS (FROM DATE SUBJECT)])')
                if not dh or not dh[0]: continue
                hh = email.message_from_bytes(dh[0][1])
                recs.append("%s | %s | %s" % (decode(hh.get("Date",""))[:31],
                            decode(hh.get("From",""))[:45], decode(hh.get("Subject",""))[:60]))
            except Exception: pass
        dbg["receipt_correos"] = recs
        for n in hits:
            if n not in seen_set:
                ids.append(n); seen_set.add(n)
    except Exception as e:
        dbg["scan"]["receipt"] = "err"
        log("busqueda de recibos por asunto fallo:", e)
    log(f"correos a revisar: {len(ids)}")
    for num in ids:
        try:
            typ, d = M.uid('fetch', num, "(RFC822)")   # UID: estable aunque Outlook mueva correos
            if not d or not d[0]:
                log("fetch vacio, se omite:", num); continue
            msg = email.message_from_bytes(d[0][1])
            frm = decode(msg.get("From","")).lower()
            subj = decode(msg.get("Subject",""))
            log("correo de:", frm, "| asunto:", subj)
            xlsx = get_xlsx_attachment(msg)
            body = get_body(msg)
            es_bbva = ("bbva" in frm) or ("interbancaria" in subj.lower())
            es_banorte = ("banorte" in frm) or ("transferencia" in subj.lower() and "spei" in subj.lower())
            if es_bbva:
                procesar_bbva(body)
                # Reenviar a ORAMI con REINTENTO: se marca reenviadoOrami en la recarga solo
                # cuando el envio sale bien; mientras no, se reintenta en cada corrida.
                mfol = re.search(r"Folio Internet\s*:?\s*(\d+)", body)
                if mfol:
                    rdoc = db.collection("movimientos").document("rec-" + mfol.group(1))
                    rsnap = rdoc.get()
                    if rsnap.exists and not rsnap.to_dict().get("reenviadoOrami"):
                        datos = parse_bbva(body)
                        if datos and reenviar_aviso(REENVIO_BBVA, datos) is True:
                            rdoc.update({"reenviadoOrami": True})
            elif es_banorte:
                procesar_banco(body)
            elif xlsx is not None:
                huella = hashlib.sha1(xlsx).hexdigest()
                if huella in PROCESADOS and not toca_reprocesar(huella):
                    log("reporte de ORAMI ya procesado (misma huella), se omite")
                else:
                    procesar_orami(xlsx)
                    marcar_procesado(huella)   # solo si termino bien
            elif "facebook.com" in frm or es_facebook(subj, body):
                procesar_facebook(body)
            else:
                log("correo no reconocido, se ignora")
        except Exception as e:
            log("ERROR con un correo (se omite, NO tumba la corrida):", e)
        try:
            M.uid('store', num, "+FLAGS", "\\Seen")
        except Exception as e:
            log("no se pudo marcar leido:", e)
    try:
        dedup_recargas()      # red de seguridad contra recargas dobles
        limpiar_resucitados() # red de seguridad contra movimientos de meses ya cerrados
    except Exception as e:
        log("dedup fallo:", e)
    try:
        db.collection("tokens").document("zdebug_motor").set(dbg)
    except Exception as e:
        log("no se pudo escribir debug:", e)
    try:
        M.logout()
    except Exception as e:
        log("logout fallo:", e)
    log("listo")

if __name__ == "__main__":
    main()
