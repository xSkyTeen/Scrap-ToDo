import os
import re
import sys
import msal
import requests
from datetime import datetime

# ---------- CONFIG ----------
CLIENT_ID = os.getenv("CLIENT_ID", "f7b10369-96d3-4a79-a7b6-1ebac4232def")
AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Tasks.ReadWrite", "User.Read"]
CACHE_FILE = "token_cache.bin"

BASE_AV = "https://aulavirtual2.unap.edu.pe"
URL_CURSOS = f"{BASE_AV}/web/user/info/system/courseinrole"
GRAPH = "https://graph.microsoft.com/v1.0"
TIMEOUT = 30


# ---------- MICROSOFT ----------
def login_microsoft():
    cache = msal.SerializableTokenCache()
    raw = os.getenv("MS_TOKEN_CACHE")
    if raw:
        cache.deserialize(raw)
    elif os.path.exists(CACHE_FILE):
        with open(CACHE_FILE) as f:
            cache.deserialize(f.read())
    else:
        sys.exit("🚨 No hay MS_TOKEN_CACHE ni token_cache.bin. Ejecuta login_inicial.py una vez.")

    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)
    accounts = app.get_accounts()
    result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None

    if not result or "access_token" not in result:
        sys.exit(f"🚨 No se pudo renovar el token de Microsoft: {result}")

    # Guardamos SIEMPRE la caché para que el workflow actualice el secret
    with open(CACHE_FILE, "w") as f:
        f.write(cache.serialize())

    print("✅ Login Microsoft Graph exitoso")
    return result["access_token"]


# ---------- AULA VIRTUAL ----------
def obtener_cursos(session):
    r = session.get(URL_CURSOS, timeout=TIMEOUT)
    try:
        return r.json()
    except ValueError:
        return None  # nos mandó al login


def login_aula_virtual(session):
    """Login con usuario/contraseña. Ajusta AV_LOGIN_URL y los nombres de campos."""
    login_url = os.environ["AV_LOGIN_URL"]
    user_field = os.getenv("AV_USER_FIELD", "username")
    pass_field = os.getenv("AV_PASS_FIELD", "password")

    # Recoge campos ocultos (tokens CSRF, etc.) del formulario
    page = session.get(login_url, timeout=TIMEOUT)
    payload = {}
    for tag in re.findall(r"<input[^>]+type=[\"']hidden[\"'][^>]*>", page.text, re.I):
        n = re.search(r"name=[\"']([^\"']+)", tag)
        v = re.search(r"value=[\"']([^\"']*)", tag)
        if n:
            payload[n.group(1)] = v.group(1) if v else ""

    payload[user_field] = os.environ["AV_USER"]
    payload[pass_field] = os.environ["AV_PASS"]
    session.post(login_url, data=payload, timeout=TIMEOUT, allow_redirects=True)


def abrir_sesion_aula():
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0"})

    cookie = os.getenv("AULA_VIRTUAL_COOKIE", "").strip()
    if cookie:
        session.headers.update({"Cookie": cookie})

    cursos = obtener_cursos(session)
    if cursos is None and os.getenv("AV_USER") and os.getenv("AV_PASS"):
        print("🔐 Sesión no válida, iniciando sesión con usuario y contraseña...")
        session.headers.pop("Cookie", None)
        login_aula_virtual(session)
        cursos = obtener_cursos(session)

    if cursos is None:
        sys.exit("🚨 No se pudo entrar al Aula Virtual (revisa AV_LOGIN_URL, campos, usuario/clave o si hay captcha).")

    print(f"✅ Cursos encontrados: {len(cursos)}")
    return session, cursos


# ---------- UTILS ----------
def limpiar_html(html_text):
    if not html_text:
        return ""
    texto = re.sub(r"</p>|<br\s*/?>", "\n", html_text)
    return re.sub(r"<[^>]+>", "", texto).strip()


def formatear_fecha(fecha_str):
    try:
        return datetime.strptime(fecha_str, "%d/%m/%Y %H:%M").strftime("%Y-%m-%dT%H:%M:00")
    except (ValueError, TypeError):
        return None


def get_json(session, url):
    try:
        r = session.get(url, timeout=TIMEOUT)
        return r.json() if r.status_code == 200 else []
    except ValueError:
        return []


def graph_get_all(url, headers):
    """Sigue la paginación de Graph (por defecto solo devuelve ~10 items)."""
    items = []
    while url:
        r = requests.get(url, headers=headers, timeout=TIMEOUT)
        r.raise_for_status()
        data = r.json()
        items += data.get("value", [])
        url = data.get("@odata.nextLink")
    return items


def crear_tarea(url_tasks, headers, titulo, cuerpo, fecha_limite):
    body = {"title": titulo, "body": {"content": cuerpo, "contentType": "text"}}
    due = formatear_fecha(fecha_limite)
    if due:
        body["dueDateTime"] = {"dateTime": due, "timeZone": "America/Lima"}
    r = requests.post(url_tasks, headers=headers, json=body, timeout=TIMEOUT)
    if r.status_code != 201:
        print(f"   ⚠️ Falló '{titulo}': {r.status_code} {r.text[:150]}")
        return False
    print(f"   🔹 Agregado: {titulo}")
    return True


# ---------- MAIN ----------
def main():
    token = login_microsoft()
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    session, cursos = abrir_sesion_aula()

    url_lists = f"{GRAPH}/me/todo/lists"
    mapa_listas = {l["displayName"]: l["id"] for l in graph_get_all(url_lists, headers)}
    errores = 0

    for curso in cursos:
        nombre = curso["name"].strip()
        section_id = curso["sectionId"]

        if nombre not in mapa_listas:
            r = requests.post(url_lists, headers=headers, json={"displayName": nombre}, timeout=TIMEOUT)
            r.raise_for_status()
            mapa_listas[nombre] = r.json()["id"]
            print(f"\n📚 {nombre} (lista creada)")
        else:
            print(f"\n📚 {nombre}")

        url_tasks = f"{GRAPH}/me/todo/lists/{mapa_listas[nombre]}/tasks"
        existentes = {t["title"] for t in graph_get_all(f"{url_tasks}?$top=100", headers)}

        for foro in get_json(session, f"{BASE_AV}/web/forum/list?s={section_id}"):
            titulo = f"📢 {foro['name']}"
            if titulo in existentes:
                continue
            cuerpo = f"📖 Curso: {nombre}\n📌 Unidad: {foro['unidadName']}\n⏰ Límite: {foro['dateEndView']}"
            errores += not crear_tarea(url_tasks, headers, titulo, cuerpo, foro["dateEndView"])

        for tarea in get_json(session, f"{BASE_AV}/web/homework/list?s={section_id}"):
            titulo = f"📝 {tarea['title']}"
            if titulo in existentes:
                continue
            detalle = limpiar_html(tarea.get("description") or "Sin descripción.")
            cuerpo = (f"📖 Curso: {nombre}\n📌 Unidad: {tarea['unidad']}\n"
                      f"⏰ Límite: {tarea['dateEnd']}\n---\n{detalle}")
            errores += not crear_tarea(url_tasks, headers, titulo, cuerpo, tarea["dateEnd"])

    print("\n🔥 SINCRONIZACIÓN FINALIZADA")
    if errores:
        sys.exit(1)


if __name__ == "__main__":
    main()
