"""
Reporte FEN · RESPALDO con el mensaje de WhatsApp
=================================================
Para los días en que no hay acceso al Observatorio Pacífico (API restringida).
Todo el clima sale del Reporte Fenomenológico Nacional que llega por WhatsApp, pegado en
mensaje_whatsapp.txt; lo de Pacífico (agencias, colaboradores, confirmaciones) va en el mismo txt.

  • No consulta la API del Observatorio.
  • Mapa: se arma con el txt. El color sale de la lista "Departamentos bajo aviso de lluvias" (nivel rojo /
    naranja / amarillo del aviso del SENAMHI) y los íconos de quebrada salen de los hechos del txt
    (quebradas activadas y huaicos). Si en la carpeta hay un snapshot.json DE HOY, se usa ese.
    Sin lista de avisos en el txt, el reporte sale sin mapa.
  • Guarda el PPT y el PNG donde diga configuracion.txt (OneDrive) y deja el envío para Power Automate,
    igual que "generar reporte observatorio.py".

Uso:  python "generar reporte whatsapp.py"            (usa mensaje_whatsapp.txt)
Necesita en la misma carpeta: "generar reporte fen.py".
"""
import importlib.util
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone

VERSION_WSP = "2026-12-01c (respaldo WhatsApp: mensaje completo + complemento opcional)"
CARPETA = os.path.dirname(os.path.abspath(__file__))
LIMA = timezone(timedelta(hours=-5))


def _cargar(nombre_archivo, alias):
    ruta = os.path.join(CARPETA, nombre_archivo)
    if not os.path.exists(ruta):
        sys.exit(f"Falta '{nombre_archivo}' junto a este script ({CARPETA}).")
    spec = importlib.util.spec_from_file_location(alias, ruta)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


base = _cargar("generar reporte fen.py", "reporte_fen_base")
_DATOS = {}          # lo leído del txt (lo usa el mapa)


def radar_sin_api(carpetas):
    """No llama a la API. Usa snapshot.json solo si es de hoy; si no, el reporte sale sin mapa."""
    hoy = datetime.now(LIMA).strftime("%Y-%m-%d")
    for c in carpetas:
        ruta = os.path.join(c or "", "snapshot.json")
        if not os.path.exists(ruta):
            continue
        try:
            with open(ruta, encoding="utf-8") as f:
                datos = json.load(f)
            at = datetime.fromisoformat((datos.get("at") or "").replace("Z", "+00:00")).astimezone(LIMA)
        except Exception:                                   # noqa: BLE001
            continue
        if at.strftime("%Y-%m-%d") == hoy:
            return datos, f"snapshot.json de hoy ({ruta})"
        break
    return mapa_desde_txt()


def mapa_desde_txt():
    """Arma, con lo del txt, los mismos datos que el mapa toma del Observatorio:
    nivel de lluvias por departamento (lista 'bajo aviso') y quebradas/huaicos reportados (solo ícono)."""
    d = _DATOS
    niveles = d.get("aviso_lluvias") or {}
    if not niveles:
        return None, ("modo respaldo: el txt no trae la lista 'Departamentos bajo aviso de lluvias' "
                      "(ni hay snapshot.json de hoy); el reporte sale sin mapa")
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", d.get("fecha") or "")
    dia = f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else datetime.now(LIMA).strftime("%Y-%m-%d")
    # las sedes toman el nivel del departamento (el txt no trae provincias)
    provs = {}
    for ciudad, prov in base.PROV_SEDE.items():
        dep = base.CIUDAD_DEPTO.get(ciudad, prov)
        provs.setdefault(base._sin_tildes(dep), []).append(prov)
    num = d.get("aviso_lluvias_num")
    filas = [{"eventIds": ["lluvias"], "jornada": dia, "nivel": nv, "departamentos": [dep],
              "provincias": provs.get(base._sin_tildes(dep), []), "numero_aviso": num}
             for dep, nv in niveles.items()]
    datos = {"at": datetime.now(LIMA).isoformat(), "sources": {"senamhi": {"rows": filas}, "indeci": {}},
             "datasets": {}}
    print(f"  Mapa armado con el txt: {len(niveles)} dptos bajo aviso de lluvias"
          + (f" · quebradas/huaicos en {', '.join(d.get('quebradas_hechos') or [])}" if d.get("quebradas_hechos") else ""))
    return datos, "lista del txt (modo respaldo)"


def ordenar_oleaje(d):
    """El aviso de la DHN con su etiqueta y primero; el resto, tal cual."""
    ol = []
    for it in d.get("oleaje") or []:
        if re.match(r"aviso especial de oleaje", it, re.I):
            it = "Litoral: " + re.sub(r"(N\.?\s*°\s*[\d-]+)", r"\1 de la DHN", it, count=1) \
                if "DHN" not in it else "Litoral: " + it
            it = re.sub(r"\bvigente hasta el (?:lunes|martes|miércoles|jueves|viernes|sábado|domingo)\s+", "vigente hasta el ",
                        it, flags=re.I)
            ol.insert(0, it)
        else:
            ol.append(it)
    d["oleaje"] = ol
    return d


SECCION_COMPL = {"lluvias": "lluvias", "lluvia": "lluvias", "vias": "vias", "vías": "vias", "via": "vias",
                 "rios": "rios", "ríos": "rios", "quebradas": "rios", "huaicos": "huaicos", "huaico": "huaicos",
                 "calor": "calor", "oleaje": "oleaje", "pronostico": "p1", "pronóstico": "p1"}


def separar_complemento(ruta):
    """[COMPLEMENTO] del txt: información de otra fuente que suma al mensaje de WhatsApp.
    Formato:  sección | Lugar: texto   (sección = lluvias, vías, ríos, huaicos, calor, oleaje o pronóstico).
    Se saca del txt antes de leerlo y se devuelve aparte; en el reporte va al final de su sección y,
    si no entra todo, es lo primero que se quita (el mensaje de WhatsApp manda)."""
    with open(ruta, encoding="utf-8-sig") as f:
        lineas = f.read().splitlines()
    resto, compl, dentro = [], [], False
    for ln in lineas:
        t = ln.strip()
        if re.fullmatch(r"\[\s*COMPLEMENTO[^\]]*\]", t, re.I):
            dentro = True
            continue
        if dentro and re.fullmatch(r"\[[^\]]+\]", t):
            dentro = False
        if dentro:
            if t and not t.startswith("#") and "|" in t:
                sec, _, txt = t.partition("|")
                k = SECCION_COMPL.get(base._sin_tildes(sec.strip().lower()), SECCION_COMPL.get(sec.strip().lower()))
                if k and txt.strip():
                    compl.append((k, txt.strip()))
                else:
                    print(f"  [!] [COMPLEMENTO]: no reconocí la sección en «{t[:60]}»")
            continue
        resto.append(ln)
    if len(resto) == len(lineas):                   # el txt no tiene [COMPLEMENTO]
        return ruta, []
    tmp = os.path.join(CARPETA, ".mensaje_sin_complemento.txt")
    with open(tmp, "w", encoding="utf-8") as f:
        f.write("\n".join(resto) + "\n")
    return tmp, compl


DEPARTAMENTOS = ("Amazonas", "Áncash", "Apurímac", "Arequipa", "Ayacucho", "Cajamarca", "Callao", "Cusco", "Huancavelica",
                 "Huánuco", "Ica", "Junín", "La Libertad", "Lambayeque", "Lima", "Loreto", "Madre de Dios", "Moquegua",
                 "Pasco", "Piura", "Puno", "San Martín", "Tacna", "Tumbes", "Ucayali")
ORDEN_NV = {"Amarillo": 1, "Naranja": 2, "Rojo": 3}
# Grado de afectación según lo que reporta el mensaje (cuando la lista oficial de avisos no viene completa)
GRAVE = re.compile(r"\b(fuertes?|intensas?|extrema|interrumpid\w*|inundad\w*|desborde|huaico\w*|colaps\w*|"
                   r"tormenta|aniegos?)\b", re.I)


def niveles_por_reportes(d):
    """Nivel por departamento según los hechos del txt: Naranja si hay lluvia fuerte/intensa, tránsito interrumpido,
    inundación, desborde o huaico; Amarillo para cualquier otro reporte. (Rojo solo viene del aviso oficial.)"""
    norm = {base._sin_tildes(x).lower(): x for x in DEPARTAMENTOS}
    niv = {}
    for k in ("lluvias", "vias", "rios", "huaicos"):
        for it in d.get(k) or []:
            if it in (d.get("opcionales") or []):
                continue
            lugar, sep, txt = it.partition(":")
            if not sep:
                continue
            lugar = re.sub(r"\s*\(.*\)\s*$", "", lugar).strip()
            lugar = re.split(r"\s+[–—-]\s+", lugar)[0]      # "Piura – río Chira" -> "Piura"
            for parte in re.split(r",\s*|\s+y\s+", lugar):
                dep = norm.get(base._sin_tildes(parte).lower().strip())
                if not dep:
                    continue
                nv = "Naranja" if GRAVE.search(txt) else "Amarillo"
                if ORDEN_NV[nv] > ORDEN_NV.get(niv.get(dep), 0):
                    niv[dep] = nv
    return niv


def hacer_lector(leer_orig):
    """Lector del txt de WhatsApp (con complemento, mapa desde el txt, etc.). Lo usa también la propuesta."""
    base.FUENTES_MIN = (7.5, 7.0, 6.5, 6.0, 5.5)     # en el respaldo se prefiere letra algo menor antes que recortar

    def leer_respaldo(ruta):
        ruta_txt, compl = separar_complemento(ruta)
        try:
            d = leer_orig(ruta_txt)
        finally:
            if ruta_txt != ruta and os.path.exists(ruta_txt):
                os.remove(ruta_txt)
        d["opcionales"] = []
        # La sección "Afectaciones" del WhatsApp (Infraestructura / Colaboradores) no es de Pacífico: se ignora.
        for k in ("lluvias", "vias", "rios", "huaicos", "oleaje", "calor", "p1", "p2"):
            if isinstance(d.get(k), list):
                d[k] = [it for it in d[k] if not re.match(r"\s*(Infraestructura|Colaboradores)\s*:", it, re.I)]
        for k, txt in compl:
            d.setdefault(k, []).append(txt)
            d["opcionales"].append(txt)
        if compl:
            print(f"  Complemento: {len(compl)} línea(s) agregada(s) al final de sus secciones "
                  "(si falta espacio, se quitan primero).")
        d = ordenar_oleaje(d)
        if not d.get("fecha"):
            # el mensaje no trajo una fecha que se pueda leer: la del mensaje de agencias o, si no, la de hoy
            d["fecha"] = d.get("ag_fecha") or datetime.now(LIMA).strftime("%d/%m/%Y")
            print(f"  [!] No encontré la fecha del Reporte FEN en el txt; uso {d['fecha']}. "
                  "Si no es correcta, agrega arriba una línea  Fecha: dd/mm/aaaa")
        # La lista "bajo aviso" del txt pinta el mapa por lluvias (no como quebradas)
        lista = d.get("aviso_dptos") or {}
        tit = (d.get("aviso_dptos_titulo") or "").lower()
        if lista and "quebrada" not in tit:
            d["aviso_lluvias"] = dict(lista)
            na = re.search(r"aviso\D{0,12}(\d{3})", tit)
            d["aviso_lluvias_num"] = int(na.group(1)) if na else None
            d["aviso_dptos"] = {}
        # El mapa también refleja lo reportado en otros departamentos (lluvias, vías, ríos, huaicos);
        # el nivel oficial del aviso manda si es mayor.
        # Sin la lista oficial en el txt, el mapa sale igual, solo con lo reportado.
        por_rep = niveles_por_reportes(d)
        if d.get("aviso_lluvias") is not None or lista or por_rep:
            avl = dict(d.get("aviso_lluvias") or {})
            for dep, nv in por_rep.items():
                if ORDEN_NV[nv] > ORDEN_NV.get(avl.get(dep), 0):
                    avl[dep] = nv
            d["aviso_lluvias"] = avl
        # Íconos de quebrada: departamentos con quebradas activadas o huaicos en el txt
        deps = []
        for k in ("rios", "huaicos", "vias"):
            for it in d.get(k) or []:
                lugar, sep, txt = it.partition(":")
                if it in d["opcionales"]:
                    continue                    # lo complementario puede quedar fuera: el mapa sigue al mensaje
                if sep and re.search(r"quebrada|huaico", txt, re.I) and len(lugar) <= 30:
                    for x in re.split(r",\s*|\s+y\s+", lugar.strip()):
                        if x and x not in deps:
                            deps.append(x)
        d["quebradas_hechos"] = deps
        # Con el mapa la columna izquierda se llena: calor y oleaje (avisos) van a la derecha, con el pronóstico
        d["avisos_derecha"] = bool(d.get("aviso_lluvias"))
        _DATOS.clear()
        _DATOS.update(d)
        print("[--] MODO RESPALDO: el clima sale del mensaje de WhatsApp (sin API del Observatorio).")
        return d

    return leer_respaldo


def main():
    base.leer_datos = hacer_lector(base.leer_datos)
    base.cargar_radar = radar_sin_api
    base.VERSION = f"{VERSION_WSP} · diseño {base.VERSION}"
    if len(sys.argv) == 1 or sys.argv[1].startswith("-"):
        sys.argv.insert(1, os.path.join(CARPETA, "mensaje_whatsapp.txt"))
    base.main()


if __name__ == "__main__":
    main()
