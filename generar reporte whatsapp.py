"""
Reporte FEN · RESPALDO con el mensaje de WhatsApp
=================================================
Para los días en que no hay acceso al Observatorio Pacífico (API restringida).
Todo el clima sale del Reporte Fenomenológico Nacional que llega por WhatsApp, pegado en
mensaje_whatsapp.txt; lo de Pacífico (agencias, colaboradores, confirmaciones) va en el mismo txt.

  • No consulta la API del Observatorio.
  • Mapa: solo si en esta carpeta hay un snapshot.json DE HOY (guardado a mano). Si no, el reporte
    sale sin mapa (con la fila de impacto de Pacífico de siempre).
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

VERSION_WSP = "2026-12-01 (respaldo WhatsApp, sin API)"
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
        return None, (f"modo respaldo: no se consulta la API y el snapshot.json es del {at:%d/%m} (no de hoy); "
                      "el reporte sale sin mapa")
    return None, "modo respaldo: no se consulta la API y no hay snapshot.json de hoy; el reporte sale sin mapa"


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


def main():
    leer_orig = base.leer_datos

    def leer_respaldo(ruta):
        d = ordenar_oleaje(leer_orig(ruta))
        if not d.get("fecha"):
            # el mensaje no trajo una fecha que se pueda leer: la del mensaje de agencias o, si no, la de hoy
            d["fecha"] = d.get("ag_fecha") or datetime.now(LIMA).strftime("%d/%m/%Y")
            print(f"  [!] No encontré la fecha del Reporte FEN en el txt; uso {d['fecha']}. "
                  "Si no es correcta, agrega arriba una línea  Fecha: dd/mm/aaaa")
        print("[--] MODO RESPALDO: el clima sale del mensaje de WhatsApp (sin API del Observatorio).")
        return d

    base.leer_datos = leer_respaldo
    base.cargar_radar = radar_sin_api
    base.VERSION = f"{VERSION_WSP} · diseño {base.VERSION}"
    if len(sys.argv) == 1 or sys.argv[1].startswith("-"):
        sys.argv.insert(1, os.path.join(CARPETA, "mensaje_whatsapp.txt"))
    base.main()


if __name__ == "__main__":
    main()
