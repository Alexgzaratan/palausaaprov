"""Factura Stellantis: leer el PDF, cuadrar el total, asignar cada albarán a su cliente de Quiter y preparar los cargos.

No escribe en Quiter: deja el Excel del punteo, el JSON de cargos y el script de AutoHotkey que los graba
cuando Álex lo lanza. Los clientes y las reglas de descuento son datos de la app (carpeta de datos), no código."""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
from collections import OrderedDict
from pathlib import Path

from rutas_app import ruta_datos

ARCHIVO_CLIENTES = ruta_datos("clientes_stellantis.json", migrar=False)
ARCHIVO_REGLAS = ruta_datos("reglas_descuento_stellantis.json", migrar=False)
CARPETA_POR_DEFECTO = Path.home() / "Desktop" / "ARCHIVOS" / "FACTURAS STELLANTIS"
TASAS = ("NFU", "ECOLUB")
TEXTO_CARGO = "CARGO CORRESPONDIENTE AL ALBARÁN {albaran} {fecha}"

# Reglas por defecto (sin cuentas de clientes: esas van en el archivo de reglas de la carpeta de datos).
# Descuento "" = por defecto (no se toca el de Quiter). Para cada marca se mira, en este orden: la cuenta,
# el grupo del cliente y «resto»; si la marca no dice nada para ese cliente, se usa la regla «*».
REGLAS_POR_DEFECTO = {
    "codigo_propio": "",
    "cuenta_talleres": "8049",
    "grupos": {"so": [], "autogomas": []},
    "marcas": [
        {"marca": "Wurth", "patrones": ["^LESWY", "^W:", "WURTH"]},
        {"marca": "Berner", "patrones": ["BERNER"]},
        {"marca": "Blinker", "patrones": ["BLINKER"]},
        {"marca": "PPG", "patrones": [r"\bPPG\b"]},
        {"marca": "Neumáticos", "patrones": ["NEUM", "MICHELIN", "PIRELLI", "BRIDGESTONE", "CONTINENTAL", "GOODYEAR"]},
        {"marca": "Tunap", "patrones": ["TUNAP"]},
        {"marca": "Autobrillante", "patrones": ["AUTOBRILLANTE"]},
        {"marca": "Ropa", "patrones": [r"\bROPA\b"]},
    ],
    "descuentos": {
        "Wurth": {"resto": "0"},
        "Blinker": {"so": "3", "resto": ""},
        "Berner": {"autogomas": "3"},
        "PPG": {"cuentas": {}, "so": "3"},
        "Neumáticos": {"resto": ""},
        "Tunap": {"resto": ""},
        "Autobrillante": {"resto": ""},
        "Ropa": {"resto": ""},
        "*": {"autogomas": "3"},
    },
}


class ErrorFactura(Exception):
    pass


# ---------- lectura del PDF ----------

def ruta_pdftotext():
    """pdftotext de xpdf (el modo -table es suyo; el de poppler no lo tiene)."""
    candidatos = []
    base = getattr(sys, "_MEIPASS", None)
    if base:
        candidatos.append(Path(base) / "pdftotext" / "pdftotext.exe")
    candidatos.append(Path(__file__).resolve().parent / "pdftotext" / "pdftotext.exe")
    encontrado = shutil.which("pdftotext")
    if encontrado:
        candidatos.append(Path(encontrado))
    candidatos.append(Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Git" / "mingw64" / "bin" / "pdftotext.exe")
    for candidato in candidatos:
        if candidato.exists():
            return str(candidato)
    raise ErrorFactura("No se encuentra pdftotext para leer el PDF.")


def texto_pdf(ruta_pdf):
    resultado = subprocess.run([ruta_pdftotext(), "-table", "-enc", "UTF-8", str(ruta_pdf), "-"], capture_output=True,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=120)
    if resultado.returncode != 0:
        raise ErrorFactura(f"pdftotext no ha podido leer el PDF: {resultado.stderr.decode('utf-8', 'replace').strip()}")
    return resultado.stdout.decode("utf-8", "replace")


def numero(texto):
    return round(float(str(texto).strip().replace(".", "").replace(",", ".")), 2)


def leer_texto(txt):
    """Líneas de detalle de la factura (con sus tasas sumadas) y datos de cabecera."""
    lineas = []
    for linea in txt.split("\n"):
        if "|" not in linea:
            continue
        c = [x.strip() for x in linea.split("|")][1:]
        if not c:
            continue
        if re.match(r"^\w{6,8}$", c[0]) and len(c) >= 14:
            lineas.append({"cliente": c[0], "fecha": c[2], "albaran": c[3], "ref": c[5].replace(" ", ""), "desc": c[6],
                           "obs": c[7], "cant": numero(c[8]), "pu": numero(c[9]) if c[9] else 0.0,
                           "dto": numero(c[10]) if c[10] else 0.0, "neto": numero(c[13]), "tasa": 0.0, "tipo_tasa": ""})
        elif len(c) > 13 and c[6] in TASAS and lineas:
            lineas[-1]["tasa"] = round(lineas[-1]["tasa"] + numero(c[13]), 2)
            lineas[-1]["tipo_tasa"] = c[6]
        elif 6 < len(c) <= 8 and c[6] and lineas:
            lineas[-1]["desc"] += " " + c[6]
    total = re.search(r"IMPORTE TOTAL\s*:\s+[\d.,]+\s+([\d.,]+)", txt)
    n_factura = re.search(r"FACTURA\s+N\D{0,3}(\d{8,})", txt)
    fecha = re.search(r"Fecha\s+factura:\s*(\d{2}/\d{2}/\d{4})", txt)
    return {"lineas": lineas, "total": numero(total.group(1)) if total else None,
            "numero": n_factura.group(1) if n_factura else "", "fecha": fecha.group(1) if fecha else ""}


def leer_factura(ruta_pdf):
    datos = leer_texto(texto_pdf(ruta_pdf))
    if not datos["numero"]:
        encontrado = re.search(r"\d{8,}", Path(ruta_pdf).stem)
        datos["numero"] = encontrado.group(0) if encontrado else Path(ruta_pdf).stem
    if not datos["lineas"]:
        raise ErrorFactura("No se ha encontrado ninguna línea de detalle en el PDF.")
    return datos


def suma_factura(lineas):
    return round(sum(l["neto"] + l["tasa"] for l in lineas), 2)


def cuadra(datos):
    return datos["total"] is not None and abs(suma_factura(datos["lineas"]) - datos["total"]) < 0.005


# ---------- clientes y reglas (archivos de datos) ----------

def _leer_json(ruta, defecto):
    try:
        with open(ruta, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return defecto


def _guardar_json(ruta, datos):
    temporal = f"{ruta}.tmp"
    with open(temporal, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=1)
    os.replace(temporal, ruta)


def cargar_clientes(ruta=None):
    datos = _leer_json(ruta or ARCHIVO_CLIENTES, {"clientes": []})
    clientes = OrderedDict()
    for c in datos.get("clientes", []):
        codigo = str(c.get("codigo", "")).strip().upper()
        if codigo:
            clientes[codigo] = {"codigo": codigo, "cuenta": str(c.get("cuenta", "") or "").strip(), "nombre": str(c.get("nombre", "") or "").strip(),
                                "envio": str(c.get("envio", "") or "").strip(), "fp": str(c.get("fp", "") or "").strip()}
    return clientes


def guardar_clientes(clientes, ruta=None):
    _guardar_json(ruta or ARCHIVO_CLIENTES, {"clientes": list(clientes.values())})


def cargar_reglas(ruta=None):
    reglas = json.loads(json.dumps(REGLAS_POR_DEFECTO))
    ruta = ruta or ARCHIVO_REGLAS
    if not os.path.exists(ruta):
        try:
            _guardar_json(ruta, reglas)  # se deja el archivo para poder editarlo
        except OSError:
            pass
        return reglas
    propias = _leer_json(ruta, {})
    for clave, valor in propias.items():
        reglas[clave] = valor
    return reglas


COLUMNAS_CLIENTES = (("codigo", ("codigo", "código", "codigo stellantis", "código stellantis", "licencia")),
                     ("cuenta", ("cuenta", "cuenta quiter", "dms")),
                     ("nombre", ("nombre", "nombre comercial")),
                     ("envio", ("envio", "envío", "codigo de envio", "código de envío", "cod. envio", "cód. envío")),
                     ("fp", ("fp", "forma de pago", "f. pago")))


def _texto_celda(valor):
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return str(valor).strip()


def _filas_archivo(ruta):
    if str(ruta).lower().endswith(".csv"):
        with open(ruta, encoding="utf-8-sig", newline="") as f:
            muestra = f.read(2048)
            f.seek(0)
            separador = ";" if muestra.count(";") >= muestra.count(",") else ","
            return [list(fila) for fila in csv.reader(f, delimiter=separador)]
    from openpyxl import load_workbook
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return [[_texto_celda(v) for v in fila] for fila in libro.active.iter_rows(values_only=True)]
    finally:
        libro.close()


def leer_tabla_clientes(ruta):
    """Clientes de un Excel o CSV: busca la fila de cabecera (código/licencia, cuenta/DMS, nombre...) en las 15 primeras."""
    filas = _filas_archivo(ruta)
    for i, fila in enumerate(filas[:15]):
        cabecera = [_texto_celda(v).lower() for v in fila]
        posiciones = {}
        for clave, nombres in COLUMNAS_CLIENTES:
            for j, nombre in enumerate(cabecera):
                if nombre in nombres:
                    posiciones[clave] = j
                    break
        if "codigo" in posiciones and ("cuenta" in posiciones or "nombre" in posiciones):
            leidos = []
            for resto in filas[i + 1:]:
                valor = lambda clave: _texto_celda(resto[posiciones[clave]]) if clave in posiciones and posiciones[clave] < len(resto) else ""
                codigo = valor("codigo").upper()
                if codigo:
                    leidos.append({clave: valor(clave) for clave, _ in COLUMNAS_CLIENTES} | {"codigo": codigo})
            return leidos
    raise ErrorFactura("No se encuentra la cabecera (Código o LICENCIA, y Cuenta/DMS o Nombre) en las primeras filas.")


def importar_clientes(clientes, ruta, solo_completar=False):
    """Añade o actualiza clientes desde un Excel/CSV. solo_completar: no pisa lo que ya hay (para el SEGUIMIENTO_ECS)."""
    nuevos = actualizados = 0
    for leido in leer_tabla_clientes(ruta):
        actual = clientes.get(leido["codigo"])
        if actual is None:
            clientes[leido["codigo"]] = leido
            nuevos += 1
            continue
        cambiado = False
        for clave, valor in leido.items():
            if valor and (not solo_completar or not actual.get(clave)) and actual.get(clave) != valor:
                actual[clave] = valor
                cambiado = True
        actualizados += cambiado
    return nuevos, actualizados


def exportar_clientes(clientes, ruta):
    cabecera = ["Código", "Cuenta", "Nombre", "Envío", "Forma de pago"]
    filas = [[c["codigo"], c["cuenta"], c["nombre"], c["envio"], c["fp"]] for c in clientes.values()]
    if str(ruta).lower().endswith(".csv"):
        with open(ruta, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f, delimiter=";").writerows([cabecera] + filas)
        return
    from openpyxl import Workbook
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Clientes Stellantis"
    hoja.append(cabecera)
    for fila in filas:
        hoja.append(fila)
    libro.save(ruta)


# ---------- asignación de cada albarán ----------

def marca_de(linea, reglas):
    campos = (linea.get("ref", ""), linea.get("desc", ""), linea.get("obs", ""))
    for regla in reglas.get("marcas", []):
        for patron in regla.get("patrones", []):
            if any(re.search(patron, str(campo), re.IGNORECASE) for campo in campos):
                return regla["marca"]
    return ""


def grupo_de(cuenta, reglas):
    for grupo, cuentas in reglas.get("grupos", {}).items():
        if cuenta and cuenta in [str(c) for c in cuentas]:
            return grupo
    return "resto"


def descuento_para(marca, cuenta, reglas):
    """Texto del descuento ('' = por defecto, se deja el de Quiter)."""
    grupo = grupo_de(cuenta, reglas)
    descuentos = reglas.get("descuentos", {})
    for regla in (descuentos.get(marca), descuentos.get("*")):
        if not regla:
            continue
        por_cuenta = {str(k): v for k, v in (regla.get("cuentas") or {}).items()}
        if cuenta in por_cuenta:
            return str(por_cuenta[cuenta])
        if grupo in regla:
            return str(regla[grupo])
        if "resto" in regla:
            return str(regla["resto"])
    return ""


def _es_autogomas(cliente, reglas):
    return cliente["cuenta"] in [str(c) for c in reglas.get("grupos", {}).get("autogomas", [])] and \
        bool(re.search(r"AUTO\s*-?\s*GOMAS", cliente["nombre"], re.IGNORECASE))


def fecha_guiones(fecha):
    return fecha.replace("/", "-")


def preparar_albaranes(datos, clientes, reglas):
    """Un registro por albarán (en el orden de la factura) con cliente, cuenta, envío, descuentos, texto y avisos."""
    propio = str(reglas.get("codigo_propio", "")).upper()
    talleres = str(reglas.get("cuenta_talleres", ""))
    albaranes = OrderedDict()
    for linea in datos["lineas"]:
        albaranes.setdefault(linea["albaran"], []).append(linea)
    resultado = []
    for albaran, lineas in albaranes.items():
        codigo = lineas[0]["cliente"].upper()
        cliente = clientes.get(codigo) or {"codigo": codigo, "cuenta": "", "nombre": "", "envio": "", "fp": ""}
        cuenta = cliente["cuenta"]
        registro = {"albaran": albaran, "fecha": lineas[0]["fecha"], "codigo": codigo, "cuenta": cuenta, "nombre": cliente["nombre"],
                    "envio": cliente["envio"], "fp": cliente["fp"], "lineas": lineas, "avisos": [], "estado": "ok",
                    "total": suma_factura(lineas)}
        for linea in lineas:
            linea["marca"] = marca_de(linea, reglas)
            linea["dto_cargo"] = descuento_para(linea["marca"], cuenta, reglas) if cuenta else ""
        dtos = {l["dto_cargo"] for l in lineas}
        registro["dto"] = dtos.pop() if len(dtos) == 1 else ""
        texto = TEXTO_CARGO.format(albaran=albaran, fecha=fecha_guiones(registro["fecha"]))
        if codigo == propio:
            registro["estado"] = "propio"
        elif not cuenta:
            registro["estado"] = "sin_cuenta"
        else:
            if cuenta == talleres and not registro["envio"] and not _es_autogomas(cliente, reglas):
                texto += f" {cliente['nombre']}".rstrip()
                if not codigo.startswith("ECS"):
                    registro["avisos"].append("preguntar: taller sin código de envío")
            if any(l["tipo_tasa"] == "ECOLUB" for l in lineas):
                registro["avisos"].append("ECOLUB: revisar SIGAUS en Quiter")
            if not registro["fp"]:
                registro["avisos"].append("sin forma de pago")
        registro["texto"] = texto
        resultado.append(registro)
    return resultado


def clientes_sin_cuenta(albaranes):
    vistos = OrderedDict()
    for a in albaranes:
        if a["estado"] == "sin_cuenta":
            vistos.setdefault(a["codigo"], {"codigo": a["codigo"], "albaranes": 0, "importe": 0.0})
            vistos[a["codigo"]]["albaranes"] += 1
            vistos[a["codigo"]]["importe"] = round(vistos[a["codigo"]]["importe"] + a["total"], 2)
    return list(vistos.values())


def _cantidad(valor):
    return int(valor) if float(valor).is_integer() else valor


def _orden_cuenta(cuenta):
    return (0, int(cuenta)) if str(cuenta).isdigit() else (1, str(cuenta))


def cargos(albaranes):
    """Lista para el JSON y el script: solo albaranes con cuenta (ni sin cuenta ni el código propio), ordenados por cuenta."""
    validos = [a for a in albaranes if a["estado"] == "ok"]
    validos.sort(key=lambda a: (_orden_cuenta(a["cuenta"]), a["fecha"][6:] + a["fecha"][3:5] + a["fecha"][:2], a["albaran"]))
    lista = []
    for n, a in enumerate(validos, 1):
        lista.append({"n": n, "alb": a["albaran"], "cli": a["codigo"], "cta": a["cuenta"], "nom": a["nombre"], "env": a["envio"],
                      "fp": a["fp"], "dto": a["dto"], "fecha": fecha_guiones(a["fecha"]),
                      "lin": [[l["ref"], _cantidad(l["cant"]), l["dto_cargo"]] for l in a["lineas"]],
                      "tasas": [[l["tipo_tasa"], l["tasa"]] for l in a["lineas"] if l["tasa"]],
                      "tot": a["total"], "texto": a["texto"], "aviso": "; ".join(a["avisos"])})
    return lista


# ---------- exportar ----------

def carpeta_factura(base, numero_factura):
    return Path(base or CARPETA_POR_DEFECTO) / str(numero_factura)


def exportar(datos, albaranes, carpeta):
    """Punteo_<nº>.xlsx (Punteo, Albaranes, Clientes) y cargos_<nº>.json en la carpeta. Devuelve las rutas.
    Los totales usan SUMPRODUCT con comparación exacta de texto: COUNTIF/SUMIF convierten «0003121» en número."""
    if not cuadra(datos):
        raise ErrorFactura("La factura no cuadra: no se exporta.")
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    n = datos["numero"]
    libro = Workbook()
    negrita = Font(bold=True)
    amarillo = PatternFill("solid", fgColor="FFF2CC")

    punteo = libro.active
    punteo.title = "Punteo"
    cabecera = ["Cliente", "Cuenta", "Nombre", "Fecha", "Nº albarán", "Referencia", "Descripción", "Marca", "Cantidad", "P. unit.",
                "Dto. %", "Neto", "Tasa", "Tipo tasa", "Total línea", "Dto. cargo", "Dado de entrada", "Nº albarán cambiado",
                "Listo para borrar de la factura", "Nota"]
    punteo.append(cabecera)
    for a in albaranes:
        for l in a["lineas"]:
            fila = punteo.max_row + 1
            punteo.append([a["codigo"], a["cuenta"], a["nombre"], l["fecha"], a["albaran"], l["ref"], l["desc"], l.get("marca", ""),
                           _cantidad(l["cant"]), l["pu"], l["dto"], l["neto"], l["tasa"] or None, l["tipo_tasa"],
                           f"=L{fila}+N(M{fila})", l.get("dto_cargo", ""), None, None, None, None])
            if a["estado"] == "sin_cuenta":
                for celda in punteo[fila]:
                    celda.fill = amarillo
    ultima = punteo.max_row

    hoja_alb = libro.create_sheet("Albaranes")
    hoja_alb.append(["Nº albarán", "Fecha", "Cliente", "Cuenta", "Nombre", "Líneas", "Total", "Dto. cargo", "Envío", "F. pago", "Texto", "Aviso"])
    for a in albaranes:
        fila = hoja_alb.max_row + 1
        aviso = "; ".join(a["avisos"]) or {"sin_cuenta": "sin cuenta", "propio": "código propio: no se carga"}.get(a["estado"], "")
        hoja_alb.append([a["albaran"], a["fecha"], a["codigo"], a["cuenta"], a["nombre"], f"=SUMPRODUCT(--(Punteo!$E$2:$E${ultima}=A{fila}))",
                         f"=SUMPRODUCT((Punteo!$E$2:$E${ultima}=A{fila})*Punteo!$O$2:$O${ultima})", a["dto"], a["envio"], a["fp"], a["texto"], aviso])
    fin_alb = hoja_alb.max_row
    hoja_alb.append([])
    hoja_alb.append(["TOTAL", None, None, None, None, f"=SUM(F2:F{fin_alb})", f"=SUM(G2:G{fin_alb})"])
    hoja_alb.append(["Factura", None, None, None, None, None, datos["total"]])
    for fila in (fin_alb + 2, fin_alb + 3):
        for celda in hoja_alb[fila]:
            celda.font = negrita

    hoja_cli = libro.create_sheet("Clientes")
    hoja_cli.append(["Código", "Nombre", "Cuenta", "Nº líneas", "Importe"])
    vistos = OrderedDict()
    for a in albaranes:
        vistos.setdefault(a["codigo"], a)
    for codigo, a in vistos.items():
        fila = hoja_cli.max_row + 1
        hoja_cli.append([codigo, a["nombre"], a["cuenta"], f"=SUMPRODUCT(--(Punteo!$A$2:$A${ultima}=A{fila}))",
                         f"=SUMPRODUCT((Punteo!$A$2:$A${ultima}=A{fila})*Punteo!$O$2:$O${ultima})"])
        if not a["cuenta"] and a["estado"] == "sin_cuenta":
            for celda in hoja_cli[fila]:
                celda.fill = amarillo

    for hoja in libro.worksheets:
        for celda in hoja[1]:
            celda.font = negrita
        hoja.freeze_panes = "A2"
        for i, columna in enumerate(hoja.columns, 1):
            ancho = max((len(str(c.value)) for c in columna if c.value is not None and not str(c.value).startswith("=")), default=8)
            hoja.column_dimensions[get_column_letter(i)].width = min(max(ancho + 2, 9), 48)
    ruta_excel = carpeta / f"Punteo_{n}.xlsx"
    libro.save(ruta_excel)

    lista = cargos(albaranes)
    ruta_json = carpeta / f"cargos_{n}.json"
    with open(ruta_json, "w", encoding="utf-8") as f:
        json.dump(lista, f, ensure_ascii=False, indent=1)
    return ruta_excel, ruta_json, lista
