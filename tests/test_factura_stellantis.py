"""Factura Stellantis: lectura, cuadre, asignación, exportación y script de AutoHotkey.
Los datos de prueba son inventados; la prueba con la factura real solo se ejecuta si están el PDF y la tabla de clientes."""
import json
from collections import OrderedDict
from pathlib import Path

import pytest
from openpyxl import load_workbook

import cargos_ahk
import factura_stellantis as fs


def linea(cliente, fecha, albaran, ref, desc, cant, pu, neto, obs="WURTH ESPA"):
    return "|" + "|".join([cliente, "0085100000", fecha, albaran, "", ref, desc, obs, cant, pu, "0,00", "", "", neto, "A5"]) + "|"


def tasa(tipo, importe):
    return "|" + "|".join(["", "", "", "", "", "", tipo, "", "", "", "", "", "", importe, ""]) + "|"


def continuacion(texto):
    return "|" + "|".join(["", "", "", "", "", "", texto]) + "|"


def texto_factura(total="1.060,64"):
    return "\n".join([
        "FACTURA      N\u00ba1048900000      Fecha factura:  17/12/2026",
        linea("ECS9001", "04/12/2026", "8100000001", "LESWY 15745", "W:PILAS", "10", "2,48", "24,80"),
        continuacion("PILA-BOTON-CR2032"),
        linea("ECS9001", "04/12/2026", "8100000001", "LESWY15590", "W:LIMPIADOR", "12", "16,80", "201,60"),
        tasa("ECOLUB", "0,24"),
        linea("ECS9001", "05/12/2026", "8100000002", "LESWY15590", "W:LIMPIADOR", "12", "16,80", "201,60"),  # misma pieza, otro albarán
        linea("TT0001X", "05/12/2026", "8100000003", "BLK123", "BLINKER LAMPARA", "1", "100,00", "100,00", obs="BLINKER"),
        linea("TT0002Y", "06/12/2026", "8100000004", "PPG500", "PPG BARNIZ", "2", "50,00", "100,00", obs="PPG"),
        linea("TT0003Z", "06/12/2026", "8100000005", "BRN777", "BERNER SPRAY", "3", "10,00", "30,00", obs="BERNER"),
        linea("TT0004W", "07/12/2026", "8100000006", "LESWY1", "W:GUANTE", "1", "9,00", "9,00"),
        linea("PROPIO1", "07/12/2026", "8100000007", "LESWY2", "W:GUANTE", "1", "1,00", "1,00"),
        linea("NOESTA1", "07/12/2026", "8100000008", "LESWY3", "W:GUANTE", "1", "2,00", "2,00"),
        linea("TT0005V", "08/12/2026", "8100000009", "NEU205", "NEUMATICO 205/55", "4", "97,60", "390,40", obs="MICHELIN"),
        f"                         IMPORTE TOTAL :          {total}             {total}",
    ])


CLIENTES = OrderedDict((c["codigo"], c) for c in [
    {"codigo": "ECS9001", "cuenta": "9000", "nombre": "TALLER UNO", "envio": "", "fp": ""},
    {"codigo": "TT0001X", "cuenta": "500", "nombre": "GRUPO SO", "envio": "", "fp": "11"},
    {"codigo": "TT0002Y", "cuenta": "501", "nombre": "GRUPO SO PPG", "envio": "", "fp": "11"},
    {"codigo": "TT0003Z", "cuenta": "9000", "nombre": "AUTO GOMAS PRUEBA", "envio": "", "fp": "11"},
    {"codigo": "TT0004W", "cuenta": "9000", "nombre": "OTRO TALLER", "envio": "", "fp": "11"},
    {"codigo": "TT0005V", "cuenta": "9000", "nombre": "TALLER CON ENVIO", "envio": "1999", "fp": "11"},
    {"codigo": "PROPIO1", "cuenta": "", "nombre": "NOSOTROS", "envio": "", "fp": ""},
])


@pytest.fixture
def reglas():
    r = json.loads(json.dumps(fs.REGLAS_POR_DEFECTO))
    r.update(codigo_propio="PROPIO1", cuenta_talleres="9000", grupos={"autogomas": ["9000"], "so": ["500", "501"]})
    r["descuentos"]["PPG"]["cuentas"] = {"501": "5"}
    return r


@pytest.fixture
def datos():
    return fs.leer_texto(texto_factura())


def test_lee_lineas_tasas_continuaciones_y_total(datos):
    lineas = datos["lineas"]
    assert len(lineas) == 10 and datos["numero"] == "1048900000" and datos["fecha"] == "17/12/2026"
    assert lineas[0]["ref"] == "LESWY15745" and lineas[0]["desc"] == "W:PILAS PILA-BOTON-CR2032"  # sin espacios y con su continuación
    assert lineas[1]["tasa"] == 0.24 and lineas[1]["tipo_tasa"] == "ECOLUB" and lineas[2]["tasa"] == 0
    assert datos["total"] == 1060.64 and fs.suma_factura(lineas) == 1060.64 and fs.cuadra(datos)


def test_si_no_cuadra_no_se_exporta(tmp_path, reglas):
    malo = fs.leer_texto(texto_factura(total="1.060,40"))  # el total sin la tasa ECOLUB: no cuadra
    assert not fs.cuadra(malo)
    with pytest.raises(fs.ErrorFactura):
        fs.exportar(malo, fs.preparar_albaranes(malo, CLIENTES, reglas), tmp_path)


def test_descuentos_por_marca_y_grupo(reglas):
    assert fs.descuento_para("Wurth", "9000", reglas) == "0" and fs.descuento_para("Wurth", "500", reglas) == "0"
    assert fs.descuento_para("Blinker", "500", reglas) == "3" and fs.descuento_para("Blinker", "777", reglas) == ""
    assert fs.descuento_para("Blinker", "9000", reglas) == ""  # Blinker: solo S.O. al 3 %; Autogomas y talleres, por defecto
    assert fs.descuento_para("PPG", "9000", reglas) == "3"  # marca sin regla para Autogomas: la general (3 %)
    assert fs.descuento_para("PPG", "501", reglas) == "5" and fs.descuento_para("PPG", "500", reglas) == "3" and fs.descuento_para("PPG", "777", reglas) == ""
    assert fs.descuento_para("Berner", "9000", reglas) == "3" and fs.descuento_para("Berner", "500", reglas) == ""
    assert fs.descuento_para("Neumáticos", "9000", reglas) == "" and fs.descuento_para("", "9000", reglas) == "3"


def test_asigna_cada_albaran(datos, reglas):
    albaranes = {a["albaran"]: a for a in fs.preparar_albaranes(datos, CLIENTES, reglas)}
    uno = albaranes["8100000001"]
    assert uno["cuenta"] == "9000" and uno["dto"] == "0" and "ECOLUB: revisar SIGAUS en Quiter" in uno["avisos"]
    assert "sin forma de pago" in uno["avisos"]
    assert uno["texto"] == "CARGO CORRESPONDIENTE AL ALBARÁN 8100000001 04-12-2026 TALLER UNO"  # taller sin envío: con su nombre
    assert albaranes["8100000002"]["avisos"] == ["sin forma de pago"]  # misma pieza en otro albarán: no es duplicado
    assert albaranes["8100000003"]["dto"] == "3" and albaranes["8100000004"]["dto"] == "5" and albaranes["8100000005"]["dto"] == "3"
    assert albaranes["8100000005"]["texto"].endswith("17-12-2026") is False and "AUTO GOMAS" not in albaranes["8100000005"]["texto"]
    assert albaranes["8100000006"]["avisos"] == ["preguntar: taller sin código de envío"]
    assert albaranes["8100000007"]["estado"] == "propio" and albaranes["8100000008"]["estado"] == "sin_cuenta"
    assert albaranes["8100000009"]["envio"] == "1999" and albaranes["8100000009"]["dto"] == "" and albaranes["8100000009"]["texto"].endswith("08-12-2026")
    assert fs.clientes_sin_cuenta(list(albaranes.values())) == [{"codigo": "NOESTA1", "albaranes": 1, "importe": 2.0}]


def test_cargos_ordenados_por_cuenta_sin_propio_ni_sin_cuenta(datos, reglas):
    lista = fs.cargos(fs.preparar_albaranes(datos, CLIENTES, reglas))
    assert [c["cta"] for c in lista] == ["500", "501", "9000", "9000", "9000", "9000", "9000"]
    assert all(c["cli"] not in ("PROPIO1", "NOESTA1") for c in lista) and [c["n"] for c in lista] == list(range(1, 8))
    uno = next(c for c in lista if c["alb"] == "8100000001")
    assert uno["lin"] == [["LESWY15745", 10, "0"], ["LESWY15590", 12, "0"]] and uno["tasas"] == [["ECOLUB", 0.24]] and uno["tot"] == 226.64
    assert uno["fecha"] == "04-12-2026"


def total_hoja_albaranes(ruta):
    """Lo que calcula Excel con las fórmulas de la hoja Albaranes, hecho a mano (openpyxl no calcula)."""
    libro = load_workbook(ruta)
    punteo, albaranes = libro["Punteo"], libro["Albaranes"]
    por_albaran = {}
    for fila in punteo.iter_rows(min_row=2, values_only=True):
        por_albaran[fila[4]] = round(por_albaran.get(fila[4], 0) + fila[11] + (fila[12] or 0), 2)
    total = 0
    for fila in albaranes.iter_rows(min_row=2):
        if fila[0].value and str(fila[0].value).isdigit():
            assert str(fila[6].value).startswith("=SUMPRODUCT((Punteo!$E$2:$E$")
            total += por_albaran[fila[0].value]
    assert any(str(c.value).startswith("=SUM(G2:G") for fila in albaranes.iter_rows() for c in fila)
    assert libro.sheetnames == ["Punteo", "Albaranes", "Clientes"]
    assert [c.value for c in punteo[1]][-4:] == ["Dado de entrada", "Nº albarán cambiado", "Listo para borrar de la factura", "Nota"]
    return round(total, 2)


def test_exporta_excel_json_y_script(tmp_path, datos, reglas):
    albaranes = fs.preparar_albaranes(datos, CLIENTES, reglas)
    carpeta = fs.carpeta_factura(tmp_path, datos["numero"])
    ruta_excel, ruta_json, lista = fs.exportar(datos, albaranes, carpeta)
    assert ruta_excel.name == "Punteo_1048900000.xlsx" and ruta_json.name == "cargos_1048900000.json"
    assert total_hoja_albaranes(ruta_excel) == 1060.64
    assert json.loads(ruta_json.read_text(encoding="utf-8")) == lista
    script = cargos_ahk.generar(lista, datos["numero"], carpeta, tmp_path)
    texto = script.read_text(encoding="utf-8-sig")
    assert texto.count("{n: ") == len(lista) and 'tot: "226,64"' in texto and "ALBARÁN 8100000001" in texto
    assert (tmp_path / cargos_ahk.CARPETA_AVISOS).is_dir()
    ok, mensaje = cargos_ahk.validar(script)
    if ok is None:
        pytest.skip(mensaje)
    assert ok, mensaje


def test_importar_y_exportar_clientes(tmp_path):
    ruta = tmp_path / "seguimiento.csv"
    ruta.write_text("Informe;;\nLICENCIA;DMS;NOMBRE COMERCIAL\nECS9001;;NOMBRE NUEVO\nZZ00001;123;TALLER NUEVO\n", encoding="utf-8")
    clientes = OrderedDict((k, dict(v)) for k, v in CLIENTES.items())
    assert fs.importar_clientes(clientes, ruta, solo_completar=True) == (1, 0)  # ECS9001 ya tenía nombre: no se pisa
    assert clientes["ZZ00001"]["cuenta"] == "123" and clientes["ECS9001"]["nombre"] == "TALLER UNO"
    for nombre in ("c.xlsx", "c.csv"):
        fs.exportar_clientes(clientes, tmp_path / nombre)
        assert len(fs.leer_tabla_clientes(tmp_path / nombre)) == len(clientes)
    fs.guardar_clientes(clientes, tmp_path / "c.json")
    assert fs.cargar_clientes(tmp_path / "c.json") == clientes


def test_la_pestana_muestra_cuadre_avisos_y_sin_cuenta(app, datos, reglas):
    app.tabview.set("Factura Stellantis")
    app.construir_pestana("Factura Stellantis")
    modulo = app.factura_stellantis
    modulo.clientes, modulo.reglas, modulo.datos, modulo.ruta_pdf = OrderedDict(CLIENTES), reglas, datos, "f.pdf"
    modulo.recalcular()
    assert "CUADRA · 7 cargos" in modulo.resumen.cget("text") and modulo.btn_exportar.cget("state") == "normal"
    assert len(modulo.tabla.get_children()) == 9
    textos = modulo.textos_avisos
    assert any("Sin cuenta: NOESTA1" in t for t in textos) and any("ECOLUB" in t for t in textos)
    modulo.datos = fs.leer_texto(texto_factura(total="1.000,00"))
    modulo.recalcular()
    assert "NO CUADRA" in modulo.resumen.cget("text") and modulo.btn_exportar.cget("state") == "disabled"


# ---------- con la factura real (solo en el PC de Álex) ----------

DATOS_APP = Path(__file__).resolve().parents[1] / "dist"


def factura_de_prueba():
    """La factura de prueba de Álex (la del total 11.615,67), buscada entre los PDF «Factura …» del Escritorio."""
    for ruta in sorted((Path.home() / "Desktop").glob("Factura*.pdf")):
        try:
            datos = fs.leer_factura(ruta)
        except Exception:
            continue
        if datos["total"] == 11615.67:
            return datos
    return None


def test_factura_real(tmp_path):
    datos = factura_de_prueba() if (DATOS_APP / "clientes_stellantis.json").exists() else None
    if datos is None:
        pytest.skip("sin la factura de prueba o la tabla de clientes")
    clientes = fs.cargar_clientes(DATOS_APP / "clientes_stellantis.json")
    reglas = fs.cargar_reglas(DATOS_APP / "reglas_descuento_stellantis.json")
    assert len(datos["lineas"]) == 162 and datos["total"] == 11615.67 and fs.cuadra(datos)
    sin_ecolub = round(sum(l["neto"] for l in datos["lineas"]), 2)
    assert sin_ecolub == 11614.95  # sin sumar las ECOLUB no cuadraría
    albaranes = fs.preparar_albaranes(datos, clientes, reglas)
    assert len(albaranes) == 70 and len({a["codigo"] for a in albaranes}) == 37
    sin_cuenta = fs.clientes_sin_cuenta(albaranes)
    assert len(sin_cuenta) == 1 and sin_cuenta[0]["albaranes"] == 4  # uno nuevo, sin cuenta: en amarillo
    lista = fs.cargos(albaranes)
    assert len(lista) == 66 and {d for c in lista for _, _, d in c["lin"]} == {"0"}  # todo Wurth al 0 %
    assert sorted(c["env"] for c in lista if c["env"]) == ["1245", "1247"]
    assert lista[0]["cta"] == "2" and lista[0]["lin"] == [["LESWY36068", 1, "0"]] and lista[0]["tot"] == 258.25
    ruta_excel, _, _ = fs.exportar(datos, albaranes, tmp_path / datos["numero"])
    assert total_hoja_albaranes(ruta_excel) == 11615.67
    script = cargos_ahk.generar(lista, datos["numero"], tmp_path / datos["numero"], tmp_path)
    assert script.read_text(encoding="utf-8-sig").count("{n: ") == 66
