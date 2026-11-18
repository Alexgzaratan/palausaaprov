import time

import pytest

import animacion_inicio
import app_automatizacion_optimizada as app_mod
import efectos


def bombear(app, segundos):
    fin = time.time() + segundos
    while time.time() < fin:
        app.update()
        time.sleep(0.01)


# ---------- avisos ----------

def test_aviso_aparece_y_se_va_solo(app):
    aviso = app.avisar("Configuración guardada.", "ok", duracion=300)
    bombear(app, 0.1)
    assert aviso.winfo_exists() and aviso.winfo_ismapped()
    assert app.avisos.historial[-1] == ("ok", "Configuración guardada.")
    bombear(app, 0.7)
    assert not aviso.winfo_exists()


def test_un_clic_cierra_el_aviso(app):
    aviso = app.avisar("Hola", duracion=10000)
    bombear(app, 0.2)
    aviso._canvas.event_generate("<Button-1>")  # el fondo visible de un CTkFrame es su lienzo
    bombear(app, 0.4)
    assert not aviso.winfo_exists()


def test_los_avisos_se_apilan_sin_taparse(app):
    primero = app.avisar("Primero", duracion=10000)
    segundo = app.avisar("Segundo", duracion=10000)
    bombear(app, 0.3)
    assert primero.winfo_rooty() + primero.winfo_height() <= segundo.winfo_rooty()  # el más reciente abajo
    for aviso in (primero, segundo):
        app.avisos.cerrar(aviso)
    bombear(app, 0.3)


def test_avisos_quedan_por_encima_del_panel_de_actividad(app):
    aviso = app.avisar("Encima del panel", duracion=10000)
    bombear(app, 0.3)
    assert aviso.winfo_rooty() + aviso.winfo_height() <= app.panel_actividad.winfo_rooty()
    app.avisos.cerrar(aviso)
    bombear(app, 0.3)


def test_guardar_configuracion_avisa_sin_ventana(app, monkeypatch):
    monkeypatch.setattr(app_mod.messagebox, "showinfo", lambda *a, **k: pytest.fail("no debe abrirse una ventana"))
    app.guardar_config_ui()
    assert app.avisos.historial[-1] == ("ok", "Configuración guardada.")


# ---------- arrastrar archivos ----------

def test_soltar_un_excel_en_su_campo(app, tmp_path):
    excel = tmp_path / "con espacio" / "S40P.xlsx"
    excel.parent.mkdir()
    excel.write_text("x")
    campo = app.excel_auto_entry
    assert app.soltar_en_campo(campo, "{" + str(excel) + "}", "archivo", (".xlsx",))
    assert campo.get() == str(excel).replace("\\", "/")


def test_soltar_algo_que_no_encaja_no_cambia_el_campo(app, tmp_path):
    campo = app.excel_auto_entry
    campo.delete(0, "end")
    campo.insert(0, "C:/antes.xlsx")
    pdf = tmp_path / "factura.pdf"
    pdf.write_text("x")
    assert not app.soltar_en_campo(campo, str(pdf), "archivo", (".xlsx",))
    assert campo.get() == "C:/antes.xlsx"
    assert app.avisos.historial[-1] == ("aviso", "Aquí va un Excel (.xlsx).")
    assert not app.soltar_en_campo(app.folder_rot_entry, str(pdf), "carpeta")
    assert app.avisos.historial[-1][0] == "aviso"
    assert app.soltar_en_campo(app.folder_rot_entry, str(tmp_path), "carpeta")
    assert app.folder_rot_entry.get() == str(tmp_path).replace("\\", "/")


def test_los_campos_aceptan_arrastrar(app):
    if not app.arrastre_activo:
        pytest.skip("tkdnd no disponible en este equipo")
    enlazados = app.excel_rot_entry._entry.bind()
    assert any("Drop" in evento for evento in enlazados)


# ---------- botones ocupados ----------

def test_boton_ocupado_muestra_giro_y_tiempo_y_se_para_solo(app):
    boton = app.btn_rotacion
    efectos.marcar_ocupado(boton, "Analizando", intervalo_ms=30)
    primero = boton.cget("text")
    assert primero[0] in efectos.GIRO and primero.endswith("Analizando · 0:00")
    fin = time.time() + 2  # con el equipo cargado el temporizador puede tardar algo más
    while boton.cget("text") == primero and time.time() < fin:
        app.update()
        time.sleep(0.01)
    assert boton.cget("text") != primero  # gira
    boton.configure(text="Resaltar por rotación")  # la tarea termina
    bombear(app, 0.15)
    assert boton.cget("text") == "Resaltar por rotación"


# ---------- tarjetas ----------

def test_tarjeta_se_resalta_y_vuelve_al_salir(app, monkeypatch):
    tarjeta = app.btn_rotacion.master
    while not hasattr(tarjeta, "_resalte"):
        tarjeta = tarjeta.master
    dentro = {"valor": True}
    monkeypatch.setattr(efectos, "puntero_dentro", lambda widget: dentro["valor"])
    tarjeta._entrar_resalte()
    bombear(app, 0.3)
    assert tarjeta._resalte["nivel"] == efectos.NIVEL_RESALTE
    assert tarjeta.cget("border_color") == animacion_inicio.mezclar(app.color_borde, app.color_principal, efectos.NIVEL_RESALTE)
    bombear(app, 0.3)
    assert tarjeta._resalte["dentro"]  # sigue dentro (por encima de sus controles): no parpadea
    dentro["valor"] = False
    bombear(app, 0.6)
    assert tarjeta._resalte["nivel"] == 0 and tarjeta.cget("border_color") == app.color_borde


# ---------- «¡Capturado!» ----------

def test_fases_de_la_captura():
    assert animacion_inicio.estado_captura(0)["opacidad"] == 0
    giros = [animacion_inicio.estado_captura(t / 100)["angulo"] for t in range(30, 120)]
    assert max(giros) > 10 and min(giros) < -10  # se agita
    assert animacion_inicio.estado_captura(1.3)["clic"] > 0
    medio = animacion_inicio.estado_captura(1.6)
    assert 0 < medio["estrellas"] < 1 and medio["texto"] == 1 and medio["opacidad"] == 1
    assert animacion_inicio.estado_captura(animacion_inicio.DURACION_CAPTURA)["opacidad"] == 0


def test_fotogramas_de_la_captura(app):
    bola = animacion_inicio.Ultraball(app.imagen_logo(), 120, "#1a1613", "#ffdf8d")
    for t in (0, 0.5, 1.3, 1.6, 2.2):
        assert bola.dibujar(animacion_inicio.estado_captura(t)).size == (bola.lado, bola.lado)


def test_captura_se_muestra_y_termina(app):
    tarjeta = app.mostrar_captura(24, 46, "S39P")
    assert tarjeta.winfo_exists()
    app.update()
    assert not [i for i in tarjeta.find_all() if tarjeta.type(i) == "line" and tarjeta.itemcget(i, "dash")]  # sin avión ni estela
    fin = time.time() + 1.5
    while time.time() < fin:
        app.update()
        time.sleep(0.01)
    textos = [tarjeta.itemcget(i, "text") for i in tarjeta.find_all() if tarjeta.type(i) == "text"]
    assert textos == ["Rotación terminada", "24 de 46 líneas a poner a 0  ·  S39P"]
    tarjeta.event_generate("<Button-1>")
    assert not tarjeta.winfo_exists()


def test_captura_desactivada_con_las_animaciones(app):
    app.config["animacion_inicio"] = False
    assert app.mostrar_captura(1, 2, "S1") is None


def test_animacion_de_ticket_enviado(app):
    tarjeta = efectos.animar_envio(app, "Ticket TKT0001 enviado", "Power-Line con el Word")
    bombear(app, 0.6)
    assert tarjeta.winfo_exists() and tarjeta.winfo_ismapped()
    bombear(app, efectos.ENVIO_DURACION)
    assert len(tarjeta.find_all()) >= 4  # tarjeta, textos, círculo y check dibujados
    tarjeta.event_generate("<Button-1>")
    bombear(app, 0.1)
    assert not tarjeta.winfo_exists()
    app.config["animacion_inicio"] = False
    assert efectos.animar_envio(app, "x") is None


def test_ticket_terminado_anima_solo_si_sale_bien(app, monkeypatch):
    app.tabview.set("Reclamaciones")
    app.construir_pestana("Reclamaciones")
    m = app.reclamaciones_power_line
    animados = []
    monkeypatch.setattr(efectos, "animar_envio", lambda app, titulo, sub="": animados.append(titulo))
    monkeypatch.setattr(app_mod.messagebox, "showwarning", lambda *a, **k: None)
    m._ticket_terminado("del litigio 1", "TKT0001", None, None)
    m._ticket_terminado("del litigio 2", None, "fallo", None)
    m._ticket_terminado("del litigio 3", "TKT0003", None, "sin clip")
    assert animados == ["Ticket TKT0001 enviado"]


def test_boton_ocupado_con_paso_y_barra(app):
    boton = app.btn_rotacion
    texto = boton.cget("text")
    poner = efectos.marcar_ocupado(boton, "Cruzando", intervalo_ms=20)
    poner("Fila 500 de 1.000", 0.5)
    bombear(app, 0.1)
    assert "Fila 500 de 1.000" in boton.cget("text")
    barra = poner.estado["barra"]
    assert barra is not None and abs(barra.get() - 0.5) < 0.01
    poner("Guardando")
    bombear(app, 0.1)
    assert barra.cget("mode") == "indeterminate"
    boton.configure(text=texto)  # la tarea termina
    bombear(app, 0.1)
    assert poner.estado["barra"] is None and not barra.winfo_exists()


def test_campo_que_falta_tiembla_sin_ventana(app, monkeypatch):
    app.tabview.set("Comparador")
    app.construir_pestana("Comparador")
    app.update()
    ventanas = []
    monkeypatch.setattr(app_mod.messagebox, "showwarning", lambda *a, **k: ventanas.append(a))
    campo = app.pieza_nueva_entry
    campo.delete(0, "end")
    margen = campo.pack_info()["padx"]
    assert not app.cruzar_cascos("pieza_nueva")
    assert ventanas == [] and app.avisos.historial[-1] == ("aviso", "Selecciona el Excel de PIEZA NUEVA.")
    assert campo.cget("border_color") == app.color_texto_error
    posiciones = set()
    fin = time.time() + 0.5
    while time.time() < fin:
        app.update()
        posiciones.add(campo.pack_info()["padx"])
        time.sleep(0.005)
    assert len(posiciones) > 1 and campo.pack_info()["padx"] == margen  # se ha movido y vuelve a su sitio


def test_informe_anterior_desde_la_cabecera(app, monkeypatch):
    abiertos = []
    monkeypatch.setattr(app, "abrir_informe_anterior", lambda: abiertos.append(1))
    app.actualizar_resumen()
    app.tabview.set("Facturas")  # desde cualquier pestaña
    app.update()
    ficha = app.ficha_informe
    assert ficha.winfo_exists() and ficha.master is app.frame_resumen
    ficha.winfo_children()[-1]._label.event_generate("<Button-1>")  # donde cae el clic
    assert abiertos == [1]
