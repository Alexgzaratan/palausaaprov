"""Lista de documentos de MADD simulada: el selector de perfil aparece con retraso, como en la web real."""
from datetime import date

import pytest

import app_automatizacion_optimizada as app_mod

PAGINA = """
<html><body>
<div id="zona"></div>
<script>
const zona = document.getElementById('zona');
function mostrarLista() {
  zona.innerHTML = `<select name="pageSize"><option>10 elementos por página</option><option>100 elementos por página</option></select>
  <table><tbody>
   <tr class="border-bottom"><td><a href="#">Factura 1048900594 15/12/2026</a></td><td class="text-center"><button>D</button></td></tr>
   <tr class="border-bottom"><td><a href="#">Factura 1048900001 14/12/2026</a></td><td class="text-center"><button>D</button></td></tr>
  </tbody></table>`;
}
setTimeout(() => {
  if (RECORDAR_PERFIL) { mostrarLista(); return; }
  zona.innerHTML = `<form><ng-select formcontrolname="profile"><span class="abrir">Seleccionar un perfil</span></ng-select>
    <div id="panel"></div>
    <button type="submit" disabled><i class="bi bi-check-circle"></i>Confirmar</button></form>`;
  const boton = zona.querySelector('button');
  zona.querySelector('.abrir').onclick = () => {
    document.getElementById('panel').innerHTML = '<div class="ng-dropdown-panel"><div class="ng-option">027073F - Gestión</div><div class="ng-option" id="piezas">027073F - Piezas de recambio</div></div>';
    document.getElementById('piezas').onclick = () => { boton.disabled = false; };
  };
  zona.querySelector('form').onsubmit = (e) => { e.preventDefault(); zona.innerHTML = 'Cargando...'; setTimeout(mostrarLista, 1500); };
}, RETRASO);
</script></body></html>
"""


@pytest.fixture
def pagina():
    sync_playwright = pytest.importorskip("playwright.sync_api").sync_playwright
    with sync_playwright() as p:
        try:
            navegador = p.chromium.launch(headless=True)
        except Exception as e:  # sin navegador de Playwright instalado
            pytest.skip(f"no hay Chromium para Playwright: {e}")
        page = navegador.new_page()
        yield page
        navegador.close()


def cargar(page, retraso_ms, recordar_perfil=False):
    page.set_content(PAGINA.replace("RECORDAR_PERFIL", "true" if recordar_perfil else "false").replace("RETRASO", str(retraso_ms)))


def test_espera_al_selector_de_perfil_que_aparece_tarde(pagina):
    cargar(pagina, 2500)
    app_mod._madd_seleccionar_perfil(pagina)
    assert app_mod._madd_enlaces_factura(pagina).count() == 2


def test_si_el_perfil_ya_estaba_elegido_va_directo_a_la_lista(pagina):
    cargar(pagina, 800, recordar_perfil=True)
    app_mod._madd_seleccionar_perfil(pagina)
    assert app_mod._madd_enlaces_factura(pagina).count() == 2


def test_lista_vacia_es_un_error_y_no_cero_facturas(pagina, tmp_path):
    pagina.set_content("<html><body><table><tbody></tbody></table></body></html>")
    with pytest.raises(RuntimeError, match="ninguna factura"):
        app_mod._madd_procesar_facturas_del_dia(pagina, {date(2026, 12, 15)}, tmp_path, lambda *a, **k: None)
