"""Script de AutoHotkey v2 que graba en Quiter los cargos de una factura Stellantis (lo lanza Álex, nunca la app sola).

Los cargos van dentro del propio .ahk (AutoHotkey no lee JSON). La calibración y las capturas de los avisos son
comunes a todas las facturas y están en la carpeta base (FACTURAS STELLANTIS)."""
import os
import subprocess
from pathlib import Path

NOMBRE_INI = "quiter_calibracion.ini"
CARPETA_AVISOS = "avisos_quiter"  # capturas .png de los avisos de Quiter (ImageSearch)

# Puntos a calibrar: (clave, lo que se le pide a Álex)
PUNTOS = (
    ("puerta", "la PUERTA (abrir documento)"),
    ("nuevo", "DOCUMENTO NUEVO"),
    ("cuenta", "el campo CUENTA"),
    ("envio", "el campo CÓD. ENVÍO"),
    ("tab_texto", "la pestaña TEXTO"),
    ("cuadro", "el CUADRO de texto"),
    ("tab_detalle", "la pestaña DETALLE"),
    ("fpago", "el campo F. PAGO"),
    ("marca1", "MARCA de la línea 1"),
    ("marca2", "MARCA de la línea 2"),
    ("dto1", "DTO. de la línea 1"),
    ("xroja", "la X ROJA (cancelar el documento)"),
    ("aceptar", "ACEPTAR del aviso al cancelar"),
    ("envio_mail", "cerrar la ventana ENVIO MAIL"),
)


def ruta_autohotkey():
    for base in (os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("LOCALAPPDATA", "")):
        for relativa in (r"AutoHotkey\v2\AutoHotkey64.exe", r"AutoHotkey\AutoHotkey64.exe", r"Programs\AutoHotkey\v2\AutoHotkey64.exe"):
            ruta = Path(base) / relativa
            if base and ruta.exists():
                return str(ruta)
    return None


def cadena(valor):
    """Literal de cadena de AutoHotkey v2."""
    texto = str(valor).replace("`", "``").replace('"', '`"').replace("\r", "").replace("\n", "`n")
    return f'"{texto}"'


def _cargo(c):
    total = f"{c['tot']:.2f}".replace(".", ",")
    lineas = ", ".join(f"[{cadena(ref)}, {cadena(cant)}, {cadena(dto)}]" for ref, cant, dto in c["lin"])
    return (f"    {{n: {int(c['n'])}, alb: {cadena(c['alb'])}, cta: {cadena(c['cta'])}, nom: {cadena(c['nom'])}, env: {cadena(c['env'])}, "
            f"fp: {cadena(c['fp'])}, tot: {cadena(total)}, texto: {cadena(c['texto'])}, "
            f"aviso: {cadena(c.get('aviso', ''))}, lin: [{lineas}]}}")


def generar(cargos, numero_factura, carpeta_factura, carpeta_base):
    """Escribe cargos_<nº>.ahk en la carpeta de la factura y devuelve su ruta."""
    carpeta_factura, carpeta_base = Path(carpeta_factura), Path(carpeta_base)
    carpeta_factura.mkdir(parents=True, exist_ok=True)
    (carpeta_base / CARPETA_AVISOS).mkdir(parents=True, exist_ok=True)
    puntos = ",\n".join(f"    [{cadena(clave)}, {cadena(texto)}]" for clave, texto in PUNTOS)
    script = (PLANTILLA
              .replace("@@FACTURA@@", cadena(numero_factura))
              .replace("@@CARPETA@@", cadena(str(carpeta_factura)))
              .replace("@@INI@@", cadena(str(carpeta_base / NOMBRE_INI)))
              .replace("@@AVISOS@@", cadena(str(carpeta_base / CARPETA_AVISOS)))
              .replace("@@PUNTOS@@", puntos)
              .replace("@@CARGOS@@", ",\n".join(_cargo(c) for c in cargos)))
    ruta = carpeta_factura / f"cargos_{numero_factura}.ahk"
    ruta.write_text(script, encoding="utf-8-sig")
    return ruta


def validar(ruta):
    """Comprueba que AutoHotkey entiende el script sin ejecutarlo. Devuelve (ok, mensaje) o (None, motivo) si no hay AutoHotkey."""
    exe = ruta_autohotkey()
    if not exe:
        return None, "AutoHotkey v2 no está instalado"
    r = subprocess.run([exe, "/ErrorStdOut", "/Validate", str(ruta)], capture_output=True, timeout=60,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return r.returncode == 0, (r.stdout + r.stderr).decode("utf-8", "replace").strip()


def lanzar(ruta, *argumentos):
    exe = ruta_autohotkey()
    if exe:
        subprocess.Popen([exe, str(ruta), *argumentos], cwd=str(Path(ruta).parent))
    else:
        os.startfile(str(ruta))


PLANTILLA = r'''#Requires AutoHotkey v2.0
#SingleInstance Force
; Cargos de la factura Stellantis generados por Palausa Aprovisionamiento.
; Uso: doble clic (pregunta desde qué cargo empezar) · argumento "calibrar" · argumento "prueba" · o un número de cargo.
; Esc para el script en cualquier momento. Pausa lo detiene y lo reanuda.

; ===================== ESPERAS (milisegundos): ajustables =====================
ESPERA := Map(
    "puerta", 3000,          ; tras pulsar la puerta
    "documento", 4000,       ; tras Documento nuevo
    "cuenta", 4000,          ; tras escribir la cuenta (antes del Enter del aviso de forma de pago)
    "envio", 3000,           ; tras el código de envío
    "referencia", 4000,      ; tras escribir la referencia de una línea
    "cantidad", 2000,        ; tras la cantidad
    "grabar_aviso", 5000,    ; tras F12 + Enter
    "grabado", 22000,        ; tras el segundo Enter, mientras Quiter graba
    "envio_mail", 7000,      ; tras cerrar ENVIO MAIL
    "clic", 350,             ; pausa corta tras cada clic
    "tecla", 150,            ; pausa corta tras cada tecla
    "pantalla_vacia", 60000  ; máximo esperando a que Quiter quede libre antes de abrir otro cargo
)
MAX_LINEAS := 14             ; líneas que se ven en el detalle sin desplazarse (para poner los descuentos con clic)
TEXTOS_AVISO := ["precio de venta es menor", "Existencias", "No se puede guardar", "MARCA ORIGEN"]
; ==============================================================================

FACTURA := @@FACTURA@@
CARPETA := @@CARPETA@@
INI := @@INI@@
AVISOS := @@AVISOS@@
REGISTRO := CARPETA "\log_cargos_" FACTURA ".csv"
CAPTURAS := CARPETA "\capturas"

PUNTOS := [
@@PUNTOS@@
]

CARGOS := [
@@CARGOS@@
]

CoordMode "Mouse", "Client"
CoordMode "Pixel", "Screen"
SetTitleMatchMode 2
SetKeyDelay 30, 30
global EXE := "", BASE := Map(), DOC := Map(), CAPTURADO := false, GRABADOS := 0, PENDIENTES := 0

Esc::ExitApp
Pause::Pause -1

argumento := A_Args.Length ? A_Args[1] : ""
if (argumento = "calibrar" || !FileExist(INI)) {
    Calibrar()
    if (argumento = "calibrar")
        ExitApp
}
EXE := IniRead(INI, "ventana", "exe", "")
if (EXE = "" || !WinExist("ahk_exe " EXE)) {
    MsgBox "No encuentro Quiter abierto (" EXE "). Ábrelo, déjalo en la pantalla principal y vuelve a lanzar el script.", "Cargos " FACTURA, "Icon!"
    ExitApp
}
prueba := (argumento = "prueba") || IniRead(INI, "estado", "probado", "0") != "1"
inicio := IsInteger(argumento) ? Integer(argumento) : SiguienteCargo()
if (!IsInteger(argumento) && !prueba) {
    r := InputBox("Factura " FACTURA ": " CARGOS.Length " cargos.`nEmpezar en el cargo nº:", "Cargos " FACTURA, "w300 h130", inicio)
    if (r.Result != "OK" || !IsInteger(r.Value))
        ExitApp
    inicio := Integer(r.Value)
}
DirCreate CAPTURAS
if !FileExist(REGISTRO)
    FileAppend "n;albaran;cuenta;estado;motivo;hora`n", REGISTRO, "UTF-8"
TomarBase()

for c in CARGOS {
    if (c.n < inicio)
        continue
    resultado := HacerCargo(c, prueba)
    if (resultado = "prueba") {
        if (MsgBox("MODO PRUEBA: el cargo " c.n " (cuenta " c.cta ", albarán " c.alb ") está en pantalla SIN GRABAR.`n`n"
            . "Comprueba que el total es " c.tot " €.`n`n¿Está todo bien?", "Cargos " FACTURA, "YesNo Icon?") != "Yes") {
            MsgBox "No se ha grabado nada. Corrige la calibración o las esperas y vuelve a lanzarlo.", "Cargos " FACTURA
            ExitApp
        }
        IniWrite "1", INI, "estado", "probado"
        if (MsgBox("¿Grabo este cargo y sigo con los demás?", "Cargos " FACTURA, "YesNo Icon?") != "Yes")
            ExitApp
        Grabar(c)
        prueba := false
    }
}
MsgBox "Terminado.`n`nGrabados: " GRABADOS "`nPendientes: " PENDIENTES "`n`nDetalle en " REGISTRO, "Cargos " FACTURA, "Iconi"
ExitApp

; ----------------------------------------------------------------------------

Calibrar() {
    global CAPTURADO
    MsgBox "CALIBRACIÓN`n`nQuiter sin maximizar y con su tamaño de siempre.`nPara cada punto que se pida: pon el ratón encima y pulsa F8.`n`n"
        . "Puedes ir haciendo clic tú para llegar a cada pantalla (solo F8 marca el punto).`nPara los campos, abre un documento de salida.", "Calibrar Quiter", "Iconi"
    Hotkey "F8", MarcarPunto, "On"
    for p in PUNTOS {
        CAPTURADO := false
        while !CAPTURADO {
            ToolTip "(" A_Index "/" PUNTOS.Length ") Ratón sobre " p[2] " y pulsa F8"
            Sleep 60
        }
        MouseGetPos , , &ventana
        if (A_Index = 1)
            IniWrite WinGetProcessName(ventana), INI, "ventana", "exe"
        WinActivate ventana
        WinWaitActive ventana, , 2
        MouseGetPos &x, &y
        IniWrite x, INI, "puntos", p[1] "_x"
        IniWrite y, INI, "puntos", p[1] "_y"
    }
    Hotkey "F8", "Off"
    ToolTip
    IniWrite "0", INI, "estado", "probado"
    MsgBox "Calibración guardada. La próxima vez el script hará primero un cargo de prueba sin grabar.", "Calibrar Quiter", "Iconi"
}

MarcarPunto(*) {
    global CAPTURADO := true
}

P(clave) {
    x := IniRead(INI, "puntos", clave "_x", "")
    y := IniRead(INI, "puntos", clave "_y", "")
    if (x = "" || y = "") {
        MsgBox "Falta calibrar el punto «" clave "». Lanza el script con el argumento calibrar.", "Cargos " FACTURA, "Icon!"
        ExitApp
    }
    return [Integer(x), Integer(y)]
}

Activar() {
    WinActivate "ahk_exe " EXE
    if !WinWaitActive("ahk_exe " EXE, , 3) {
        MsgBox "No consigo poner Quiter delante. Se para el script.", "Cargos " FACTURA, "Icon!"
        ExitApp
    }
}

Clic(clave) {
    p := P(clave)
    Activar()
    Click p[1], p[2]
    Sleep ESPERA["clic"]
}

ClicFila(clave, fila) {
    base := P(clave = "marca" ? "marca1" : "dto1")
    m1 := P("marca1"), m2 := P("marca2")
    Activar()
    Click base[1] + (fila - 1) * (m2[1] - m1[1]), base[2] + Round((fila - 1) * (m2[2] - m1[2]))
    Sleep ESPERA["clic"]
}

Teclas(teclas) {
    Activar()
    Send teclas
    Sleep ESPERA["tecla"]
}

Escribir(texto) {
    Activar()
    SendText texto
    Sleep ESPERA["tecla"]
}

Ventanas() {
    lista := Map()
    for hwnd in WinGetList("ahk_exe " EXE)
        if (WinGetStyle(hwnd) & 0x10000000)  ; visibles
            lista[hwnd] := true
    return lista
}

TomarBase() {
    global BASE := Ventanas()
}

; Ventana o aviso inesperado: texto de aviso, ventana nueva de Quiter o una de las capturas de la carpeta de avisos.
AvisoEnPantalla(conocidas) {
    for hwnd in Ventanas()
        if !conocidas.Has(hwnd) {
            texto := ""
            try texto := WinGetTitle(hwnd) " " WinGetText(hwnd)
            for t in TEXTOS_AVISO
                if InStr(texto, t)
                    return "aviso: " t
            return "ventana inesperada: " Trim(SubStr(texto, 1, 80))
        }
    if DirExist(AVISOS)
        Loop Files AVISOS "\*.png" {
            try {
                if ImageSearch(&fx, &fy, 0, 0, A_ScreenWidth, A_ScreenHeight, "*40 " A_LoopFileFullPath)
                    return "aviso: " A_LoopFileName
            }
        }
    return ""
}

EsperarPantallaVacia() {
    fin := A_TickCount + ESPERA["pantalla_vacia"]
    while (A_TickCount < fin) {
        actuales := Ventanas(), extra := false
        for hwnd in actuales
            if !BASE.Has(hwnd)
                extra := true
        if !extra
            return true
        Sleep 1000
    }
    return false
}

Anotar(c, estado, motivo := "") {
    global GRABADOS, PENDIENTES
    if (estado = "grabado")
        GRABADOS += 1
    else
        PENDIENTES += 1
    FileAppend c.n ";" c.alb ";" c.cta ";" estado ";" StrReplace(motivo, ";", ",") ";" FormatTime(, "dd/MM/yyyy HH:mm:ss") "`n", REGISTRO, "UTF-8"
}

Cancelar(c, motivo) {
    Clic("xroja")
    Sleep 1500
    Clic("aceptar")
    Sleep 2500
    Anotar(c, "pendiente", motivo)
}

Captura(ruta) {
    comando := 'powershell -NoProfile -WindowStyle Hidden -Command "Add-Type -AssemblyName System.Windows.Forms,System.Drawing; '
        . '$b=[System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $i=New-Object System.Drawing.Bitmap $b.Width,$b.Height; '
        . '$g=[System.Drawing.Graphics]::FromImage($i); $g.CopyFromScreen($b.Location,[System.Drawing.Point]::Empty,$b.Size); '
        . '$i.Save(' Chr(39) ruta Chr(39) ')"'
    try RunWait comando, , "Hide"
}

SiguienteCargo() {
    if !FileExist(REGISTRO)
        return 1
    hecho := 0
    Loop Read REGISTRO {
        campos := StrSplit(A_LoopReadLine, ";")
        if (campos.Length >= 4 && IsInteger(campos[1]) && campos[4] = "grabado")
            hecho := Max(hecho, Integer(campos[1]))
    }
    return hecho + 1
}

HacerCargo(c, prueba) {
    global DOC
    if (c.aviso != "")
        return Anotar(c, "pendiente", c.aviso)
    if (c.fp = "")
        return Anotar(c, "pendiente", "sin forma de pago")
    if (c.lin.Length > MAX_LINEAS && ConDescuento(c))
        return Anotar(c, "pendiente", c.lin.Length " líneas con descuento: no caben en pantalla para poner el Dto. con clic")
    if !EsperarPantallaVacia() {
        MsgBox "Quiter no ha quedado libre (sigue abierta alguna ventana del cargo anterior). Se para el script para no abrir otro cargo encima.", "Cargos " FACTURA, "Icon!"
        ExitApp
    }
    ToolTip "Cargo " c.n "/" CARGOS.Length " · cuenta " c.cta " · albarán " c.alb, 10, 10
    Clic("puerta"), Sleep(ESPERA["puerta"])
    Clic("nuevo"), Sleep(ESPERA["documento"])
    Clic("cuenta"), Teclas("{End}+{Home}"), Escribir(c.cta), Teclas("{Enter}"), Sleep(ESPERA["cuenta"]), Teclas("{Enter}")
    if (c.env != "")
        Clic("envio"), Escribir(c.env), Teclas("{Enter}"), Sleep(ESPERA["envio"])
    DOC := Ventanas()  ; desde aquí, cualquier ventana nueva es un aviso
    Clic("tab_texto"), Clic("cuadro"), Escribir(c.texto)
    Clic("tab_detalle"), Clic("fpago"), Teclas("{End}+{Home}"), Escribir(c.fp), Teclas("{Enter}")
    ; 1) Todas las líneas con el teclado: un clic en la Marca de la línea 1 y, tras el último Enter de cada línea,
    ;    Quiter baja solo a la Marca de la siguiente (así da igual cuántas líneas tenga el cargo).
    ClicFila("marca", 1)
    for i, l in c.lin {
        Teclas("{Enter}"), Escribir(l[1]), Teclas("{Enter}"), Sleep(ESPERA["referencia"])
        Escribir(l[2]), Teclas("{Enter}"), Sleep(ESPERA["cantidad"]), Teclas("{Enter}")
        motivo := AvisoEnPantalla(DOC)
        if (motivo != "")
            return Cancelar(c, motivo " (línea " i ": " l[1] ")")
    }
    ; 2) Los descuentos, con clic en su fila (el cargo solo llega aquí con descuentos si todas sus líneas caben en pantalla).
    if ConDescuento(c) {
        for i, l in c.lin
            if (l[3] != "")
                ClicFila("dto", i), Teclas("{End}+{Home}"), Escribir(l[3]), Teclas("{Enter}")
        motivo := AvisoEnPantalla(DOC)
        if (motivo != "")
            return Cancelar(c, motivo " (descuentos)")
    }
    motivo := AvisoEnPantalla(DOC)
    if (motivo != "")
        return Cancelar(c, motivo)
    Captura(CAPTURAS "\cargo_" Format("{:03}", c.n) "_" c.alb ".png")
    ToolTip
    if prueba
        return "prueba"
    return Grabar(c)
}

ConDescuento(c) {
    for l in c.lin
        if (l[3] != "")
            return true
    return false
}

Grabar(c) {
    Teclas("{F12}"), Teclas("{Enter}"), Sleep(ESPERA["grabar_aviso"]), Teclas("{Enter}"), Sleep(ESPERA["grabado"])
    Clic("envio_mail"), Sleep(ESPERA["envio_mail"])
    Anotar(c, "grabado", "total esperado " c.tot " €")
}
'''
