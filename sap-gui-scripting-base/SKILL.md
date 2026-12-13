---
name: "sap-gui-scripting-base"
description: "Reglas base para scripts Python de SAP GUI Scripting: conexion a una sesion ya logueada (sistema configurable por .env), sesion extra que se cierra al final, chequeo de statusbar, correccion de grabaciones .vbs y export a Excel."
---

# SAP GUI Scripting — base estandar

Aplicar siempre que haya que escribir o convertir (desde una grabacion .vbs) un script que opere SAP GUI.

## Configuracion

Nada hardcodeado. El sistema se lee de variables de entorno (`.env` local con python-dotenv; `.env` fuera del repo):

```
SAP_SYSTEM=                     # descripcion exacta de la conexion en SAP Logon
SAP_SYSTEM_IS_PRODUCTION=false  # true -> grabar exige confirmacion explicita
SAP_LOGON_LNK=                  # opcional: acceso directo a SAP Logon
```

La implementacion de referencia de la conexion es `sap-fb60-factura-acreedor/scripts/sap_session.py`.

## Reglas fijas

1. Lenguaje: Python + pywin32. Las grabaciones .vbs se convierten a Python.
2. Entregar el script completo, no parches parciales.
3. Conexion SAP:
   - Si SAP Logon no esta corriendo y hay `SAP_LOGON_LNK`, lanzarlo y reintentar el scripting engine.
   - Trabajar solo sobre una conexion ya logueada a `SAP_SYSTEM`. **Nunca scriptear el login ni manejar credenciales.** Si no hay sesion logueada, fallar con un mensaje claro.
   - Abrir una sesion NUEVA (`CreateSession`) y trabajar en ella. Al terminar, cerrar solo esa sesion y verificar que se cerro (si `CloseSession` no la elimina, mandar `/i`).
   - Si la conexion ya tiene 6 sesiones (maximo SAP), reutilizar una existente: primero una ociosa en menu inicial (`SESSION_MANAGER`/`SMEN`/`S000`), si no la ultima con `Busy=False`. Esa sesion no se cierra al final.
4. Toda transaccion con prefijo `/n`. Chequear statusbar (`E`/`A` -> error) despues de cada paso critico. Cerrar popups antes de empezar.
5. Fragilidad de grabaciones a corregir siempre:
   - Fechas hardcodeadas -> dinamicas o parametrizadas.
   - Variantes/filas elegidas por indice -> por nombre, con fallback configurable al indice.
   - Scrolls, `setFocus`, `caretPosition`, `setColSize` -> eliminar.
   - Seleccion multiple: boton borrar todo (`btn[16]`) + cargar valores; no pegar del portapapeles.
   - Campos en tabstrips que cambian entre sistemas -> localizar por nombre tecnico recorriendo el arbol de controles.
6. Export a Excel (List > Export > Spreadsheet):
   - El popup de formato puede no aparecer: si ya existe `wnd[1]/usr/ctxtDY_PATH`, saltearlo.
   - Path destino en `DY_PATH` (con `\` final) y `btn[11]` (reemplazar).
   - Esperar a que el tamano del archivo quede estable y copiar/leer antes de tocar Excel.
   - Cerrar el libro via COM es best-effort: nunca aborta el flujo. Usar `win32com.client.dynamic.Dispatch`, try/except y reintentos.
   - Antes de exportar: intentar cerrar el libro y borrar el archivo previo; si sigue bloqueado, fallar.
7. Configuracion arriba del script o en `.env`; `sys.exit(1)` ante error (apto para Programador de tareas / Power Automate). Mensajes de error con tipo de excepcion: `"{}: {}".format(type(exc).__name__, exc)`.
8. Seguridad: nunca credenciales en el script ni en el repo. Repos publicos solo con datos sinteticos. Escaneo de secretos (gitleaks) en pre-commit o CI.
9. Grabar en un sistema productivo exige una confirmacion explicita en la corrida (flag), nunca por defecto.

## Bloque export Excel + lock (copiar tal cual cuando haya bajada)

```python
import pythoncom
import win32com.client.dynamic

def _excel_activo():
    """Excel en ejecucion con dispatch dinamico (sin gencache), o None."""
    try:
        unk = pythoncom.GetActiveObject("Excel.Application")
        return win32com.client.dynamic.Dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
    except Exception:
        return None


def cerrar_libro_excel(ruta, espera_seg=0):
    """Best-effort: nunca levanta excepcion. True si cerro el libro."""
    ruta = os.path.normcase(os.path.abspath(ruta))
    limite = time.time() + espera_seg
    pythoncom.CoInitialize()
    try:
        while True:
            try:
                xl = _excel_activo()
                if xl is not None:
                    for k in range(xl.Workbooks.Count, 0, -1):
                        wb = xl.Workbooks.Item(k)
                        if os.path.normcase(os.path.abspath(str(wb.FullName))) == ruta:
                            wb.Close(False)
                            if xl.Workbooks.Count == 0:
                                xl.Quit()
                            return True
            except Exception:
                pass   # Excel ocupado/inicializando: reintentar
            if time.time() >= limite:
                return False
            time.sleep(1)
    finally:
        pythoncom.CoUninitialize()


def esperar_archivo(ruta, timeout):
    limite = time.time() + timeout
    previo = -1
    while time.time() < limite:
        if os.path.exists(ruta):
            tam = os.path.getsize(ruta)
            if tam > 0 and tam == previo:
                return
            previo = tam
        time.sleep(2)
    raise TimeoutError("No se genero {} en {}s.".format(ruta, timeout))


def exportar_lista(s, carpeta, archivo):
    s.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()
    if not existe(s, "wnd[1]/usr/ctxtDY_PATH"):
        s.findById("wnd[1]/tbar[0]/btn[0]").press()
    s.findById("wnd[1]/usr/ctxtDY_PATH").text = carpeta.rstrip("\\") + "\\"
    s.findById("wnd[1]/usr/ctxtDY_FILENAME").text = archivo
    s.findById("wnd[1]/tbar[0]/btn[11]").press()
```

Orden obligatorio tras exportar: `esperar_archivo` → copiar/leer → `cerrar_libro_excel(ruta, espera_seg=15)`.

## Estructura del main

```python
def main():
    cfg = sap.leer_config_sap()
    sesion = con = None; es_extra = False
    try:
        sesion, con, es_extra = sap.obtener_sesion(cfg)
        # ... pasos de la transaccion ...
        return 0
    except Exception as exc:
        print("ERROR: {}: {}".format(type(exc).__name__, exc), file=sys.stderr)
        return 1
    finally:
        if sesion is not None:
            sap.cerrar_sesion_extra(sesion, con, es_extra)

if __name__ == "__main__":
    sys.exit(main())
```
