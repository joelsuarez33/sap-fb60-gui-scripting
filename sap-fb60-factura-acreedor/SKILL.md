---
name: "sap-fb60-factura-acreedor"
description: "Registra facturas de acreedor en SAP FB60 con SAP GUI Scripting (Python + pywin32) sobre una sesion ya logueada. Configurable por .env y JSON, completa sin grabar por defecto, valida saldo cero y bloquea productivo sin confirmacion explicita."
---

# FB60 — Registrar factura de acreedor (SAP GUI Scripting)

Script listo para usar en `scripts/fb60_post_invoice.py`, con la conexion en `scripts/sap_session.py`. Ver `sap-gui-scripting-base` para las reglas generales de scripting.

## Alcance y reglas

- Opera sobre una sesion SAP ya autenticada. Nunca scriptea el login ni maneja credenciales: si no hay sesion logueada, termina con error.
- Nada hardcodeado: sistema en `.env` (`config/.env.example`), datos de la factura en un JSON (`config/invoice.example.json`, sintetico).
- Por defecto completa la pantalla y no graba. `--save` graba. Si `SAP_SYSTEM_IS_PRODUCTION=true`, grabar exige ademas `--confirm-production`.
- Antes de tocar SAP valida que la suma de lineas iguale el importe de cabecera (saldo 0).
- Si la statusbar devuelve error (`E`/`A`), termina con codigo 1 y no reintenta.

## Mapeo de campos

| Campo JSON | Campo SAP | Nombre tecnico | Ubicacion |
|---|---|---|---|
| vendor | Acreedor | LIFNR | Cabecera |
| invoice_date | Fecha factura | BLDAT | Cabecera (`today`, YYYY-MM-DD o DD.MM.YYYY) |
| posting_date | Fecha contab. | BUDAT | Cabecera (opcional; SAP la propone) |
| doc_type | Clase de documento | BLART | Cabecera |
| reference | Referencia | XBLNR | Cabecera |
| amount | Importe | WRBTR | Cabecera (ocurrencia 0) |
| currency | Moneda | WAERS | Cabecera (opcional) |
| lines[].gl_account | Cuenta de mayor | HKONT | Linea i |
| lines[].amount | Importe | WRBTR | Linea i (ocurrencia i+1) |
| lines[].tax_code | Indicador de impuesto | MWSKZ | Linea i (opcional) |
| lines[].cost_center | Centro de coste | KOSTL | Linea i (opcional; obligatorio si la cuenta lo exige) |

Los campos se localizan por nombre tecnico y numero de ocurrencia en el arbol de controles. El orden depende de la version de SAP y de la variante de pantalla de cada sistema.

## Primera corrida en un sistema nuevo (obligatoria)

1. Copiar `config/.env.example` a `.env` y completar `SAP_SYSTEM` con la descripcion exacta de la conexion en SAP Logon. Usar un sistema de pruebas.
2. Iniciar sesion en SAP a mano.
3. `python scripts/fb60_post_invoice.py --discover` → revisar `campos_fb60.txt` y confirmar nombres y ocurrencias de la tabla de arriba.
4. `python scripts/fb60_post_invoice.py --invoice config/invoice.example.json` → completa sin grabar; revisar en pantalla.
5. Recien despues, con datos validos del sistema: `--save`.

## Uso

```bash
pip install -r requirements.txt
python scripts/fb60_post_invoice.py --invoice mi_factura.json            # completa sin grabar
python scripts/fb60_post_invoice.py --invoice mi_factura.json --save     # graba
python scripts/fb60_post_invoice.py --discover                           # vuelca campos
```

Salida exitosa: `OK documento <numero>`. Codigos: 0 ok, 1 error SAP, 2 error de configuracion.

## Pruebas sin SAP

```bash
pytest tests/
```

## Limites conocidos

- Varias lineas: el mapeo por ocurrencia asume que todas las lineas estan visibles en la tabla. Validar con `--discover` antes de cargar mas de una linea.
- Retenciones, condiciones de pago y datos de pestanas adicionales no estan cubiertos.
- Los valores del JSON de ejemplo son sinteticos: reemplazarlos por acreedor, cuenta, indicador de impuesto, centro de coste y clase de documento validos del sistema destino.
