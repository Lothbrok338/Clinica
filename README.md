# Conciliador Clínica (QuickClínica v2)

Conciliación mensual de ingresos de la Clínica: NETVALLE vs ATC (establecimiento 408851) vs extractos BNB (Clínica y general), con generación del asiento SAP.
Sin base de datos: los archivos se procesan en memoria y se descartan.

## Variables en Railway
- `APP_USER`, `APP_PASSWORD`: credenciales de ingreso (no van en el código).
- `SESSION_SECRET`: clave para firmar la sesión.

## Reglas
- Efectivo diario = NETVALLE (no anulado) − ATC **bruto**. ATC se concilia por neto diario QR+POS.
- Coincidencia por importe exacto, ventana D..D+3 (efectivo) / D..D+4 (ATC), operación bancaria de uso único.
- **Fecha de corte**: los cierres posteriores quedan como *pendientes de regularización* y no entran al asiento.
- Las decisiones manuales tienen prioridad y nunca se sobrescriben. Si hay un conflicto, se emite una alerta.
- SAP: el formato replica el asiento real 1400001741. Controles: completitud contra NETVALLE y DEBE = HABER.

## Local
```bash
pip install -r requirements.txt
APP_USER=usuario APP_PASSWORD=clave uvicorn app.main:app --reload
```
