# Sap_traslados

Aplicativo Streamlit que empareja los traslados entre cuentas (salida negativa / entrada positiva, mismo día y mismo valor) y genera un Excel listo para el script de SAP.

## Uso
```
pip install -r requirements.txt
streamlit run app.py
```
Carga el Excel de movimientos (columnas `CUENTA`, `FECHA`, `CONCEPTO`, `VALOR`). La relación de cuentas está en `cuentas_conciliacion.xlsx`; actualízala si cambia una cuenta.

## Excel de salida
| Hoja | Contenido |
|---|---|
| `SAP` | Una fila por traslado (valor positivo, referencia `Tras XXXX a YYYY`, cuenta contable débito/crédito). |
| `Movimientos` | Los dos movimientos de cada traslado (salida y entrada) con su cuenta contable. Doble de filas que `SAP`. |
| `Pendientes` | Movimientos que no encontraron contrapartida. |
| `Excepciones` | Solo si existe: traslados con una cuenta sin cuenta contable (no van a `SAP`). |

La lógica está en `logica.py` (sin dependencia de Streamlit); `app.py` es solo la interfaz.
