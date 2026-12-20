# Automated Financial Reporting System

Automatización de informes de ejecución presupuestaria con Python, Pandas, Excel y Word. Proyecto de portafolio orientado a Finanzas Corporativas y Business Intelligence.

## Problema de negocio

El control presupuestario requiere consolidar información de distintas unidades empresariales, calcular desviaciones y preparar informes de seguimiento. Elaborar documentos de forma manual puede generar trabajo repetitivo e inconsistencias.

## Solución

El programa valida la base de datos, consolida presupuesto y gasto por unidad empresarial, calcula indicadores financieros y genera informes de Word con interpretaciones y recomendaciones según los resultados.

La base utilizada es sintética: contiene 600 registros correspondientes a 50 sedes, 12 unidades de gasto y un único periodo (noviembre de 2026). No representa información de una empresa real.

## Resultados

| Indicador | Resultado |
| --- | ---: |
| Registros procesados | 600 |
| Sedes analizadas | 50 |
| Informes generados | 13 |
| Presupuesto | S/ 11,639,600.00 |
| Gasto ejecutado | S/ 11,592,993.03 |
| Desviación presupuestaria | −S/ 46,606.97 |
| Ejecución | 99.60% |

Aunque el gasto consolidado es inferior al presupuesto, seis de las doce unidades presentan excesos netos. Distribución registra el mayor, con S/ 47,653.33. Se recomienda revisar las partidas responsables antes de definir acciones correctivas.

En una prueba real en el entorno local, el programa generó los 13 informes en 0.54 segundos. El tiempo depende del equipo y no constituye una comparación con un proceso manual.

## Estructura del proyecto

```text
Script.py
Datos_Financieros.xlsx
Plantilla_Consolidada.docx
requirements.txt
Reportes_Consolidados/
```

## Instalación y ejecución (Windows)

Entorno probado: Python 3.14. Desde la raíz del repositorio, ejecutar en PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python Script.py
```

El programa genera un informe corporativo y doce informes por unidad en `Reportes_Consolidados/`. Todos los documentos de ejemplo se pueden regenerar con el script.

## Tecnologías

- Python: automatización y lógica de negocio.
- Pandas: validación, agrupación y consolidación de datos.
- Excel: base de información financiera.
- DocxTemplate: generación de informes de Word.

## Limitaciones

Esta versión trabaja con un único periodo y moneda PEN. Las interpretaciones se generan mediante reglas programadas; no sustituyen la revisión del analista financiero. El conjunto de datos es simulado.

**Autor:** Robert Mendoza
