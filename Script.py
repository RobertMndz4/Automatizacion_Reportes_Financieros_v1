import pandas as pd

from datetime import datetime
from docxtpl import DocxTemplate
from pathlib import Path
from time import perf_counter

# Rutas de los archivos del proyecto
carpeta = Path(__file__).resolve().parent
plantilla = carpeta / "Plantilla_Consolidada.docx"
reportes = carpeta / "Reportes_Consolidados"


# Validar la información de entrada
def validar_datos(df):
    columnas = ["Centro_Costo", "Sede", "Unidad", "Periodo", "Moneda",
                "Presupuesto", "Gasto_Real"]

    # Comprobar que existan todas las columnas
    if not set(columnas).issubset(df.columns):
        raise ValueError("Faltan columnas obligatorias en la base de datos.")

    if df.empty or df[columnas].isna().any().any():
        raise ValueError("La base está vacía o contiene datos faltantes.")

    if df["Centro_Costo"].duplicated().any():
        raise ValueError("Existen centros de costo duplicados.")

    if df["Periodo"].nunique() != 1 or set(df["Moneda"]) != {"PEN"}:
        raise ValueError("Los datos deben corresponder a un único periodo y estar en soles.")

    if (df[["Presupuesto", "Gasto_Real"]] < 0).any().any():
        raise ValueError("La base contiene importes negativos.")


# Calcular los indicadores financieros
def calcular_indicadores(datos):
    # Sumar los importes de todos los registros correspondientes
    presupuesto = round(datos["Presupuesto"].sum(), 2)
    gasto_real = round(datos["Gasto_Real"].sum(), 2)
    desviacion = round(gasto_real - presupuesto, 2)

    # Los porcentajes se calculan sobre los totales, no promediando las filas
    if presupuesto > 0:
        desviacion_pct = f"{desviacion / presupuesto:+.2%}"
        ejecucion = f"{gasto_real / presupuesto:.2%}"
    else:
        desviacion_pct = "No aplica"
        ejecucion = "No aplica"
    return presupuesto, gasto_real, desviacion, desviacion_pct, ejecucion


# Generar la interpretación según el resultado
def interpretar_resultado(presupuesto, gasto_real, desviacion, ejecucion):
    # Interpretar el resultado consolidado
    if presupuesto == 0:
        estado = "Gasto sin presupuesto" if gasto_real > 0 else "Sin presupuesto ni gasto"
        analisis = (f"El importe ejecutado asciende a S/ {gasto_real:,.2f} sin presupuesto "
                    "asignado. El porcentaje de ejecución no es calculable.")
        recomendacion = "Verificar la asignación presupuestaria y la autorización de los gastos registrados."

    elif desviacion > 0:
        estado = "Sobrepresupuesto"
        analisis = (f"La ejecución consolidada alcanza el {ejecucion}, con un exceso de gasto "
                    f"de S/ {desviacion:,.2f} respecto al presupuesto del periodo.")
        recomendacion = "Revisar las principales desviaciones y evaluar acciones correctivas con los responsables de gasto."

    elif desviacion < 0:
        estado = "Por debajo del presupuesto"
        analisis = (f"La ejecución consolidada alcanza el {ejecucion}. El gasto se sitúa "
                    f"S/ {abs(desviacion):,.2f} por debajo del presupuesto del periodo.")
        recomendacion = "Revisar los compromisos pendientes para distinguir posibles eficiencias de gastos postergados."

    else:
        estado = "Dentro del presupuesto"
        analisis = f"La ejecución consolidada alcanza el {ejecucion}, sin desviación monetaria neta."
        recomendacion = "Mantener el seguimiento de los gastos y revisar las diferencias entre los grupos individuales."
    return estado, analisis, recomendacion


# Generar un informe reutilizando las funciones anteriores
def generar_reporte(datos, nombre, alcance, agrupacion, nombre_archivo, constantes):
    presupuesto, gasto_real, desviacion, desviacion_pct, ejecucion = calcular_indicadores(datos)
    estado, analisis, recomendacion = interpretar_resultado(presupuesto, gasto_real, desviacion, ejecucion)

    # Identificar dónde se originan las principales desviaciones
    resumen = datos.groupby(agrupacion)[["Presupuesto", "Gasto_Real"]].sum()
    resumen["Desviacion"] = (resumen["Gasto_Real"] - resumen["Presupuesto"]).round(2)
    excesos = resumen[resumen["Desviacion"] > 0]
    etiqueta = "unidades" if agrupacion == "Unidad" else "sedes"

    if not excesos.empty:
        mayor_exceso = excesos["Desviacion"].idxmax()
        monto_exceso = excesos.loc[mayor_exceso, "Desviacion"]
        detalle = (f"Se identificó sobrepresupuesto en {len(excesos)} de {len(resumen)} {etiqueta}. "
                   f"El mayor exceso neto corresponde a {mayor_exceso}: S/ {monto_exceso:,.2f}.")
    else:
        detalle = f"Ninguna de las {len(resumen)} {etiqueta} presenta un exceso neto de gasto."

    # Cobertura y datos para Word
    cobertura = f"{datos['Sede'].nunique()} sedes, {len(datos)} registros"
    if alcance == "Corporativo":
        cobertura += f", {datos['Unidad'].nunique()} unidades"

    contenido = {
        "area": nombre,
        "alcance": alcance,
        "cobertura": cobertura,
        "presupuesto": f"S/ {presupuesto:,.2f}",
        "gasto_real": f"S/ {gasto_real:,.2f}",
        "desviacion": f"S/ {desviacion:,.2f}",
        "desviacion_pct": desviacion_pct,
        "ejecucion": ejecucion,
        "estado": estado,
        "analisis": analisis,
        "detalle": detalle,
        "recomendacion": recomendacion
    }
    contenido.update(constantes)

    doc = DocxTemplate(plantilla)
    doc.render(contenido, autoescape=True)
    doc.save(reportes / nombre_archivo)


# Ejecutar el proceso completo
def main():
    inicio = perf_counter()

    # Leer y validar la base
    df = pd.read_excel(carpeta / "Datos_Financieros.xlsx", sheet_name="Datos")
    validar_datos(df)

    if not plantilla.exists():
        raise FileNotFoundError("No se encuentra Plantilla_Consolidada.docx.")

    reportes.mkdir(exist_ok=True)

    constantes = {
        "analista": "Robert Mendoza",
        "fecha": datetime.today().strftime("%d/%m/%Y"),
        "periodo": df["Periodo"].iloc[0]
    }

    # 1. Informe corporativo: todos los registros, desglosados por unidad
    generar_reporte(df, "Consolidado general", "Corporativo", "Unidad",
                    "00_Informe_General.docx", constantes)

    # 2. Informes de las unidades: agrupar por unidad y comparar sus sedes
    for numero, (unidad, datos_unidad) in enumerate(df.groupby("Unidad"), start=1):
        generar_reporte(datos_unidad, unidad, "Unidad empresarial", "Sede",
                        f"{numero:02d}_Informe_{unidad}.docx", constantes)

    tiempo = perf_counter() - inicio

    print("Proceso finalizado correctamente.")
    print(f"Registros procesados: {len(df)}")
    print(f"Sedes analizadas: {df['Sede'].nunique()}")
    print(f"Informes por unidad: {df['Unidad'].nunique()}")
    print(f"Total de informes generados: {df['Unidad'].nunique() + 1}")
    print(f"Tiempo de ejecución: {tiempo:.2f} segundos")


if __name__ == "__main__":
    main()

