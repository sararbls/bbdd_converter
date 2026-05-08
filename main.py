#!/usr/bin/env python3
"""
Procesa un archivo 'BBDD [Empresa].xlsx' y genera un Excel con las columnas:
Nombre, Empresa, Email, attribute_1
"""

import sys
import re
import os
import pandas as pd



def normalizar(texto):
    """Convierte a minúsculas y elimina acentos para comparación."""
    if not isinstance(texto, str):
        return ""
    texto = texto.lower().strip()
    replacements = {'á': 'a', 'é': 'e', 'í': 'i', 'ó': 'o', 'ú': 'u', 'ü': 'u', 'ñ': 'n'}
    for orig, repl in replacements.items():
        texto = texto.replace(orig, repl)
    return texto


def es_columna_nombre(col):
    """Detecta si una columna corresponde a 'nombre' en cualquier variante."""
    col_n = normalizar(col)
    # Patrones que contienen 'nombre' o 'nombres' como parte del texto
    return bool(re.search(r'\bnombres?\b', col_n))


def es_columna_email(col):
    """Detecta si una columna corresponde a 'email' o 'correo' en cualquier variante."""
    col_n = normalizar(col)
    # Patrones: email, e-mail, correo, correos, mail, e mail
    return bool(re.search(r'\b(e[\s\-]?mails?|correos?|mails?)\b', col_n))


def extraer_empresa(nombre_archivo):
    """Extrae el nombre de empresa del patrón 'BBDD [Empresa].xlsx'."""
    base = os.path.basename(nombre_archivo)
    # Quitar extensión
    base = os.path.splitext(base)[0]
    # Buscar patrón BBDD [Empresa] o BBDD Empresa
    match = re.match(r'BBDD\s+\[(.+?)\]', base, re.IGNORECASE)
    if match:
        return match.group(1).strip()
    match = re.match(r'BBDD\s+(.+)', base, re.IGNORECASE)
    if match:
        return match.group(1).strip()
    return base  # fallback: nombre completo del archivo sin extensión


def procesar_hoja(df, empresa):
    """Procesa una hoja y devuelve el DataFrame de salida, o None si no tiene las columnas."""
    df.columns = [str(c).strip() for c in df.columns]

    candidatos_nombre = [c for c in df.columns if es_columna_nombre(c)]
    candidatos_email  = [c for c in df.columns if es_columna_email(c)]

    if not candidatos_nombre or not candidatos_email:
        return None, None, None

    col_nombre = candidatos_nombre[0]
    col_email  = candidatos_email[0]

    df_out = pd.DataFrame()
    df_out['Nombre']      = df[col_nombre].fillna('').astype(str)
    df_out['Empresa']     = empresa
    df_out['Email']       = df[col_email].fillna('').astype(str)
    df_out['attribute_1'] = df_out['Nombre'].apply(lambda x: x.title())

    df_out = df_out[~((df_out['Nombre'] == '') & (df_out['Email'] == ''))]
    df_out = df_out.reset_index(drop=True)

    return df_out, col_nombre, col_email


def procesar_archivo(input_path, output_dir):
    xl = pd.ExcelFile(input_path)
    empresa = extraer_empresa(input_path)
    print(f"✅ Empresa extraída: '{empresa}'")
    print(f"   Hojas encontradas: {xl.sheet_names}\n")

    archivos_generados = []
    hojas_sin_datos = []

    for hoja in xl.sheet_names:
        df = xl.parse(hoja, dtype=str)
        df_out, col_nombre, col_email = procesar_hoja(df, empresa)

        if df_out is None:
            hojas_sin_datos.append(hoja)
            print(f"⚠️  Hoja '{hoja}': no se encontraron columnas de Nombre/Email — omitida.")
            continue

        print(f"✅ Hoja '{hoja}':")
        print(f"   Columna Nombre: '{col_nombre}' | Columna Email: '{col_email}'")
        print(f"   Registros: {len(df_out)}")

        # Nombre del archivo: NombreHoja_NombreEmpresa.xlsx
        nombre_seguro = re.sub(r'[\\/*?:"<>|]', '_', f"{hoja}_{empresa}")
        output_path = os.path.join(output_dir, f"{nombre_seguro}.xlsx")
        df_out.to_excel(output_path, index=False, engine='openpyxl')
        print(f"   Guardado: {output_path}\n")
        archivos_generados.append(output_path)

    if hojas_sin_datos:
        print(f"⚠️  Hojas omitidas por falta de columnas: {hojas_sin_datos}")

    print(f"\n✅ Total de archivos generados: {len(archivos_generados)}")
    return archivos_generados


def main():
    if len(sys.argv) < 2:
        print("Uso: python procesar_bbdd.py 'BBDD [Empresa].xlsx' [carpeta_output]")
        print()
        print("Ejemplos:")
        print("  python procesar_bbdd.py 'BBDD [Acme Corp].xlsx'")
        print("  python procesar_bbdd.py 'BBDD [Acme Corp].xlsx' resultados/")
        sys.exit(1)

    input_path = sys.argv[1]

    if not os.path.exists(input_path):
        print(f"❌ Archivo no encontrado: {input_path}")
        sys.exit(1)

    output_dir = sys.argv[2] if len(sys.argv) >= 3 else os.path.dirname(os.path.abspath(input_path))
    os.makedirs(output_dir, exist_ok=True)

    procesar_archivo(input_path, output_dir)


if __name__ == '__main__':
    main()
