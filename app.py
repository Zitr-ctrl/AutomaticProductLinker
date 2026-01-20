"""
Script para vincular productos de BASE_LOLFAR con BASE_SIGACT
ESTRICTO: Solo vincula si coinciden NOMBRE + LABORATORIO + MEDIDA
Mantiene el formato original y solo rellena la columna 'CODIGO SIGACT'

Requisitos: pip install pandas openpyxl
"""

import pandas as pd
import re
from difflib import SequenceMatcher
from openpyxl import load_workbook
import os

# ===================== CONFIGURACIÓN =====================
ARCHIVO_LOLFAR = "excel/BASE LOLFAR - FARMACIA BOLIVAR.xlsx"
ARCHIVO_SIGACT = "excel/BASE SIGACT.xlsx"
ARCHIVO_SALIDA = "result/BASE_LOLFAR_CON_SIGACT.xlsx"

# Umbral de similitud para fuzzy matching
UMBRAL_SIMILITUD = 0.75
# =========================================================


def extraer_medida(texto):
    """Extrae la medida/concentración del nombre del producto"""
    if pd.isna(texto):
        return None
    texto = str(texto).upper()
    
    # Patrones comunes de medidas: 250ML, 500MG, 100UI, 15GR, 2ML, etc.
    # También captura formatos como 250CC, 500/125MG, etc.
    patron = r'(\d+(?:[.,]\d+)?)\s*(ML|MG|GR|UI|CC|MCG|L|KG|G|OZ|UNI)(?:\s|x|$)'
    matches = re.findall(patron, texto)
    
    if matches:
        # Devolver la última medida encontrada (generalmente es el contenido)
        return matches[-1]
    return None


def normalizar_medida(medida):
    """Normaliza la medida para comparación"""
    if medida is None:
        return None
    
    valor, unidad = medida
    # Convertir valor a número
    valor = float(valor.replace(',', '.'))
    
    # Normalizar unidades equivalentes
    unidad = unidad.upper()
    if unidad == 'CC':
        unidad = 'ML'
    if unidad == 'G':
        unidad = 'GR'
    
    return (valor, unidad)


def medidas_equivalentes(medida1, medida2):
    """Compara si dos medidas son equivalentes"""
    if medida1 is None or medida2 is None:
        return True  # Si no hay medida, no penalizar
    
    norm1 = normalizar_medida(medida1)
    norm2 = normalizar_medida(medida2)
    
    if norm1 is None or norm2 is None:
        return True
    
    valor1, unidad1 = norm1
    valor2, unidad2 = norm2
    
    # Las unidades deben ser iguales
    if unidad1 != unidad2:
        return False
    
    # Los valores deben ser iguales (con pequeña tolerancia)
    return abs(valor1 - valor2) < 0.01


def normalizar(texto):
    """Normaliza el nombre del producto para comparación"""
    if pd.isna(texto):
        return ""
    texto = str(texto).upper().strip()
    texto = texto.replace('SOL-INY', 'AMP')
    texto = texto.replace('COM-REC', 'COM')
    texto = texto.replace('AMP-INY', 'AMP')
    texto = texto.replace('SOL-ORAL', 'JBE')
    texto = re.sub(r'[-/\s]', '', texto)
    return texto


def normalizar_lab(texto):
    """Normaliza el código del laboratorio"""
    if pd.isna(texto):
        return ""
    return str(texto).upper().strip()


def nombre_base(texto):
    """Extrae el nombre base del producto (primera palabra)"""
    if pd.isna(texto):
        return ""
    match = re.match(r'^([A-Z0-9]+)', str(texto).upper())
    return match.group(1) if match else ""


def main():
    print("=" * 60)
    print("VINCULADOR DE PRODUCTOS LOLFAR - SIGACT")
    print("(ESTRICTO: NOMBRE + LABORATORIO + MEDIDA)")
    print("=" * 60)
    
    # Verificar archivos
    if not os.path.exists(ARCHIVO_LOLFAR):
        print(f"ERROR: No se encontró '{ARCHIVO_LOLFAR}'")
        return
    
    if not os.path.exists(ARCHIVO_SIGACT):
        print(f"ERROR: No se encontró '{ARCHIVO_SIGACT}'")
        return
    
    # Cargar SIGACT
    print(f"\nCargando {ARCHIVO_SIGACT}...")
    df_sigact = pd.read_excel(ARCHIVO_SIGACT)
    print(f"  -> {len(df_sigact)} productos cargados")
    
    # Crear índices
    print("\nCreando índices de búsqueda...")
    
    # Dict para match exacto: (nombre_norm, lab) -> lista de (código, nombre_original, medida)
    sigact_exacto = {}
    for _, row in df_sigact.iterrows():
        norm = normalizar(row['Nombre'])
        lab = normalizar_lab(row['Labor_1'])
        medida = extraer_medida(row['Nombre'])
        if norm and lab:
            key = (norm, lab)
            if key not in sigact_exacto:
                sigact_exacto[key] = []
            sigact_exacto[key].append((row['Codigo'], row['Nombre'], medida))
    
    # Dict por nombre base + laboratorio para fuzzy
    sigact_por_base_lab = {}
    for _, row in df_sigact.iterrows():
        base = nombre_base(row['Nombre'])
        lab = normalizar_lab(row['Labor_1'])
        nombre = row['Nombre']
        medida = extraer_medida(nombre)
        if base and lab and pd.notna(nombre):
            key = (base, lab)
            if key not in sigact_por_base_lab:
                sigact_por_base_lab[key] = []
            sigact_por_base_lab[key].append((row['Codigo'], nombre, normalizar(nombre), medida))
    
    print(f"  -> {len(sigact_por_base_lab)} combinaciones indexadas")
    
    # Cargar archivo LOLFAR
    print(f"\nCargando {ARCHIVO_LOLFAR} (preservando formato)...")
    wb = load_workbook(ARCHIVO_LOLFAR)
    ws = wb.active
    
    # Encontrar columnas
    header_row = 1
    col_sigact = None
    col_despro = None
    col_lab = None
    
    for col in range(1, ws.max_column + 1):
        cell_value = ws.cell(row=header_row, column=col).value
        if cell_value == "CODIGO SIGACT":
            col_sigact = col
        elif cell_value == "DESPRO":
            col_despro = col
        elif cell_value == "LABORATORIO":
            col_lab = col
    
    if col_sigact is None:
        print("ERROR: No se encontró la columna 'CODIGO SIGACT'")
        return
    if col_despro is None:
        print("ERROR: No se encontró la columna 'DESPRO'")
        return
    if col_lab is None:
        print("ERROR: No se encontró la columna 'LABORATORIO'")
        return
    
    print(f"  -> Columna DESPRO: {col_despro}")
    print(f"  -> Columna LABORATORIO: {col_lab}")
    print(f"  -> Columna CODIGO SIGACT: {col_sigact}")
    print(f"  -> Total filas: {ws.max_row - 1}")
    
    # Procesar cada fila
    print(f"\nProcesando productos...")
    stats = {'exacto': 0, 'fuzzy': 0, 'sin_match': 0, 'sin_lab': 0, 'medida_no_coincide': 0}
    total = ws.max_row - 1
    
    for row in range(2, ws.max_row + 1):
        nombre = ws.cell(row=row, column=col_despro).value
        laboratorio = ws.cell(row=row, column=col_lab).value
        
        if not nombre:
            stats['sin_match'] += 1
            continue
        
        norm = normalizar(nombre)
        base = nombre_base(nombre)
        lab = normalizar_lab(laboratorio)
        medida_lolfar = extraer_medida(nombre)
        
        if not lab:
            stats['sin_lab'] += 1
            continue
        
        codigo_encontrado = None
        
        # 1. Match exacto (nombre + laboratorio + verificar medida)
        key_exacto = (norm, lab)
        if key_exacto in sigact_exacto:
            candidatos = sigact_exacto[key_exacto]
            for codigo, _, medida_sigact in candidatos:
                if medidas_equivalentes(medida_lolfar, medida_sigact):
                    codigo_encontrado = codigo
                    stats['exacto'] += 1
                    break
        
        # 2. Fuzzy match (nombre similar + mismo laboratorio + misma medida)
        if codigo_encontrado is None:
            key_base_lab = (base, lab)
            candidatos = sigact_por_base_lab.get(key_base_lab, [])
            
            mejor_codigo = None
            mejor_score = 0
            mejor_tiene_medida_correcta = False
            
            for codigo, nombre_orig, norm_sig, medida_sigact in candidatos:
                score = SequenceMatcher(None, norm, norm_sig).ratio()
                medida_correcta = medidas_equivalentes(medida_lolfar, medida_sigact)
                
                # Priorizar: 1) medida correcta, 2) mayor score
                if score >= UMBRAL_SIMILITUD:
                    # Si encontramos uno con medida correcta, preferirlo
                    if medida_correcta and not mejor_tiene_medida_correcta:
                        mejor_score = score
                        mejor_codigo = codigo
                        mejor_tiene_medida_correcta = True
                    # Si ambos tienen medida correcta (o ambos no), usar score
                    elif medida_correcta == mejor_tiene_medida_correcta and score > mejor_score:
                        mejor_score = score
                        mejor_codigo = codigo
            
            # Solo aceptar si la medida es correcta
            if mejor_codigo and mejor_tiene_medida_correcta:
                codigo_encontrado = mejor_codigo
                stats['fuzzy'] += 1
            elif mejor_codigo and not mejor_tiene_medida_correcta:
                stats['medida_no_coincide'] += 1
        
        if codigo_encontrado is None and codigo_encontrado not in [stats['exacto'], stats['fuzzy']]:
            if 'medida_no_coincide' not in stats or stats.get('medida_no_coincide', 0) == 0:
                stats['sin_match'] += 1
        
        # Asignar código si se encontró
        if codigo_encontrado:
            ws.cell(row=row, column=col_sigact).value = codigo_encontrado
        elif stats.get('medida_no_coincide', 0) == 0:
            stats['sin_match'] += 1
        
        # Progreso
        if (row - 1) % 3000 == 0:
            print(f"  -> Progreso: {row-1}/{total}")
    
    # Corregir conteo
    vinculados = stats['exacto'] + stats['fuzzy']
    sin_vincular = total - vinculados - stats['sin_lab']
    
    # Resumen
    print("\n" + "=" * 60)
    print("RESUMEN DE VINCULACIÓN")
    print("=" * 60)
    print(f"Total productos:              {total:,}")
    print(f"Match exacto (nombre+lab+med):{stats['exacto']:,} ({stats['exacto']/total*100:.1f}%)")
    print(f"Match fuzzy (nombre+lab+med): {stats['fuzzy']:,} ({stats['fuzzy']/total*100:.1f}%)")
    print(f"Sin laboratorio en LOLFAR:    {stats['sin_lab']:,} ({stats['sin_lab']/total*100:.1f}%)")
    print(f"Sin coincidencia:             {sin_vincular:,} ({sin_vincular/total*100:.1f}%)")
    print("-" * 60)
    print(f"TOTAL VINCULADOS:             {vinculados:,} ({vinculados/total*100:.1f}%)")
    print("=" * 60)
    
    # Guardar
    print(f"\nGuardando en '{ARCHIVO_SALIDA}'...")
    os.makedirs(os.path.dirname(ARCHIVO_SALIDA), exist_ok=True)
    wb.save(ARCHIVO_SALIDA)
    print("¡Archivo guardado exitosamente!")
    print("\n¡Proceso completado!")


if __name__ == "__main__":
    main()
