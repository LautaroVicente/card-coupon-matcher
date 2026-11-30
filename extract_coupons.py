#!/usr/bin/env python3
"""
AUTOMATIZADOR DE EXTRACCIÓN DE CUPONES - VERSIÓN SIMPLIFICADA
Transforma bloc de notas (PDF copiado) → Excel limpio + Lista de cupones

Uso: 
  python automatizar_cupones.py datos_brutos.txt
  python automatizar_cupones.py Visa_Debito.pdf
"""

import pandas as pd
import sys
import io

# Configurar salida para evitar errores de codificación con emojis en Windows
if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

from datetime import datetime
from pathlib import Path
import re


ALERTAS_LIQUIDACION: list[dict[str, str]] = []

PATRON_MONTO_NEGATIVO = re.compile(
    r"(?<!\d)-\s*\d{1,3}(?:\.\d{3})*,\d{2}|\(\s*\d{1,3}(?:\.\d{3})*,\d{2}\s*\)"
)

PATRONES_ALERTA = [
    ("CARGO POSNET", re.compile(r"\bcargo\s+posnet\b|\bposnet\b", re.IGNORECASE)),
    ("CARGO INTERNACIONAL", re.compile(r"\bcargo\s+internacional\b|\binternacional\b", re.IGNORECASE)),
    ("DEVOLUCION", re.compile(r"\bdevoluci[oó]n\b|\breintegro\b|\brefund\b|\bchargeback\b", re.IGNORECASE)),
    ("REVERSO / AJUSTE", re.compile(r"\brevers[ao]\b|\bajuste\b|\banulaci[oó]n\b", re.IGNORECASE)),
]


def es_fecha_valida(valor):
    """Valida fechas tipo DD/MM/YY o DD/MM/YYYY para años 2025-2026."""
    texto = str(valor).strip()
    if not re.fullmatch(r'\d{2}/\d{2}/(\d{2}|\d{4})', texto):
        return False
    return texto.endswith(('/25', '/26', '/2025', '/2026'))


def es_cupon_valido(valor):
    """Valida cupones de 4 dígitos."""
    texto = str(valor).strip()
    return texto.isdigit() and len(texto) == 4


def es_lote_valido(valor):
    """Valida lotes numéricos, típicamente de 3 dígitos."""
    texto = str(valor).strip()
    return texto.isdigit() and 2 <= len(texto) <= 4


def convertir_monto(valor):
    """Convierte montos argentinos a float."""
    texto = str(valor).strip().replace('.', '').replace(',', '.')
    return float(texto)


def es_monto_valido(valor):
    """Valida montos con formato monetario argentino, no números intermedios."""
    texto = str(valor).strip()
    return bool(re.fullmatch(r'\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}', texto))


def extraer_fila_flexible(row):
    """Fallback conservador para filas del PDF con corrimientos de columnas."""
    tokens = [str(x).strip() for x in row if pd.notna(x) and str(x).strip()]
    if not tokens:
        return None

    fecha_idx = None
    for idx, token in enumerate(tokens):
        if es_fecha_valida(token):
            fecha_idx = idx
            break
    if fecha_idx is None:
        return None

    for lote_idx in range(fecha_idx + 1, len(tokens) - 2):
        lote_str = tokens[lote_idx]
        if not es_lote_valido(lote_str):
            continue
        for cupon_idx in range(lote_idx + 1, len(tokens) - 1):
            cupom_str = tokens[cupon_idx]
            if not es_cupon_valido(cupom_str):
                continue
            for monto_idx in range(cupon_idx + 1, len(tokens)):
                monto_str = tokens[monto_idx]
                if "." not in monto_str or "," not in monto_str:
                    continue
                try:
                    monto = convertir_monto(monto_str)
                except Exception:
                    continue
                return {
                    "fecha": tokens[fecha_idx],
                    "lote": lote_str,
                    "cupon": cupom_str,
                    "monto": monto,
                }
    return None


def detectar_alertas_liquidacion(texto):
    """Busca cargos raros o montos negativos en el texto crudo del PDF."""
    alertas = []
    vistos = set()

    for numero_linea, linea in enumerate(texto.splitlines(), 1):
        linea_limpia = linea.strip()
        if not linea_limpia:
            continue

        motivo = None
        if PATRON_MONTO_NEGATIVO.search(linea_limpia):
            motivo = "MONTO_NEGATIVO"
        else:
            for nombre, patron in PATRONES_ALERTA:
                if patron.search(linea_limpia):
                    motivo = nombre
                    break

        if motivo:
            clave = (motivo, linea_limpia)
            if clave in vistos:
                continue
            vistos.add(clave)
            alertas.append(
                {
                    "motivo": motivo,
                    "linea": linea_limpia,
                    "numero_linea": str(numero_linea),
                }
            )

    return alertas

def leer_archivo(archivo):
    """Lee TXT o PDF automáticamente"""
    
    print(f"[1/5] Leyendo archivo: {archivo}")
    
    # Si es PDF, extraer texto
    if archivo.lower().endswith('.pdf'):
        try:
            import pdfplumber
            print("   ℹ️  Extrayendo texto del PDF...")
            with pdfplumber.open(archivo) as pdf:
                contenido = ""
                for page_num, page in enumerate(pdf.pages, 1):
                    text = page.extract_text()
                    if text:
                        contenido += text + "\n"
            if not contenido.strip():
                raise ValueError("El PDF no contiene texto extraíble")
            print(f"   ✓ PDF procesado ({len(pdf.pages)} páginas)")
            global ALERTAS_LIQUIDACION
            ALERTAS_LIQUIDACION = detectar_alertas_liquidacion(contenido)
            if ALERTAS_LIQUIDACION:
                print(f"   ⚠️  Se detectaron {len(ALERTAS_LIQUIDACION)} posibles situaciones raras en la liquidación")
                for alerta in ALERTAS_LIQUIDACION[:10]:
                    print(
                        f"      ⚠️  [{alerta['motivo']}] línea {alerta['numero_linea']}: {alerta['linea']}"
                    )
                if len(ALERTAS_LIQUIDACION) > 10:
                    print(f"      ⚠️  ... y {len(ALERTAS_LIQUIDACION) - 10} más")
            else:
                print("   ✅ No se detectaron montos negativos ni cargos raros en la liquidación")
        except ImportError:
            print("❌ Error: pdfplumber no instalado")
            print("   Instala con: pip install pdfplumber")
            print("\n💡 Alternativa: Copia el PDF al Bloc de Notas")
            print("   1. Abre PDF → Ctrl+A → Ctrl+C")
            print("   2. Bloc Notas → Ctrl+V → Guardar como 'datos.txt'")
            print("   3. Ejecuta: python automatizar_cupones.py datos.txt")
            sys.exit(1)
    else:
        # Leer TXT con manejo de diferentes encodings
        try:
            with open(archivo, 'r', encoding='utf-8') as f:
                contenido = f.read()
        except UnicodeDecodeError:
            try:
                with open(archivo, 'r', encoding='latin-1') as f:
                    contenido = f.read()
                print("   ℹ️  Archivo leído con encoding latin-1")
            except:
                with open(archivo, 'r', encoding='cp1252') as f:
                    contenido = f.read()
                print("   ℹ️  Archivo leído con encoding cp1252")
    
    # Separar por líneas
    lineas = contenido.split('\n')
    
    # Procesar cada línea: separar SOLO por espacios (NO por comas, porque están en montos como 30.000,00)
    datos = []
    for linea in lineas:
        if linea.strip():
            # Separar SOLO por espacios en blanco
            fila = linea.strip().split()
            datos.append(fila)
    
    # Crear DataFrame
    df = pd.DataFrame(datos)
    
    print(f"   ✓ Archivo leído: {len(df)} filas, {len(df.columns)} columnas")
    
    return df

def encontrar_columnas_clave(df):
    """Identifica automáticamente dónde están fechas, lotes, cupones y montos"""
    
    print(f"[2/5] Identificando estructura (fechas, lotes, cupones, montos)...")
    
    col_fechas = None
    col_lotes = None
    col_cupones = None
    col_montos = None
    fila_inicio = None
    
    # Buscar fila donde comienzan transacciones (contiene "Venta ctdo")
    for idx, row in df.iterrows():
        row_str = ' '.join(str(x) for x in row if pd.notna(x))
        if 'Venta' in row_str and 'ctdo' in row_str:
            fila_inicio = idx
            print(f"   ✓ Transacciones comienzan en fila {idx}")
            break
    
    if fila_inicio is None:
        raise ValueError("No se encontraron transacciones (busca 'Venta ctdo')")
    
    # Analizar primeras filas de transacciones para identificar estructura
    muestra = df.iloc[fila_inicio:fila_inicio+10]
    
    # Buscar columna de fechas (contiene "/")
    for col_idx in range(len(df.columns)):
        for val in muestra[col_idx]:
            val_str = str(val).strip()
            # Buscar patrón de fecha DD/MM/YY o fecha tipo datetime
            if es_fecha_valida(val_str):
                col_fechas = col_idx
                print(f"   ✓ Fechas encontradas en columna {col_idx}")
                break
        if col_fechas:
            break
    
    # En VISA el lote está inmediatamente a la izquierda del cupón.
    if col_fechas is not None:
        col_lotes = col_fechas + 2
        print(f"   ✓ Lotes en columna {col_lotes} (2 a la derecha de fechas)")
        col_cupones = col_fechas + 3
        print(f"   ✓ Cupones en columna {col_cupones} (3 a la derecha de fechas)")
    
    # Montos: buscar la PRIMERA columna después del cupón que tenga formato XXX.XXX,XX
    # Estructura típica: Venta ctdo FECHA TÉRMINO LOTE CUPÓN PLAN STD MONTO ...
    # Si cupón está en [5], entonces monto está más adelante (típicamente en [8])
    if col_cupones:
        for col_idx in range(col_cupones + 1, len(df.columns)):
            montos_encontrados = 0
            for val in muestra[col_idx]:
                val_str = str(val).strip()
                # Buscar patrón de dinero: XXX.XXX,XX o XX.XXX,XX
                if '.' in val_str and ',' in val_str:
                    try:
                        # Convertir formato "30.000,00" a número
                        num = float(val_str.replace('.', '').replace(',', '.'))
                        if num > 1000:  # Montos típicamente > 1000
                            montos_encontrados += 1
                    except:
                        pass
            if montos_encontrados >= 1:  # Cambio: 3 → 1 para soportar VISA con resúmenes intercalados
                col_montos = col_idx
                print(f"   ✓ Montos encontrados en columna {col_idx} (formato dinero: XXX.XXX,XX)")
                break
    
    # Fallback: si no encontró con formato dinero, buscar números grandes después del cupón
    if col_montos is None and col_cupones:
        for col_idx in range(col_cupones + 2, min(col_cupones + 8, len(df.columns))):
            montos_encontrados = 0
            for val in muestra[col_idx]:
                try:
                    num = float(str(val).replace(',', '.'))
                    if num > 5000:  # Montos típicamente > 5000
                        montos_encontrados += 1
                except:
                    pass
            if montos_encontrados >= 3:
                col_montos = col_idx
                print(f"   ✓ Montos encontrados en columna {col_idx}")
                break
    
    return fila_inicio, col_fechas, col_lotes, col_cupones, col_montos

def limpiar_y_extraer_cupones(df, fila_inicio, col_fechas, col_lotes, col_cupones, col_montos):
    """Extrae y limpia lotes, cupones y montos válidos."""
    
    print(f"[3/5] Extrayendo y limpiando cupones...")
    
    cupones_data = []
    cupones_unicos = set()
    lotes_unicos = set()
    
    for idx in range(fila_inicio, len(df)):
        row = df.iloc[idx]
        procesado = False

        try:
            fecha_str = str(row[col_fechas]).strip()
            if not es_fecha_valida(fecha_str):
                raise ValueError("fila fuera de estructura rigida")

            lote_str = str(row[col_lotes]).strip()
            if not es_lote_valido(lote_str):
                raise ValueError("fila fuera de estructura rigida")

            cupom_str = str(row[col_cupones]).strip()
            if not es_cupon_valido(cupom_str):
                raise ValueError("fila fuera de estructura rigida")

            monto_str = str(row[col_montos]).strip()
            if not es_monto_valido(monto_str):
                raise ValueError("monto no monetario en estructura rigida")
            try:
                monto = convertir_monto(monto_str)
            except:
                monto = None
            
            cupones_data.append({
                'Fecha': fecha_str,
                'Lote': lote_str,
                'Cupón': cupom_str,
                'Monto': monto
            })
            
            cupones_unicos.add(cupom_str)
            lotes_unicos.add(lote_str)
            procesado = True
            
        except Exception:
            pass

        if procesado:
            continue

        fallback = extraer_fila_flexible(row)
        if fallback is None:
            continue

        fecha_str = str(fallback["fecha"]).strip()
        lote_str = str(fallback["lote"]).strip()
        cupom_str = str(fallback["cupon"]).strip()
        monto = fallback["monto"]

        if not (es_fecha_valida(fecha_str) and es_lote_valido(lote_str) and es_cupon_valido(cupom_str)):
            continue

        cupones_data.append({
            'Fecha': fecha_str,
            'Lote': lote_str,
            'Cupón': cupom_str,
            'Monto': monto
        })

        cupones_unicos.add(cupom_str)
        lotes_unicos.add(lote_str)
    
    print(f"   ✓ Cupones extraídos: {len(cupones_data)}")
    print(f"   ✓ Lotes únicos: {len(lotes_unicos)}")
    print(f"   ✓ Cupones únicos: {len(cupones_unicos)}")

    df_cupones = pd.DataFrame(cupones_data)
    total_monto = float(df_cupones["Monto"].fillna(0).sum()) if not df_cupones.empty else 0.0
    print(f"   ✓ Total monto extraído: $ {total_monto:,.2f}")

    total_negativos = int((pd.to_numeric(df_cupones["Monto"], errors="coerce") < 0).sum()) if not df_cupones.empty else 0
    if total_negativos:
        print(f"   ⚠️  Se detectaron {total_negativos} montos negativos dentro de los cupones extraídos")

    return df_cupones, cupones_unicos, lotes_unicos

def generar_archivos_salida(df_cupones, cupones_unicos, lotes_unicos, archivo_entrada):
    """Genera los archivos de salida (Excel, lista, informe)"""
    
    print(f"[4/5] Generando archivos de salida...")
    
    # Determinar nombre base del archivo
    base_name = Path(archivo_entrada).stem
    
    # 1. Excel limpio
    archivo_excel = f"{base_name}_CUPONES_LIMPIOS.xlsx"
    df_cupones.to_excel(archivo_excel, index=False, sheet_name='Cupones')
    print(f"   ✓ Guardado: {archivo_excel}")

    total_monto = float(df_cupones["Monto"].fillna(0).sum()) if not df_cupones.empty else 0.0
    
    # 2. Lista de cupones únicos
    archivo_lista = f"{base_name}_CUPONES_UNICOS.txt"
    with open(archivo_lista, 'w') as f:
        for cupom in sorted(cupones_unicos):
            f.write(cupom + '\n')
    print(f"   ✓ Guardado: {archivo_lista}")
    
    # 3. Informe
    archivo_informe = f"{base_name}_INFORME.txt"
    with open(archivo_informe, 'w', encoding='utf-8') as f:
        f.write("=" * 70 + "\n")
        f.write("INFORME DE EXTRACCIÓN DE CUPONES\n")
        f.write("=" * 70 + "\n\n")
        
        f.write(f"Archivo de entrada: {archivo_entrada}\n")
        f.write(f"Fecha de procesamiento: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")
        
        f.write("RESULTADOS:\n")
        f.write(f"  Total de registros procesados: {len(df_cupones)}\n")
        f.write(f"  Lotes únicos encontrados: {len(lotes_unicos)}\n")
        f.write(f"  Cupones únicos encontrados: {len(cupones_unicos)}\n\n")
        f.write(f"  Total monto extraído: $ {total_monto:,.2f}\n\n")
        if ALERTAS_LIQUIDACION:
            f.write("ALERTAS DETECTADAS EN EL PDF:\n")
            for alerta in ALERTAS_LIQUIDACION:
                f.write(
                    f"  ⚠️  [{alerta['motivo']}] línea {alerta['numero_linea']}: {alerta['linea']}\n"
                )
            f.write("\n")
        else:
            f.write("ALERTAS DETECTADAS EN EL PDF:\n")
            f.write("  ✅ No se detectaron montos negativos ni cargos raros.\n\n")
        
        f.write("CUPONES ENCONTRADOS (ordenados):\n")
        for i, cupom in enumerate(sorted(cupones_unicos), 1):
            f.write(f"  {i:4d}. {cupom}\n")
        
        f.write("\n" + "=" * 70 + "\n")
    
    print(f"   ✓ Guardado: {archivo_informe}")
    
    return archivo_excel, archivo_lista, archivo_informe

def main():
    """Función principal"""
    
    print("\n" + "=" * 70)
    print("AUTOMATIZADOR DE EXTRACCIÓN DE CUPONES - v2.0")
    print("=" * 70 + "\n")
    
    # Verificar argumentos
    if len(sys.argv) < 2:
        print("❌ Error: Se requiere el archivo de entrada")
        print("\nUso: python automatizar_cupones.py archivo.txt")
        print("  o: python automatizar_cupones.py archivo.pdf\n")
        print("💡 Instrucciones:")
        print("  1. Abre el PDF (ej: Visa_Debito.pdf)")
        print("  2. Ctrl+A (selecciona todo) → Ctrl+C (copia)")
        print("  3. Abre Bloc de Notas → Ctrl+V (pega)")
        print("  4. Ctrl+S → Guarda como 'datos_brutos.txt'")
        print("  5. Ejecuta: python automatizar_cupones.py datos_brutos.txt\n")
        sys.exit(1)
    
    archivo = sys.argv[1]
    
    # Verificar que el archivo existe
    if not Path(archivo).exists():
        print(f"❌ Error: Archivo no encontrado: {archivo}\n")
        sys.exit(1)
    
    try:
        # Paso 1: Procesar archivo
        df = leer_archivo(archivo)
        
        # Paso 2: Identificar estructura
        fila_inicio, col_fechas, col_lotes, col_cupones, col_montos = encontrar_columnas_clave(df)
        
        # Paso 3: Extraer cupones
        df_cupones, cupones_unicos, lotes_unicos = limpiar_y_extraer_cupones(
            df, fila_inicio, col_fechas, col_lotes, col_cupones, col_montos
        )
        
        # Paso 4: Generar archivos de salida
        archivo_excel, archivo_lista, archivo_informe = generar_archivos_salida(
            df_cupones, cupones_unicos, lotes_unicos, archivo
        )
        
        # Resumen final
        print(f"\n[5/5] ✓ PROCESO COMPLETADO EXITOSAMENTE\n")
        print("=" * 70)
        print("ARCHIVOS GENERADOS:")
        print(f"  1. {archivo_excel}")
        print(f"     → Tabla con cupones y montos (lista para auditar)")
        print(f"\n  2. {archivo_lista}")
        print(f"     → Lista de {len(cupones_unicos)} cupones únicos")
        print(f"\n  3. {archivo_informe}")
        print(f"     → Resumen y estadísticas de la extracción")
        print(f"\n  Total monto extraído: $ {df_cupones['Monto'].fillna(0).sum():,.2f}")
        print("=" * 70 + "\n")
        
    except Exception as e:
        print(f"\n❌ Error: {str(e)}\n")
        print("💡 Ayuda: Si el archivo es PDF, asegúrate de tener pdfplumber instalado:")
        print("   pip install pdfplumber\n")
        print("   O usa el método manual: copia del PDF al Bloc de Notas → guarda como .txt")
        sys.exit(1)

if __name__ == "__main__":
    main()
