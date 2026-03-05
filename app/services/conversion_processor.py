# # app/services/conversion_processor.py

# import pandas as pd
# import re
# import secrets
# import string
# import io
# from typing import Set, Tuple, Dict, Optional

# from .excel_cleaners import (
#     normalize_text_value,
#     clean_unit_value,
#     IGV_FACTOR,
#     process_product_code,
#     to_number,
#     _is_null,
#     apply_rounding
# )

# # Constantes
# ROW_ID_COL = "__ROW_ID__"

# # ============================================================
# # FUNCIONES DE LIMPIEZA
# # ============================================================
# def limpiar_valor_numerico(valor, default=0.0) -> float:
#     if pd.isna(valor):
#         return default
    
#     s = str(valor).strip()
#     if not s or s.upper() == "NAN" or s.upper() == "NULL":
#         return default
    
#     s_limpio = re.sub(r"[^\d.-]", "", s)
    
#     try:
#         num = float(s_limpio)
#         if num < 0:
#             return default
#         return num
#     except:
#         return default


# def generar_codigo_automatico(existentes: set) -> str:
#     caracteres = string.ascii_uppercase + string.digits
#     while True:
#         codigo = "CM" + ''.join(secrets.choice(caracteres) for _ in range(10))
#         if codigo not in existentes:
#             existentes.add(codigo)
#             return codigo


# def limpiar_codigo_producto(valor, existentes: set) -> str:
#     resultado = process_product_code(valor, existentes)
#     return resultado["codigo_final"]


# def limpiar_codigo_barra(valor, existentes: set) -> str:
#     if pd.isna(valor) or not str(valor).strip():
#         return ""
    
#     s = str(valor).strip().upper()
    
#     if re.search(r'[^A-Z0-9]', s):
#         return ""
    
#     if s.startswith('-'):
#         return ""
    
#     if len(s) < 4:
#         return ""
    
#     if s in existentes:
#         return ""
    
#     existentes.add(s)
#     return s


# def limpiar_marca_modelo(valor, default="S/M") -> str:
#     if pd.isna(valor) or not str(valor).strip():
#         return default
    
#     s = str(valor).strip()
#     if s.upper() == "NAN" or s.upper() == "NULL":
#         return default
    
#     return s


# # ============================================================
# # LECTURA DE EXCEL
# # ============================================================
# def leer_excel_conversion(input_path: str) -> pd.DataFrame:
#     df_raw = pd.read_excel(input_path, header=None)
    
#     headers = df_raw.iloc[3].fillna('').astype(str).str.strip().values
#     data = df_raw.iloc[4:].copy()
#     data.columns = headers
#     data = data.dropna(how='all').reset_index(drop=True)
#     data[ROW_ID_COL] = range(5, 5 + len(data))
    
#     return data


# def encontrar_columna_exacta(columnas, nombre_buscar):
#     nombre_buscar_upper = nombre_buscar.upper()
#     for i, col in enumerate(columnas):
#         col_str = str(col) if pd.notna(col) else ""
#         if col_str.upper() == nombre_buscar_upper:
#             return i
#     return None


# # ============================================================
# # FUNCIÓN PRINCIPAL (GENERA EXCEL DE CONVERSIÓN)
# # ============================================================
# def generar_excel_conversion_bytes(
#     input_path: str, 
#     selected_row_ids: set[int] = None,
#     apply_igv_cost: bool = False,
#     apply_igv_sale: bool = False,
#     is_selva: bool = False,
#     tienda_nombre: str = "Tienda1",
#     round_numeric: Optional[int] = None,
#     warehouse_id: Optional[int] = None,
# ) -> tuple[bytes, dict]:
    
#     # 1. Leer Excel
#     df = leer_excel_conversion(input_path)
#     before_rows = len(df)
    
#     # 2. Filtrar selección
#     # 2. Filtrar selección
#     if selected_row_ids and len(selected_row_ids) > 0:
#         wanted = set(int(x) for x in selected_row_ids)

#         # 🔥 Calcular IDs de todas las filas que están en algún grupo duplicado
#         ids_en_grupos_nombre = set()
#         if "NOMBRE DEL PRODUCTO" in df.columns:
#             s = df["NOMBRE DEL PRODUCTO"].astype(str).str.strip()
#             dup_mask = s.ne("") & df["NOMBRE DEL PRODUCTO"].duplicated(keep=False)
#             ids_en_grupos_nombre = set(df.loc[dup_mask, ROW_ID_COL].astype(int))

#         ids_en_grupos_codigo = set()
#         if "CODIGO DEL PRODUCTO" in df.columns:
#             s_cod = df["CODIGO DEL PRODUCTO"].astype(str).str.strip()
#             dup_mask_cod = s_cod.ne("") & s_cod.ne("nan") & df["CODIGO DEL PRODUCTO"].duplicated(keep=False)
#             ids_en_grupos_codigo = set(df.loc[dup_mask_cod, ROW_ID_COL].astype(int))

#         todos_los_ids_duplicados = ids_en_grupos_nombre | ids_en_grupos_codigo

#         # Mantener filas buenas (no duplicadas) + las seleccionadas de duplicados
#         keep_mask = df[ROW_ID_COL].apply(
#             lambda row_id: (int(row_id) not in todos_los_ids_duplicados) or (int(row_id) in wanted)
#         )
#         df = df.loc[keep_mask].copy().reset_index(drop=True)

#         print(f"✅ [CONVERSION] Total duplicados: {len(todos_los_ids_duplicados)}")
#         print(f"✅ [CONVERSION] Seleccionados de duplicados: {len(wanted)}")
#         print(f"✅ [CONVERSION] Filas finales: {len(df)} de {before_rows}")
#         print(f"✅ [CONVERSION] Filas seleccionadas: {len(df)} de {before_rows}")
    
#     # 3. Crear diccionario de columnas por nombre exacto
#     columnas_lista = list(df.columns)
    
#     print("\n=== COLUMNAS ENCONTRADAS ===")
#     for i, col in enumerate(columnas_lista):
#         col_str = str(col) if pd.notna(col) else ""
#         print(f"Columna {i}: '{col_str}'")
    
#     # 4. Mapeo de columnas fijas
#     mapeo_columnas = {
#         "código": "CODIGO DEL PRODUCTO",
#         "codigo padre": "CODIGO PADRE",
#         "codigo alternativo": "CODIGO ALTERNATIVO",
#         "nombre": "NOMBRE DEL PRODUCTO",
#         "descripcion": "DESCRIPCION",
#         "categoria": "CATEGORIA",
#         "precio costo": "PRECIO DE COSTO",
#         "precio venta": "PRECIO DE VENTA PRINCIPAL",
#         "rango_precio_1": "RANGO DE PRECIO DE LISTA 1",
#         "unidad": "UNIDAD",
#         "stock": "STOCK",
#         "stock minimo": "STOCK MINIMO",
#         "marca": "MARCA",
#         "modelo": "MODELO",
#         "almacenable": "ALMACENABLE",
#         "precio lista 2": "PRECIO LISTA 2",
#         "rango precio 2": "RANGO DE PRECIO LISTA 2",
#         "precio lista 3": "PRECIO LISTA 3",
#         "rango precio 3": "RANGO DE PRECIO DE LISTA 3"
#     }
    
#     # Encontrar índices de columnas fijas
#     indices_fijos = {}
#     for col_destino, nombre_exacto in mapeo_columnas.items():
#         idx = encontrar_columna_exacta(columnas_lista, nombre_exacto)
#         if idx is not None:
#             indices_fijos[col_destino] = idx
#             print(f"✅ {nombre_exacto} → {col_destino} (columna {idx})")
#         else:
#             print(f"❌ {nombre_exacto} no encontrada")
    
#     # 5. Identificar columnas de conversión - SOLO las que NO están en fijas
#     indices_fijos_usados = set(indices_fijos.values())
#     columnas_conversion = {}
    
#     for i in range(len(columnas_lista)):
#         col_name = columnas_lista[i]
#         if i not in indices_fijos_usados and pd.notna(col_name) and str(col_name).strip() and col_name != ROW_ID_COL:
#             nombre_limpio = normalize_text_value(col_name).replace(" ", "").replace("-", "")
#             columnas_conversion[i] = nombre_limpio
#             print(f"  ✅ Columna conversión {i}: {col_name} → {nombre_limpio}")
    
#     print(f"📊 Total columnas de conversión: {len(columnas_conversion)}")
    
#     # 6. Construir conversiones - 🔥 CORREGIDO: Solo las columnas de conversión, sin rango_precio_1
#     conversiones = []
#     for idx in range(len(df)):
#         partes = []
#         for col_idx, nombre_conv in columnas_conversion.items():
#             valor = df.iloc[idx, col_idx]
#             if pd.notna(valor) and str(valor).strip() and str(valor).strip().upper() != "NAN":
#                 # Formato: NOMBRECOLUMNA-NOMBRECOLUMNA-VALOR
#                 partes.append(f"{nombre_conv}-{nombre_conv}-{valor}")
#         conversiones.append("#".join(partes))
    
#     print(f"📋 Ejemplo de conversión (primera fila): {conversiones[0] if conversiones else 'vacío'}")
    
#     # 7. Función auxiliar para obtener series
#     def get_series(col_destino, default_value):
#         if col_destino in indices_fijos:
#             col_idx = indices_fijos[col_destino]
#             return df.iloc[:, col_idx]
#         else:
#             return pd.Series([default_value] * len(df))
    
#     # 8. Limpieza de códigos
#     codigos_existentes = set()
#     codigo_series = get_series("código", "")
#     codigos_limpios = []
#     codes_fixed = 0
#     codigos_info = []
    
#     for idx, valor in enumerate(codigo_series):
#         resultado = process_product_code(valor, codigos_existentes, idx)
#         codigos_limpios.append(resultado["codigo_final"])
#         if resultado["es_generico"]:
#             codes_fixed += 1
#         codigos_info.append({
#             "fila": idx + 5,
#             "original": resultado["codigo_original"],
#             "final": resultado["codigo_final"],
#             "es_generico": resultado["es_generico"],
#             "razon": resultado["razon"]
#         })
#         print(f"  Fila {idx}: '{resultado['codigo_original']}' → '{resultado['codigo_final']}' ({resultado['razon']})")
    
#     # 9. Crear DataFrame base
#     df_base = pd.DataFrame()
    
#     # Asignar valores con validación
#     df_base["name"] = get_series("nombre", "").apply(lambda x: str(x).upper() if pd.notna(x) else "")
#     df_base["description"] = get_series("descripcion", "")
#     df_base["parent_code"] = get_series("codigo padre", "")
#     df_base["code"] = codigos_limpios
#     df_base["alt_codes"] = get_series("codigo alternativo", "")
#     df_base["category_name"] = get_series("categoria", "SIN CATEGORIA")
#     df_base["stock"] = get_series("stock", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
#     df_base["stock_min"] = get_series("stock minimo", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
    
#     # Precios base
#     precio_costo_base = get_series("precio costo", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
#     precio_venta_base = get_series("precio venta", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
#     precio_lista2_base = get_series("precio lista 2", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
#     precio_lista3_base = get_series("precio lista 3", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
    
#     # Aplicar IGV si es necesario
#     df_base["cost"] = precio_costo_base
    
#     if apply_igv_sale and not is_selva:
#         df_base["price"] = precio_venta_base * IGV_FACTOR
#         df_base["precio_venta_2"] = precio_lista2_base * IGV_FACTOR
#         df_base["precio_venta_3"] = precio_lista3_base * IGV_FACTOR
#     else:
#         df_base["price"] = precio_venta_base
#         df_base["precio_venta_2"] = precio_lista2_base
#         df_base["precio_venta_3"] = precio_lista3_base
    
#     # Redondear después de IGV
#     if round_numeric is not None:
#         df_base = apply_rounding(df_base, round_numeric)
    
#     # Columnas fijas
#     df_base["tax_cost_percent"] = 18
#     df_base["rango_precio_1"] = "0-0-0"
#     df_base["rango_precio_2"] = get_series("rango precio 2", "0-0-0")
#     df_base["rango_precio_3"] = get_series("rango precio 3", "0-0-0")
#     df_base["measure_unit_name"] = get_series("unidad", "").apply(lambda x: clean_unit_value(x) if pd.notna(x) else "UNIDAD")
#     df_base["brand_name"] = get_series("marca", "").apply(lambda x: limpiar_marca_modelo(x, "S/M"))
#     df_base["model"] = get_series("modelo", "").apply(lambda x: limpiar_marca_modelo(x, "S/M"))
#     df_base["storable"] = get_series("almacenable", "si").apply(lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO")
    
#     # Columna de conversión - SOLO con las columnas de conversión reales
#     df_base["conversions"] = conversiones
    
#     # Columna de tienda
#     nombre_columna_tienda = f"w_{tienda_nombre}"
    
#     df_base[nombre_columna_tienda] = df_base["stock"]

#     # precio_venta_1 es el mismo que price
#     df_base["precio_venta_1"] = df_base["price"]
    
#     # 10. Orden exacto de columnas
#     columnas_ordenadas = [
#         "name", "description", "parent_code", "code", "alt_codes",
#         "category_name", "stock", "stock_min", "cost", "price",
#         "tax_cost_percent", "rango_precio_1", "measure_unit_name",
#         "brand_name", "model", "storable", "conversions",
#         nombre_columna_tienda, "precio_venta_1", "precio_venta_2",
#         "rango_precio_2", "precio_venta_3", "rango_precio_3"
#     ]
    
#     df_base = df_base[columnas_ordenadas]
    
#     # 11. Auditoría
#     errores = []
#     ok_mask = []
#     corregidos_mask = []
    
#     def push_error(i, codigo, colname, valor, err, solucion, comentario):
#         errores.append({
#             "Código": codigo,
#             "Ubicación (Fila / Columna)": f"{i+2} / {colname}",
#             "Valor Detectado con error": valor,
#             "Errores Detectados": err,
#             "Solución Sugerida (Dato Listo)": solucion,
#             "Comentarios": comentario,
#         })
    
#     for i in range(len(df_base)):
#         ok = True
#         corregido = False
        
#         codigo = df_base.at[i, "code"]
#         nombre = df_base.at[i, "name"]
#         unidad = df_base.at[i, "measure_unit_name"]
#         categoria = df_base.at[i, "category_name"]
#         pc = float(df_base.at[i, "cost"])
#         pv = float(df_base.at[i, "price"])
#         pl2 = float(df_base.at[i, "precio_venta_2"])
#         pl3 = float(df_base.at[i, "precio_venta_3"])
#         st = float(df_base.at[i, "stock"])
        
#         if not str(codigo).strip():
#             ok = False
#             corregido = True
#             push_error(i, codigo, "code", "", "CÓDIGO VACÍO", codigo, "Código generado automáticamente.")
        
#         if not str(nombre).strip():
#             ok = False
#             push_error(i, codigo, "name", "", "NOMBRE VACÍO", "", "Nombre es obligatorio.")
        
#         if not str(unidad).strip():
#             ok = False
#             push_error(i, codigo, "measure_unit_name", "", "UNIDAD VACÍA", "UNIDAD", "Unidad es obligatoria.")
        
#         if str(categoria).strip() == "SIN CATEGORIA":
#             push_error(i, codigo, "category_name", "", "CATEGORÍA VACÍA", "SIN CATEGORIA", "Se asignó default.")
        
#         if st < 0:
#             ok = False
#             corregido = True
#             push_error(i, codigo, "stock", st, "STOCK NEGATIVO", 0.0, "Se ajustó a 0.")
        
#         if pc < 0:
#             ok = False
#             corregido = True
#             push_error(i, codigo, "cost", pc, "PRECIO COSTO < 0", 0.0, "Se ajustó a 0.")
        
#         # Validaciones de precios
#         if pv < 1:
#             ok = False
#             corregido = True
#             push_error(i, codigo, "price", pv, "PRECIO VENTA < 1", 1.0, "Se ajustó a 1.")
        
#         if pv <= pc and pv >= 1:
#             ok = False
#             push_error(i, codigo, "price", pv, "PRECIO VENTA <= PRECIO COSTO", pv, "Debe ser mayor que costo.")
        
#         if pl2 < 1:
#             ok = False
#             corregido = True
#             push_error(i, codigo, "precio_venta_2", pl2, "PRECIO LISTA 2 < 1", 1.0, "Se ajustó a 1.")
        
#         if pl2 <= pc and pl2 >= 1:
#             ok = False
#             push_error(i, codigo, "precio_venta_2", pl2, "PRECIO LISTA 2 <= PRECIO COSTO", pl2, "Debe ser mayor que costo.")
        
#         if pl3 < 1:
#             ok = False
#             corregido = True
#             push_error(i, codigo, "precio_venta_3", pl3, "PRECIO LISTA 3 < 1", 1.0, "Se ajustó a 1.")
        
#         if pl3 <= pc and pl3 >= 1:
#             ok = False
#             push_error(i, codigo, "precio_venta_3", pl3, "PRECIO LISTA 3 <= PRECIO COSTO", pl3, "Debe ser mayor que costo.")
        
#         ok_mask.append(ok)
#         corregidos_mask.append(corregido)
    
#     # DataFrames de resultados
#     codigos_df = pd.DataFrame(codigos_info, columns=[
#         "Fila", "Código Original", "Código Final", 
#         "Es Genérico", "Razón"
#     ])
    
#     productos_ok = df_base[pd.Series(ok_mask)].copy()
#     productos_corregidos = df_base[pd.Series(corregidos_mask)].copy()
    
#     errores_df = pd.DataFrame(errores, columns=[
#         "Código", "Ubicación (Fila / Columna)", "Valor Detectado con error",
#         "Errores Detectados", "Solución Sugerida (Dato Listo)", "Comentarios"
#     ])
    
#     # 12. Exportar según selección
#     out = io.BytesIO()
#     with pd.ExcelWriter(out, engine="openpyxl") as writer:
#         if selected_row_ids and len(selected_row_ids) > 0:
#             # Con selección - solo hoja productos
#             print(f"📦 [CONVERSION] Exportando SOLO hoja productos con {len(df_base)} filas")
#             df_base.to_excel(writer, index=False, sheet_name="productos")
#         else:
#             # Sin selección - todas las hojas
#             print("📦 [CONVERSION] Exportando todas las hojas (QA completo)")
#             errores_df.to_excel(writer, index=False, sheet_name="Errores_Detectados")
#             codigos_df.to_excel(writer, index=False, sheet_name="Códigos_Procesados")
#             productos_ok.to_excel(writer, index=False, sheet_name="Productos_OK")
#             productos_corregidos.to_excel(writer, index=False, sheet_name="Productos_Corregidos")
#             df_base.to_excel(writer, index=False, sheet_name="productos")
    
#     stats = {
#         "rows_before": before_rows,
#         "rows_ok": len(productos_ok),
#         "rows_corrected": len(productos_corregidos),
#         "errors_count": len(errores_df),
#         "codes_fixed": codes_fixed,
#         "is_selva": is_selva,
#         "selected_count": len(selected_row_ids) if selected_row_ids else 0,
#     }
    
#     return out.getvalue(), stats



# app/services/conversion_processor.py

import pandas as pd
import re
import secrets
import string
import io
from typing import Set, Tuple, Dict, Optional

from .excel_cleaners import (
    normalize_text_value,
    clean_unit_value,
    IGV_FACTOR,
    process_product_code,
    to_number,
    _is_null,
    apply_rounding
)

# Constantes
ROW_ID_COL = "__ROW_ID__"

# ============================================================
# FUNCIONES DE LIMPIEZA
# ============================================================
def limpiar_valor_numerico(valor, default=0.0) -> float:
    if pd.isna(valor):
        return default
    
    s = str(valor).strip()
    if not s or s.upper() == "NAN" or s.upper() == "NULL":
        return default
    
    s_limpio = re.sub(r"[^\d.-]", "", s)
    
    try:
        num = float(s_limpio)
        if num < 0:
            return default
        return num
    except:
        return default


def generar_codigo_automatico(existentes: set) -> str:
    caracteres = string.ascii_uppercase + string.digits
    while True:
        codigo = "CM" + ''.join(secrets.choice(caracteres) for _ in range(10))
        if codigo not in existentes:
            existentes.add(codigo)
            return codigo


def limpiar_codigo_producto(valor, existentes: set) -> str:
    resultado = process_product_code(valor, existentes)
    return resultado["codigo_final"]


def limpiar_codigo_barra(valor, existentes: set) -> str:
    if pd.isna(valor) or not str(valor).strip():
        return ""
    
    s = str(valor).strip().upper()
    
    if re.search(r'[^A-Z0-9]', s):
        return ""
    
    if s.startswith('-'):
        return ""
    
    if len(s) < 4:
        return ""
    
    if s in existentes:
        return ""
    
    existentes.add(s)
    return s


def limpiar_marca_modelo(valor, default="S/M") -> str:
    if pd.isna(valor) or not str(valor).strip():
        return default
    
    s = str(valor).strip()
    if s.upper() == "NAN" or s.upper() == "NULL":
        return default
    
    return s


# ============================================================
# LECTURA DE EXCEL
# ============================================================
def leer_excel_conversion(input_path: str) -> pd.DataFrame:
    df_raw = pd.read_excel(input_path, header=None)
    
    headers = df_raw.iloc[3].fillna('').astype(str).str.strip().values
    data = df_raw.iloc[4:].copy()
    data.columns = headers
    data = data.dropna(how='all').reset_index(drop=True)
    data[ROW_ID_COL] = range(5, 5 + len(data))
    
    return data


def encontrar_columna_exacta(columnas, nombre_buscar):
    nombre_buscar_upper = nombre_buscar.upper()
    for i, col in enumerate(columnas):
        col_str = str(col) if pd.notna(col) else ""
        if col_str.upper() == nombre_buscar_upper:
            return i
    return None


# ============================================================
# FUNCIÓN PRINCIPAL (GENERA EXCEL DE CONVERSIÓN)
# ============================================================
def generar_excel_conversion_bytes(
    input_path: str, 
    selected_row_ids: set[int] = None,
    apply_igv_cost: bool = False,
    apply_igv_sale: bool = False,
    is_selva: bool = False,
    tienda_nombre: str = "Tienda1",
    round_numeric: Optional[int] = None,
    warehouse_id: Optional[int] = None,
) -> tuple[bytes, dict]:
    
    # 1. Leer Excel
    df = leer_excel_conversion(input_path)
    before_rows = len(df)
    
    # 2. Filtrar selección
    if selected_row_ids and len(selected_row_ids) > 0:
        wanted = set(int(x) for x in selected_row_ids if x is not None)

        # Calcular IDs de todas las filas que están en algún grupo duplicado
        ids_en_grupos_nombre = set()
        if "NOMBRE DEL PRODUCTO" in df.columns:
            s = df["NOMBRE DEL PRODUCTO"].astype(str).str.strip()
            dup_mask = s.ne("") & df["NOMBRE DEL PRODUCTO"].duplicated(keep=False)
            ids_en_grupos_nombre = set(df.loc[dup_mask, ROW_ID_COL].astype(int))

        ids_en_grupos_codigo = set()
        if "CODIGO DEL PRODUCTO" in df.columns:
            s_cod = df["CODIGO DEL PRODUCTO"].astype(str).str.strip()
            dup_mask_cod = s_cod.ne("") & s_cod.ne("nan") & df["CODIGO DEL PRODUCTO"].duplicated(keep=False)
            ids_en_grupos_codigo = set(df.loc[dup_mask_cod, ROW_ID_COL].astype(int))

        todos_los_ids_duplicados = ids_en_grupos_nombre | ids_en_grupos_codigo

        # Mantener filas buenas (no duplicadas) + las seleccionadas de duplicados
        keep_mask = df[ROW_ID_COL].apply(
            lambda row_id: (int(row_id) not in todos_los_ids_duplicados) or (int(row_id) in wanted)
        )
        df = df.loc[keep_mask].copy().reset_index(drop=True)

        print(f" Total duplicados: {len(todos_los_ids_duplicados)}")
        print(f" Seleccionados de duplicados: {len(wanted)}")
        print(f" Filas finales: {len(df)} de {before_rows}")
    
    # 3. Crear diccionario de columnas por nombre exacto
    columnas_lista = list(df.columns)
    
    # 4. Mapeo de columnas fijas
    mapeo_columnas = {
        "código": "CODIGO DEL PRODUCTO",
        "codigo padre": "CODIGO PADRE",
        "codigo alternativo": "CODIGO ALTERNATIVO",
        "nombre": "NOMBRE DEL PRODUCTO",
        "descripcion": "DESCRIPCION",
        "categoria": "CATEGORIA",
        "precio costo": "PRECIO DE COSTO",
        "precio venta": "PRECIO DE VENTA PRINCIPAL",
        "rango_precio_1": "RANGO DE PRECIO DE LISTA 1",
        "unidad": "UNIDAD",
        "stock": "STOCK",
        "stock minimo": "STOCK MINIMO",
        "marca": "MARCA",
        "modelo": "MODELO",
        "almacenable": "ALMACENABLE",
        "precio lista 2": "PRECIO LISTA 2",
        "rango precio 2": "RANGO DE PRECIO LISTA 2",
        "precio lista 3": "PRECIO LISTA 3",
        "rango precio 3": "RANGO DE PRECIO DE LISTA 3"
    }
    
    # Encontrar índices de columnas fijas
    indices_fijos = {}
    for col_destino, nombre_exacto in mapeo_columnas.items():
        idx = encontrar_columna_exacta(columnas_lista, nombre_exacto)
        if idx is not None:
            indices_fijos[col_destino] = idx
    
    # 5. Identificar columnas de conversión - SOLO las que NO están en fijas
    indices_fijos_usados = set(indices_fijos.values())
    columnas_conversion = {}
    
    for i in range(len(columnas_lista)):
        col_name = columnas_lista[i]
        if i not in indices_fijos_usados and pd.notna(col_name) and str(col_name).strip() and col_name != ROW_ID_COL:
            nombre_limpio = normalize_text_value(col_name).replace(" ", "").replace("-", "")
            columnas_conversion[i] = nombre_limpio
    
    # 6. Construir conversiones
    conversiones = []
    for idx in range(len(df)):
        partes = []
        for col_idx, nombre_conv in columnas_conversion.items():
            valor = df.iloc[idx, col_idx]
            if pd.notna(valor) and str(valor).strip() and str(valor).strip().upper() != "NAN":
                partes.append(f"{nombre_conv}-{nombre_conv}-{valor}")
        conversiones.append("#".join(partes))
    
    # 7. Función auxiliar para obtener series
    def get_series(col_destino, default_value):
        if col_destino in indices_fijos:
            col_idx = indices_fijos[col_destino]
            return df.iloc[:, col_idx]
        else:
            return pd.Series([default_value] * len(df))
    
    # 8. Limpieza de códigos
    codigos_existentes = set()
    codigo_series = get_series("código", "")
    codigos_limpios = []
    codes_fixed = 0
    codigos_info = []
    
    for idx, valor in enumerate(codigo_series):
        resultado = process_product_code(valor, codigos_existentes, idx)
        codigos_limpios.append(resultado["codigo_final"])
        if resultado["es_generico"]:
            codes_fixed += 1
        codigos_info.append({
            "fila": idx + 5,
            "original": resultado["codigo_original"],
            "final": resultado["codigo_final"],
            "es_generico": resultado["es_generico"],
            "razon": resultado["razon"]
        })
    
    # 9. Crear DataFrame base
    df_base = pd.DataFrame()
    
    # Asignar valores con validación
    df_base["name"] = get_series("nombre", "").apply(lambda x: str(x).upper() if pd.notna(x) else "")
    df_base["description"] = get_series("descripcion", "")
    df_base["parent_code"] = get_series("codigo padre", "")
    df_base["code"] = codigos_limpios
    df_base["alt_codes"] = get_series("codigo alternativo", "")
    df_base["category_name"] = get_series("categoria", "SIN CATEGORIA")
    df_base["stock"] = get_series("stock", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
    df_base["stock_min"] = get_series("stock minimo", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
    
    # Precios base
    precio_costo_base = get_series("precio costo", 0).apply(lambda x: limpiar_valor_numerico(x, 0.0))
    precio_venta_base = get_series("precio venta", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
    precio_lista2_base = get_series("precio lista 2", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
    precio_lista3_base = get_series("precio lista 3", 0).apply(lambda x: limpiar_valor_numerico(x, 1.0))
    
    # Aplicar IGV si es necesario
    df_base["cost"] = precio_costo_base
    
    if apply_igv_sale and not is_selva:
        df_base["price"] = precio_venta_base * IGV_FACTOR
        df_base["precio_venta_2"] = precio_lista2_base * IGV_FACTOR
        df_base["precio_venta_3"] = precio_lista3_base * IGV_FACTOR
    else:
        df_base["price"] = precio_venta_base
        df_base["precio_venta_2"] = precio_lista2_base
        df_base["precio_venta_3"] = precio_lista3_base
    
    # Redondear después de IGV
    if round_numeric is not None:
        df_base = apply_rounding(df_base, round_numeric)
    
    # Columnas fijas
    df_base["tax_cost_percent"] = 18
    df_base["rango_precio_1"] = "0-0-0"
    df_base["rango_precio_2"] = get_series("rango precio 2", "0-0-0")
    df_base["rango_precio_3"] = get_series("rango precio 3", "0-0-0")
    df_base["measure_unit_name"] = get_series("unidad", "").apply(lambda x: clean_unit_value(x) if pd.notna(x) else "UNIDAD")
    df_base["brand_name"] = get_series("marca", "").apply(lambda x: limpiar_marca_modelo(x, "S/M"))
    df_base["model"] = get_series("modelo", "").apply(lambda x: limpiar_marca_modelo(x, "S/M"))
    df_base["storable"] = get_series("almacenable", "si").apply(lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO")
    
    # Columna de conversión - SOLO con las columnas de conversión reales
    df_base["conversions"] = conversiones
    
    # Columna de tienda
    nombre_columna_tienda = f"w_{tienda_nombre}"
    
    df_base[nombre_columna_tienda] = df_base["stock"]

    # precio_venta_1 es el mismo que price
    df_base["precio_venta_1"] = df_base["price"]
    
    # 10. Orden exacto de columnas
    columnas_ordenadas = [
        "name", "description", "parent_code", "code", "alt_codes",
        "category_name", "stock", "stock_min", "cost", "price",
        "tax_cost_percent", "rango_precio_1", "measure_unit_name",
        "brand_name", "model", "storable", "conversions",
        nombre_columna_tienda, "precio_venta_1", "precio_venta_2",
        "rango_precio_2", "precio_venta_3", "rango_precio_3"
    ]
    
    df_base = df_base[columnas_ordenadas]
    
    # 11. Auditoría
    errores = []
    ok_mask = []
    corregidos_mask = []
    
    def push_error(i, codigo, colname, valor, err, solucion, comentario):
        errores.append({
            "Código": codigo,
            "Ubicación (Fila / Columna)": f"{i+2} / {colname}",
            "Valor Detectado con error": valor,
            "Errores Detectados": err,
            "Solución Sugerida (Dato Listo)": solucion,
            "Comentarios": comentario,
        })
    
    for i in range(len(df_base)):
        ok = True
        corregido = False
        
        codigo = df_base.at[i, "code"]
        nombre = df_base.at[i, "name"]
        unidad = df_base.at[i, "measure_unit_name"]
        categoria = df_base.at[i, "category_name"]
        pc = float(df_base.at[i, "cost"])
        pv = float(df_base.at[i, "price"])
        pl2 = float(df_base.at[i, "precio_venta_2"])
        pl3 = float(df_base.at[i, "precio_venta_3"])
        st = float(df_base.at[i, "stock"])
        
        if not str(codigo).strip():
            ok = False
            corregido = True
            push_error(i, codigo, "code", "", "CÓDIGO VACÍO", codigo, "Código generado automáticamente.")
        
        if not str(nombre).strip():
            ok = False
            push_error(i, codigo, "name", "", "NOMBRE VACÍO", "", "Nombre es obligatorio.")
        
        if not str(unidad).strip():
            ok = False
            push_error(i, codigo, "measure_unit_name", "", "UNIDAD VACÍA", "UNIDAD", "Unidad es obligatoria.")
        
        if str(categoria).strip() == "SIN CATEGORIA":
            push_error(i, codigo, "category_name", "", "CATEGORÍA VACÍA", "SIN CATEGORIA", "Se asignó default.")
        
        if st < 0:
            ok = False
            corregido = True
            push_error(i, codigo, "stock", st, "STOCK NEGATIVO", 0.0, "Se ajustó a 0.")
        
        if pc < 0:
            ok = False
            corregido = True
            push_error(i, codigo, "cost", pc, "PRECIO COSTO < 0", 0.0, "Se ajustó a 0.")
        
        # Validaciones de precios
        if pv < 1:
            ok = False
            corregido = True
            push_error(i, codigo, "price", pv, "PRECIO VENTA < 1", 1.0, "Se ajustó a 1.")
        
        if pv <= pc and pv >= 1:
            ok = False
            push_error(i, codigo, "price", pv, "PRECIO VENTA <= PRECIO COSTO", pv, "Debe ser mayor que costo.")
        
        if pl2 < 1:
            ok = False
            corregido = True
            push_error(i, codigo, "precio_venta_2", pl2, "PRECIO LISTA 2 < 1", 1.0, "Se ajustó a 1.")
        
        if pl2 <= pc and pl2 >= 1:
            ok = False
            push_error(i, codigo, "precio_venta_2", pl2, "PRECIO LISTA 2 <= PRECIO COSTO", pl2, "Debe ser mayor que costo.")
        
        if pl3 < 1:
            ok = False
            corregido = True
            push_error(i, codigo, "precio_venta_3", pl3, "PRECIO LISTA 3 < 1", 1.0, "Se ajustó a 1.")
        
        if pl3 <= pc and pl3 >= 1:
            ok = False
            push_error(i, codigo, "precio_venta_3", pl3, "PRECIO LISTA 3 <= PRECIO COSTO", pl3, "Debe ser mayor que costo.")
        
        ok_mask.append(ok)
        corregidos_mask.append(corregido)
    
    # DataFrames de resultados
    codigos_df = pd.DataFrame(codigos_info, columns=[
        "Fila", "Código Original", "Código Final", 
        "Es Genérico", "Razón"
    ])
    
    productos_ok = df_base[pd.Series(ok_mask)].copy()
    productos_corregidos = df_base[pd.Series(corregidos_mask)].copy()
    
    errores_df = pd.DataFrame(errores, columns=[
        "Código", "Ubicación (Fila / Columna)", "Valor Detectado con error",
        "Errores Detectados", "Solución Sugerida (Dato Listo)", "Comentarios"
    ])
    
    # 12. Exportar según selección
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        if selected_row_ids and len(selected_row_ids) > 0:
            # Con selección - solo hoja productos
            print(f" Exportando SOLO hoja productos con {len(df_base)} filas")
            df_base.to_excel(writer, index=False, sheet_name="productos")
        else:
            # Sin selección - todas las hojas
            print(" Exportando todas las hojas (QA completo)")
            errores_df.to_excel(writer, index=False, sheet_name="Errores_Detectados")
            codigos_df.to_excel(writer, index=False, sheet_name="Códigos_Procesados")
            productos_ok.to_excel(writer, index=False, sheet_name="Productos_OK")
            productos_corregidos.to_excel(writer, index=False, sheet_name="Productos_Corregidos")
            df_base.to_excel(writer, index=False, sheet_name="productos")
    
    stats = {
        "rows_before": before_rows,
        "rows_ok": len(productos_ok),
        "rows_corrected": len(productos_corregidos),
        "errors_count": len(errores_df),
        "codes_fixed": codes_fixed,
        "is_selva": is_selva,
        "selected_count": len(selected_row_ids) if selected_row_ids else 0,
    }
    
    return out.getvalue(), stats