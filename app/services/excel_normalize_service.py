
# # app/services/excel_normalize_service.py

# import io
# import pandas as pd
# from typing import Optional, Tuple
# from .excel_cleaners import (
#     normalize_text_value, clean_alnum_spaces, clean_category_value,
#     clean_unit_value, clean_product_code, is_valid_product_code,
#     generate_unique_code, to_number, _find_col, _is_null, _drop_all_empty_rows,
#     IGV_FACTOR, ROW_ID_COL_DEFAULT, process_product_code
# )

# # ============================================================
# # NORMALIZACIÓN A DF (para /excel/analyze) - CARGA NORMAL
# # ============================================================
# def normalize_to_dataframe(
#     excel_bytes: bytes,
#     round_numeric: Optional[int] = None,
# ) -> tuple[pd.DataFrame, dict, dict]:
#     df = pd.read_excel(io.BytesIO(excel_bytes), engine="openpyxl", header=3)
#     before_rows = len(df)

#     df.columns = [normalize_text_value(c) for c in df.columns]

#     col_codigo = _find_col(df, "CODIGO")
#     col_nombre = _find_col(df, "NOMBRE")
#     col_desc = _find_col(df, "DESCRIPCION")
#     col_cat = _find_col(df, "CATEGORIA")
#     col_pcost = _find_col(df, "PRECIO DE COSTO")
#     col_pventa = _find_col(df, "PRECIO DE VENTA")
#     col_unidad = _find_col(df, "UNIDAD")
#     col_stock = _find_col(df, "CANTIDAD") or _find_col(df, "STOCK")
#     col_stock_min = _find_col(df, "STOCK MINIMO")
#     col_marca = _find_col(df, "MARCA")
#     col_modelo = _find_col(df, "MODELO")
#     col_porcentaje = _find_col(df, "PORCENTAJE") or _find_col(df, "PORCENTAJE COSTO")
#     col_codigo_padre = _find_col(df, "CODIGO PADRE")
#     col_codigo_alterno = _find_col(df, "CODIGO ALTERNO")
#     col_almacenable = _find_col(df, "ALMACENABLE")

#     for c in df.columns:
#         if df[c].dtype == "object":
#             df[c] = df[c].apply(normalize_text_value)

#     if col_nombre:
#         df[col_nombre] = df[col_nombre].apply(lambda x: str(x).upper() if pd.notna(x) else "")
#     if col_desc:
#         df[col_desc] = df[col_desc].apply(clean_alnum_spaces)
#     if col_cat:
#         df[col_cat] = df[col_cat].apply(clean_category_value)

#     if col_unidad:
#         df[col_unidad] = df[col_unidad].apply(clean_unit_value)
#     else:
#         col_unidad = "__UNIDAD__"
#         df[col_unidad] = "UNIDAD"

#     if col_marca:
#         df[col_marca] = df[col_marca].apply(
#             lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
#         )
#     else:
#         col_marca = "__MARCA__"
#         df[col_marca] = "S/M"

#     if col_modelo:
#         df[col_modelo] = df[col_modelo].apply(
#             lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
#         )
#     else:
#         col_modelo = "__MODELO__"
#         df[col_modelo] = "S/M"

#     # Procesar códigos usando process_product_code
#     existing_codigo = set()
#     codes_fixed = 0
#     codigos_info = []

#     def procesar_codigo_con_registro(v, row_idx):
#         nonlocal codes_fixed
#         resultado = process_product_code(v, existing_codigo, row_idx)
        
#         if resultado["es_generico"]:
#             codes_fixed += 1
        
#         codigos_info.append({
#             "fila": row_idx + 5,
#             "original": resultado["codigo_original"],
#             "final": resultado["codigo_final"],
#             "es_generico": resultado["es_generico"],
#             "razon": resultado["razon"]
#         })
        
#         return resultado["codigo_final"]

#     if col_codigo:
#         df[col_codigo] = [procesar_codigo_con_registro(v, i) for i, v in enumerate(df[col_codigo])]

#     # Código padre y alterno
#     if col_codigo_padre:
#         df[col_codigo_padre] = df[col_codigo_padre].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")
    
#     if col_codigo_alterno:
#         df[col_codigo_alterno] = df[col_codigo_alterno].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

#     # PORCENTAJE ahora SIEMPRE 18
#     porcentaje_default = 18.0
#     if col_porcentaje:
#         df[col_porcentaje] = df[col_porcentaje].apply(to_number).apply(
#             lambda x: porcentaje_default if _is_null(x) or x <= 0 else x
#         )
#     else:
#         col_porcentaje = "__PORCENTAJE__"
#         df[col_porcentaje] = porcentaje_default

#     # ALMACENABLE
#     if col_almacenable:
#         df[col_almacenable] = df[col_almacenable].apply(
#             lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO"
#         )
#     else:
#         col_almacenable = "__ALMACENABLE__"
#         df[col_almacenable] = "SI"

#     # Numéricos
#     if col_pcost:
#         df[col_pcost] = df[col_pcost].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
#     else:
#         col_pcost = "__PCOST__"
#         df[col_pcost] = 0.0

#     if col_pventa:
#         df[col_pventa] = df[col_pventa].apply(to_number).apply(lambda x: 1.0 if _is_null(x) else x)
#     else:
#         col_pventa = "__PVENTA__"
#         df[col_pventa] = 1.0

#     if col_stock:
#         df[col_stock] = df[col_stock].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
#     else:
#         col_stock = "__STOCK__"
#         df[col_stock] = 0.0

#     if col_stock_min:
#         df[col_stock_min] = df[col_stock_min].apply(to_number)

#     if col_cat:
#         df[col_cat] = df[col_cat].apply(lambda x: x if str(x).strip() else "SIN CATEGORIA")
#     else:
#         col_cat = "__CAT__"
#         df[col_cat] = "SIN CATEGORIA"

#     if round_numeric is not None:
#         num_cols = df.select_dtypes(include=["number"]).columns
#         df[num_cols] = df[num_cols].round(round_numeric)

#     meta = {
#         "col_codigo": col_codigo,
#         "col_nombre": col_nombre,
#         "col_desc": col_desc,
#         "col_cat": col_cat,
#         "col_pcost": col_pcost,
#         "col_pventa": col_pventa,
#         "col_unidad": col_unidad,
#         "col_stock": col_stock,
#         "col_stock_min": col_stock_min,
#         "col_marca": col_marca,
#         "col_modelo": col_modelo,
#         "col_porcentaje": col_porcentaje,
#         "col_codigo_padre": col_codigo_padre,
#         "col_codigo_alterno": col_codigo_alterno,
#         "col_almacenable": col_almacenable,
#     }

#     stats = {
#         "rows_before": int(before_rows), 
#         "codes_fixed": int(codes_fixed),
#         "codigos_info": codigos_info
#     }
#     return df, meta, stats


# # ============================================================
# # FUNCIÓN PRINCIPAL (genera Excel QA) - CARGA NORMAL
# # ============================================================
# def normalize_excel_bytes(
#     excel_bytes: bytes,
#     round_numeric: Optional[int] = None,
#     selected_row_ids: Optional[list[int]] = None,
#     apply_igv_cost: bool = False,
#     apply_igv_sale: bool = False,
#     tienda_nombre: str = "Tienda1",
#     warehouse_id: Optional[int] = None,
# ) -> Tuple[bytes, dict]:
#     ROW_ID_COL = ROW_ID_COL_DEFAULT

#     df = pd.read_excel(io.BytesIO(excel_bytes), engine="openpyxl", header=3)
#     before_rows = len(df)

#     df.columns = [normalize_text_value(c) for c in df.columns]

#     # Row id estable para UI
#     df[ROW_ID_COL] = range(5, 5 + len(df))

#     col_codigo = _find_col(df, "CODIGO")
#     col_nombre = _find_col(df, "NOMBRE")
#     col_codigo_padre = _find_col(df, "CODIGO PADRE")
#     col_codigo_alterno = _find_col(df, "CODIGO ALTERNO")
#     col_desc = _find_col(df, "DESCRIPCION")
#     col_cat = _find_col(df, "CATEGORIA")
#     col_pcost = _find_col(df, "PRECIO DE COSTO")
#     col_pventa = _find_col(df, "PRECIO DE VENTA")
#     col_unidad = _find_col(df, "UNIDAD")
#     col_porcentaje = _find_col(df, "PORCENTAJE") or _find_col(df, "PORCENTAJE COSTO")
#     col_marca = _find_col(df, "MARCA")
#     col_modelo = _find_col(df, "MODELO")
#     col_almacenable = _find_col(df, "ALMACENABLE")
#     col_stock = _find_col(df, "CANTIDAD") or _find_col(df, "STOCK")
#     col_stock_min = _find_col(df, "STOCK MINIMO")

#     for c in df.columns:
#         if df[c].dtype == "object":
#             df[c] = df[c].apply(normalize_text_value)

#     # Para NOMBRE, solo convertir a mayúsculas sin limpieza de caracteres especiales
#     if col_nombre:
#         df[col_nombre] = df[col_nombre].apply(lambda x: str(x).upper() if pd.notna(x) else "")
    
#     # Las demás columnas mantienen su limpieza normal
#     if col_desc:
#         df[col_desc] = df[col_desc].apply(clean_alnum_spaces)
#     if col_cat:
#         df[col_cat] = df[col_cat].apply(clean_category_value)

#     if col_unidad:
#         df[col_unidad] = df[col_unidad].apply(clean_unit_value)
#     else:
#         col_unidad = "__UNIDAD__"
#         df[col_unidad] = "UNIDAD"

#     if col_marca:
#         df[col_marca] = df[col_marca].apply(
#             lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
#         )
#     else:
#         col_marca = "__MARCA__"
#         df[col_marca] = "S/M"

#     if col_modelo:
#         df[col_modelo] = df[col_modelo].apply(
#             lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
#         )
#     else:
#         col_modelo = "__MODELO__"
#         df[col_modelo] = "S/M"

#     # PORCENTAJE ahora SIEMPRE 18
#     porcentaje_default = 18.0
#     if col_porcentaje:
#         df[col_porcentaje] = df[col_porcentaje].apply(to_number).apply(
#             lambda x: porcentaje_default if _is_null(x) or x <= 0 else x
#         )
#     else:
#         col_porcentaje = "__PORCENTAJE__"
#         df[col_porcentaje] = porcentaje_default

#     # ===== FILTRO DE SELECCIÓN - CORREGIDO =====
#     # ===== FILTRO DE SELECCIÓN - CORREGIDO =====
#     if selected_row_ids is not None and len(selected_row_ids) > 0:
#         wanted = set(int(x) for x in selected_row_ids)

#         # 🔥 Calcular qué filas pertenecen a algún grupo duplicado
#         # Para eso necesitamos saber cuáles son los IDs de TODOS los duplicados
#         # (los que el backend detectó como duplicados por nombre y por código)

#         col_nombre_local = _find_col(df, "NOMBRE")
#         col_codigo_local = _find_col(df, "CODIGO")

#         ids_en_grupos_nombre = set()
#         if col_nombre_local:
#             s = df[col_nombre_local].astype(str).str.strip()
#             dup_mask_nombre = s.ne("") & df[col_nombre_local].duplicated(keep=False)
#             ids_en_grupos_nombre = set(df.loc[dup_mask_nombre, ROW_ID_COL].astype(int))

#         ids_en_grupos_codigo = set()
#         if col_codigo_local:
#             s_cod = df[col_codigo_local].astype(str).str.strip()
#             dup_mask_codigo = s_cod.ne("") & s_cod.ne("nan") & df[col_codigo_local].duplicated(keep=False)
#             ids_en_grupos_codigo = set(df.loc[dup_mask_codigo, ROW_ID_COL].astype(int))

#         # Todos los IDs que estuvieron en algún grupo de duplicados
#         todos_los_ids_duplicados = ids_en_grupos_nombre | ids_en_grupos_codigo

#         # Mantener:
#         # 1. Las filas que NO son duplicadas (estaban bien) → siempre pasan
#         # 2. Las filas duplicadas que el usuario seleccionó → pasan
#         # 3. Las filas duplicadas que el usuario NO seleccionó → se descartan
#         keep_mask = df[ROW_ID_COL].apply(
#             lambda row_id: (int(row_id) not in todos_los_ids_duplicados) or (int(row_id) in wanted)
#         )
#         df = df.loc[keep_mask].copy().reset_index(drop=True)

#         print(f"✅ [BACKEND] Total duplicados detectados: {len(todos_los_ids_duplicados)}")
#         print(f"✅ [BACKEND] Seleccionados de duplicados: {len(wanted)}")
#         print(f"✅ [BACKEND] Filas finales (buenas + seleccionadas): {len(df)} de {before_rows}")
        
#         print(f"✅ [BACKEND] Filas seleccionadas: {len(df)} de {before_rows}")

#     # Códigos: usar process_product_code
#     existing_codigo = set()
#     codes_fixed = 0
#     codigos_info = []

#     def procesar_codigo_con_registro(v, row_idx):
#         nonlocal codes_fixed
#         resultado = process_product_code(v, existing_codigo, row_idx)
        
#         if resultado["es_generico"]:
#             codes_fixed += 1
        
#         codigos_info.append({
#             "fila": row_idx + 5,
#             "original": resultado["codigo_original"],
#             "final": resultado["codigo_final"],
#             "es_generico": resultado["es_generico"],
#             "razon": resultado["razon"]
#         })
        
#         return resultado["codigo_final"]

#     if col_codigo:
#         df[col_codigo] = [procesar_codigo_con_registro(v, i) for i, v in enumerate(df[col_codigo])]

#     # Código padre y alterno
#     if col_codigo_padre:
#         df[col_codigo_padre] = df[col_codigo_padre].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

#     if col_codigo_alterno:
#         df[col_codigo_alterno] = df[col_codigo_alterno].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

#     # ALMACENABLE
#     if col_almacenable:
#         df[col_almacenable] = df[col_almacenable].apply(
#             lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO"
#         )
#     else:
#         col_almacenable = "__ALMACENABLE__"
#         df[col_almacenable] = "SI"

#     # Numéricos + defaults
#     if col_pcost:
#         df[col_pcost] = df[col_pcost].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
#     else:
#         col_pcost = "__PCOST__"
#         df[col_pcost] = 0.0

#     if col_pventa:
#         df[col_pventa] = df[col_pventa].apply(to_number).apply(lambda x: 1.0 if _is_null(x) else x)
#     else:
#         col_pventa = "__PVENTA__"
#         df[col_pventa] = 1.0

#     if col_stock:
#         df[col_stock] = df[col_stock].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
#     else:
#         col_stock = "__STOCK__"
#         df[col_stock] = 0.0

#     if col_stock_min:
#         df[col_stock_min] = df[col_stock_min].apply(to_number)

#     if col_cat:
#         df[col_cat] = df[col_cat].apply(lambda x: x if str(x).strip() else "SIN CATEGORIA")
#     else:
#         col_cat = "__CAT__"
#         df[col_cat] = "SIN CATEGORIA"

#     # APLICAR IGV A TODOS LOS DATOS ANTES DE LA AUDITORÍA
#     df_con_igv = df.copy()
        
#     if apply_igv_sale and col_pventa:
#         df_con_igv[col_pventa] = df_con_igv[col_pventa].apply(lambda x: x * IGV_FACTOR if not _is_null(x) else x)

#     # 🔴 REDONDEAR AQUÍ DESPUÉS DE IGV
#     if round_numeric is not None:
#         num_cols = df_con_igv.select_dtypes(include=["number"]).columns
#         df_con_igv[num_cols] = df_con_igv[num_cols].round(round_numeric)

#     # Auditoría + correcciones (usando df_con_igv como base)
#     errores = []
#     ok_mask = []
#     corrected = df_con_igv.copy()

#     def push_error(i, codigo, colname, valor, err, solucion, comentario):
#         errores.append(
#             {
#                 "Código": codigo,
#                 "Ubicación (Fila / Columna)": f"{i+2} / {colname}",
#                 "Valor Detectado con error": valor,
#                 "Errores Detectados": err,
#                 "Solución Sugerida (Dato Listo)": solucion,
#                 "Comentarios": comentario,
#             }
#         )

#     for i in range(len(df_con_igv)):
#         ok = True

#         codigo = df_con_igv.at[i, col_codigo] if col_codigo else ""
#         nombre = df_con_igv.at[i, col_nombre] if col_nombre else ""
#         unidad = df_con_igv.at[i, col_unidad] if col_unidad else ""
#         categoria = df_con_igv.at[i, col_cat] if col_cat else "SIN CATEGORIA"

#         pc = float(df_con_igv.at[i, col_pcost])
#         pv = float(df_con_igv.at[i, col_pventa])
#         st = float(df_con_igv.at[i, col_stock])

#         if not str(codigo).strip():
#             ok = False
#             push_error(i, codigo, col_codigo or "CODIGO", "", "CÓDIGO VACÍO", codigo, "Código es obligatorio.")

#         if not str(nombre).strip():
#             ok = False
#             push_error(i, codigo, col_nombre or "NOMBRE", "", "NOMBRE VACÍO", "", "Nombre es obligatorio.")

#         if not str(unidad).strip():
#             ok = False
#             push_error(i, codigo, col_unidad or "UNIDAD", "", "UNIDAD VACÍA", "UNIDAD", "Unidad es obligatoria. Se asigna UNIDAD.")

#         if str(categoria).strip() == "SIN CATEGORIA":
#             push_error(i, codigo, col_cat or "CATEGORIA", "", "CATEGORÍA VACÍA -> DEFAULT", "SIN CATEGORIA", "Se asignó default por categoría vacía/ inválida.")

#         if st < 0:
#             ok = False
#             corrected.at[i, col_stock] = 0.0
#             push_error(i, codigo, col_stock, st, "STOCK NEGATIVO", 0.0, "Stock no puede ser negativo. Se ajustó a 0.")

#         # ===== REGLAS PARA PRECIO COSTO =====
#         if pc < 0:
#             ok = False
#             corrected.at[i, col_pcost] = 0.0
#             push_error(i, codigo, col_pcost, pc, "PRECIO COSTO NEGATIVO", 0.0, "Costo negativo. Se ajustó a 0.")
#         elif pd.isna(df_con_igv.at[i, col_pcost]) or str(df_con_igv.at[i, col_pcost]).strip() == "":
#             ok = False
#             corrected.at[i, col_pcost] = 0.0
#             push_error(i, codigo, col_pcost, "", "PRECIO COSTO VACÍO", 0.0, "Costo vacío. Se ajustó a 0.")

#         # ===== REGLAS PARA PRECIO VENTA =====
#         if pv < 0:
#             ok = False
#             corrected.at[i, col_pventa] = 1.0
#             push_error(i, codigo, col_pventa, pv, "PRECIO VENTA NEGATIVO", 1.0, "Venta negativa. Se ajustó a 1.")
#         elif pd.isna(df_con_igv.at[i, col_pventa]) or str(df_con_igv.at[i, col_pventa]).strip() == "":
#             ok = False
#             corrected.at[i, col_pventa] = 1.0
#             push_error(i, codigo, col_pventa, "", "PRECIO VENTA VACÍO", 1.0, "Venta vacía. Se ajustó a 1.")
#         else:
#             pc_corregido = float(corrected.at[i, col_pcost])
#             if pv <= pc_corregido:
#                 ok = False
#                 corrected.at[i, col_pventa] = 1.0
#                 push_error(i, codigo, col_pventa, pv, f"PRECIO VENTA ({pv}) <= PRECIO COSTO ({pc_corregido})", 1.0, "Venta debe ser mayor que costo. Se ajustó a 1.")

#         ok_mask.append(ok)

#     errores_df = pd.DataFrame(
#         errores,
#         columns=[
#             "Código",
#             "Ubicación (Fila / Columna)",
#             "Valor Detectado con error",
#             "Errores Detectados",
#             "Solución Sugerida (Dato Listo)",
#             "Comentarios",
#         ],
#     )

#     # DataFrame de códigos procesados
#     codigos_df = pd.DataFrame(codigos_info, columns=[
#         "Fila", "Código Original", "Código Final", 
#         "Es Genérico", "Razón"
#     ])

#     productos_ok = df_con_igv[pd.Series(ok_mask)].copy()
#     productos_corregidos = corrected[~pd.Series(ok_mask)].copy()

#     # eliminar row_id antes de escribir
#     for dfx in (df_con_igv, corrected, productos_ok, productos_corregidos):
#         if ROW_ID_COL in dfx.columns:
#             dfx.drop(columns=[ROW_ID_COL], inplace=True)

#     # ===== PLANTILLA API CON EL FORMATO EXACTO =====
#     # Usamos 'corrected' que tiene los datos con las correcciones aplicadas
#     df_final = corrected.copy()
    
#     # Valores por defecto
#     rango_precio_default = "0-0-0"
#     tax_cost_percent_default = 18
    
#     # Usar el nombre de la tienda para la columna
#     nombre_columna_tienda = f"w_{tienda_nombre}"
    
#     # Usar el warehouse_id si se proporcionó
   

#     valor_warehouse = df_final[col_stock] if col_stock and col_stock in df_final.columns else 0
    
#     # Crear DataFrame con el formato exacto
#     plantilla_api = pd.DataFrame()
    
#     # Asignar cada columna con validación de existencia
#     plantilla_api["name"] = df_final[col_nombre] if col_nombre and col_nombre in df_final.columns else pd.Series([""] * len(df_final))
#     plantilla_api["description"] = df_final[col_desc] if col_desc and col_desc in df_final.columns else pd.Series([""] * len(df_final))
#     plantilla_api["parent_code"] = df_final[col_codigo_padre] if col_codigo_padre and col_codigo_padre in df_final.columns else pd.Series([""] * len(df_final))
#     plantilla_api["code"] = df_final[col_codigo] if col_codigo and col_codigo in df_final.columns else pd.Series([""] * len(df_final))
#     plantilla_api["alt_codes"] = df_final[col_codigo_alterno] if col_codigo_alterno and col_codigo_alterno in df_final.columns else pd.Series([""] * len(df_final))
#     plantilla_api["category_name"] = df_final[col_cat] if col_cat and col_cat in df_final.columns else pd.Series(["SIN CATEGORIA"] * len(df_final))
#     plantilla_api["stock"] = df_final[col_stock] if col_stock and col_stock in df_final.columns else pd.Series([0] * len(df_final))
#     plantilla_api["stock_min"] = df_final[col_stock_min] if col_stock_min and col_stock_min in df_final.columns else pd.Series([0] * len(df_final))
#     plantilla_api["cost"] = df_final[col_pcost] if col_pcost and col_pcost in df_final.columns else pd.Series([0] * len(df_final))
#     plantilla_api["price"] = df_final[col_pventa] if col_pventa and col_pventa in df_final.columns else pd.Series([1] * len(df_final))
#     plantilla_api["tax_cost_percent"] = tax_cost_percent_default
#     plantilla_api["rango_precio_1"] = rango_precio_default
#     plantilla_api["measure_unit_name"] = df_final[col_unidad] if col_unidad and col_unidad in df_final.columns else pd.Series(["UNIDAD"] * len(df_final))
#     plantilla_api["brand_name"] = df_final[col_marca] if col_marca and col_marca in df_final.columns else pd.Series(["S/M"] * len(df_final))
#     plantilla_api["model"] = df_final[col_modelo] if col_modelo and col_modelo in df_final.columns else pd.Series(["S/M"] * len(df_final))
#     plantilla_api["storable"] = df_final[col_almacenable] if col_almacenable and col_almacenable in df_final.columns else pd.Series(["SI"] * len(df_final))
#     plantilla_api[nombre_columna_tienda] = valor_warehouse
#     plantilla_api["precio_venta_1"] = df_final[col_pventa] if col_pventa and col_pventa in df_final.columns else pd.Series([1] * len(df_final))
    
#     # Orden exacto de columnas
#     columnas_ordenadas = [
#         "name", "description", "parent_code", "code", "alt_codes",
#         "category_name", "stock", "stock_min", "cost", "price",
#         "tax_cost_percent", "rango_precio_1", "measure_unit_name",
#         "brand_name", "model", "storable", nombre_columna_tienda, "precio_venta_1"
#     ]
    
#     plantilla_api = plantilla_api[columnas_ordenadas]

#     # ===== EXPORTACIÓN SEGÚN EL CASO =====
#     out = io.BytesIO()
#     with pd.ExcelWriter(out, engine="openpyxl") as w:
#         if selected_row_ids is not None and len(selected_row_ids) > 0:
#             # ✅ CASO 1: Hay selección de filas - Exportar SOLO productos
#             print(f"📦 [BACKEND] Exportando SOLO hoja productos con {len(plantilla_api)} filas")
#             plantilla_api.to_excel(w, index=False, sheet_name="productos")
#         else:
#             # ✅ CASO 2: No hay selección - Exportar todas las hojas (QA completo)
#             print("📦 [BACKEND] Exportando todas las hojas (QA completo)")
#             errores_df.to_excel(w, index=False, sheet_name="Errores_Detectados")
#             codigos_df.to_excel(w, index=False, sheet_name="Códigos_Procesados")
#             productos_ok.to_excel(w, index=False, sheet_name="Productos_OK")
#             productos_corregidos.to_excel(w, index=False, sheet_name="Productos_Corregidos")
#             plantilla_api.to_excel(w, index=False, sheet_name="productos")

#     stats = {
#         "rows_before": int(before_rows),
#         "rows_ok": int(len(productos_ok)),
#         "rows_corrected": int(len(productos_corregidos)),
#         "errors_count": int(len(errores_df)),
#         "codes_fixed": int(codes_fixed),
#         "codigos_info": codigos_info,
#         "warehouse_id": warehouse_id,
#         "selected_count": len(selected_row_ids) if selected_row_ids else 0,
#     }

#     return out.getvalue(), stats

# app/services/excel_normalize_service.py

import io
import pandas as pd
from typing import Optional, Tuple
from .excel_cleaners import (
    normalize_text_value, clean_alnum_spaces, clean_category_value,
    clean_unit_value, clean_product_code, is_valid_product_code,
    generate_unique_code, to_number, _find_col, _is_null, _drop_all_empty_rows,
    IGV_FACTOR, ROW_ID_COL_DEFAULT, process_product_code
)

# ============================================================
# NORMALIZACIÓN A DF (para /excel/analyze) - CARGA NORMAL
# ============================================================
def normalize_to_dataframe(
    excel_bytes: bytes,
    round_numeric: Optional[int] = None,
) -> tuple[pd.DataFrame, dict, dict]:
    df = pd.read_excel(io.BytesIO(excel_bytes), engine="openpyxl", header=3)
    before_rows = len(df)

    df.columns = [normalize_text_value(c) for c in df.columns]

    col_codigo = _find_col(df, "CODIGO")
    col_nombre = _find_col(df, "NOMBRE")
    col_desc = _find_col(df, "DESCRIPCION")
    col_cat = _find_col(df, "CATEGORIA")
    col_pcost = _find_col(df, "PRECIO DE COSTO")
    col_pventa = _find_col(df, "PRECIO DE VENTA")
    col_unidad = _find_col(df, "UNIDAD")
    col_stock = _find_col(df, "CANTIDAD") or _find_col(df, "STOCK")
    col_stock_min = _find_col(df, "STOCK MINIMO")
    col_marca = _find_col(df, "MARCA")
    col_modelo = _find_col(df, "MODELO")
    col_porcentaje = _find_col(df, "PORCENTAJE") or _find_col(df, "PORCENTAJE COSTO")
    col_codigo_padre = _find_col(df, "CODIGO PADRE")
    col_codigo_alterno = _find_col(df, "CODIGO ALTERNO")
    col_almacenable = _find_col(df, "ALMACENABLE")

    for c in df.columns:
        if df[c].dtype == "object":
            df[c] = df[c].apply(normalize_text_value)

    if col_nombre:
        df[col_nombre] = df[col_nombre].apply(lambda x: str(x).upper() if pd.notna(x) else "")
    if col_desc:
        df[col_desc] = df[col_desc].apply(clean_alnum_spaces)
    if col_cat:
        df[col_cat] = df[col_cat].apply(clean_category_value)

    if col_unidad:
        df[col_unidad] = df[col_unidad].apply(clean_unit_value)
    else:
        col_unidad = "__UNIDAD__"
        df[col_unidad] = "UNIDAD"

    if col_marca:
        df[col_marca] = df[col_marca].apply(
            lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
        )
    else:
        col_marca = "__MARCA__"
        df[col_marca] = "S/M"

    if col_modelo:
        df[col_modelo] = df[col_modelo].apply(
            lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
        )
    else:
        col_modelo = "__MODELO__"
        df[col_modelo] = "S/M"

    # Procesar códigos usando process_product_code
    existing_codigo = set()
    codes_fixed = 0
    codigos_info = []

    def procesar_codigo_con_registro(v, row_idx):
        nonlocal codes_fixed
        resultado = process_product_code(v, existing_codigo, row_idx)
        
        if resultado["es_generico"]:
            codes_fixed += 1
        
        codigos_info.append({
            "fila": row_idx + 5,
            "original": resultado["codigo_original"],
            "final": resultado["codigo_final"],
            "es_generico": resultado["es_generico"],
            "razon": resultado["razon"]
        })
        
        return resultado["codigo_final"]

    if col_codigo:
        df[col_codigo] = [procesar_codigo_con_registro(v, i) for i, v in enumerate(df[col_codigo])]

    # Código padre y alterno
    if col_codigo_padre:
        df[col_codigo_padre] = df[col_codigo_padre].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")
    
    if col_codigo_alterno:
        df[col_codigo_alterno] = df[col_codigo_alterno].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

    # PORCENTAJE ahora SIEMPRE 18
    porcentaje_default = 18.0
    if col_porcentaje:
        df[col_porcentaje] = df[col_porcentaje].apply(to_number).apply(
            lambda x: porcentaje_default if _is_null(x) or x <= 0 else x
        )
    else:
        col_porcentaje = "__PORCENTAJE__"
        df[col_porcentaje] = porcentaje_default

    # ALMACENABLE
    if col_almacenable:
        df[col_almacenable] = df[col_almacenable].apply(
            lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO"
        )
    else:
        col_almacenable = "__ALMACENABLE__"
        df[col_almacenable] = "SI"

    # Numéricos
    if col_pcost:
        df[col_pcost] = df[col_pcost].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
    else:
        col_pcost = "__PCOST__"
        df[col_pcost] = 0.0

    if col_pventa:
        df[col_pventa] = df[col_pventa].apply(to_number).apply(lambda x: 1.0 if _is_null(x) else x)
    else:
        col_pventa = "__PVENTA__"
        df[col_pventa] = 1.0

    if col_stock:
        df[col_stock] = df[col_stock].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
    else:
        col_stock = "__STOCK__"
        df[col_stock] = 0.0

    if col_stock_min:
        df[col_stock_min] = df[col_stock_min].apply(to_number)

    if col_cat:
        df[col_cat] = df[col_cat].apply(lambda x: x if str(x).strip() else "SIN CATEGORIA")
    else:
        col_cat = "__CAT__"
        df[col_cat] = "SIN CATEGORIA"

    if round_numeric is not None:
        num_cols = df.select_dtypes(include=["number"]).columns
        df[num_cols] = df[num_cols].round(round_numeric)

    meta = {
        "col_codigo": col_codigo,
        "col_nombre": col_nombre,
        "col_desc": col_desc,
        "col_cat": col_cat,
        "col_pcost": col_pcost,
        "col_pventa": col_pventa,
        "col_unidad": col_unidad,
        "col_stock": col_stock,
        "col_stock_min": col_stock_min,
        "col_marca": col_marca,
        "col_modelo": col_modelo,
        "col_porcentaje": col_porcentaje,
        "col_codigo_padre": col_codigo_padre,
        "col_codigo_alterno": col_codigo_alterno,
        "col_almacenable": col_almacenable,
    }

    stats = {
        "rows_before": int(before_rows), 
        "codes_fixed": int(codes_fixed),
        "codigos_info": codigos_info
    }
    return df, meta, stats


# ============================================================
# FUNCIÓN PRINCIPAL (genera Excel QA) - CARGA NORMAL
# ============================================================
def normalize_excel_bytes(
    excel_bytes: bytes,
    round_numeric: Optional[int] = None,
    selected_row_ids: Optional[list[int]] = None,
    apply_igv_cost: bool = False,
    apply_igv_sale: bool = False,
    tienda_nombre: str = "Tienda1",
    warehouse_id: Optional[int] = None,
) -> Tuple[bytes, dict]:
    ROW_ID_COL = ROW_ID_COL_DEFAULT

    df = pd.read_excel(io.BytesIO(excel_bytes), engine="openpyxl", header=3)
    before_rows = len(df)

    df.columns = [normalize_text_value(c) for c in df.columns]

    # Row id estable para UI
    df[ROW_ID_COL] = range(5, 5 + len(df))

    col_codigo = _find_col(df, "CODIGO")
    col_nombre = _find_col(df, "NOMBRE")
    col_codigo_padre = _find_col(df, "CODIGO PADRE")
    col_codigo_alterno = _find_col(df, "CODIGO ALTERNO")
    col_desc = _find_col(df, "DESCRIPCION")
    col_cat = _find_col(df, "CATEGORIA")
    col_pcost = _find_col(df, "PRECIO DE COSTO")
    col_pventa = _find_col(df, "PRECIO DE VENTA")
    col_unidad = _find_col(df, "UNIDAD")
    col_porcentaje = _find_col(df, "PORCENTAJE") or _find_col(df, "PORCENTAJE COSTO")
    col_marca = _find_col(df, "MARCA")
    col_modelo = _find_col(df, "MODELO")
    col_almacenable = _find_col(df, "ALMACENABLE")
    col_stock = _find_col(df, "CANTIDAD") or _find_col(df, "STOCK")
    col_stock_min = _find_col(df, "STOCK MINIMO")

    for c in df.columns:
        if df[c].dtype == "object":
            df[c] = df[c].apply(normalize_text_value)

    # Para NOMBRE, solo convertir a mayúsculas sin limpieza de caracteres especiales
    if col_nombre:
        df[col_nombre] = df[col_nombre].apply(lambda x: str(x).upper() if pd.notna(x) else "")
    
    # Las demás columnas mantienen su limpieza normal
    if col_desc:
        df[col_desc] = df[col_desc].apply(clean_alnum_spaces)
    if col_cat:
        df[col_cat] = df[col_cat].apply(clean_category_value)

    if col_unidad:
        df[col_unidad] = df[col_unidad].apply(clean_unit_value)
    else:
        col_unidad = "__UNIDAD__"
        df[col_unidad] = "UNIDAD"

    if col_marca:
        df[col_marca] = df[col_marca].apply(
            lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
        )
    else:
        col_marca = "__MARCA__"
        df[col_marca] = "S/M"

    if col_modelo:
        df[col_modelo] = df[col_modelo].apply(
            lambda x: "S/M" if pd.isna(x) or str(x).strip() == "" else str(x).strip()
        )
    else:
        col_modelo = "__MODELO__"
        df[col_modelo] = "S/M"

    # PORCENTAJE ahora SIEMPRE 18
    porcentaje_default = 18.0
    if col_porcentaje:
        df[col_porcentaje] = df[col_porcentaje].apply(to_number).apply(
            lambda x: porcentaje_default if _is_null(x) or x <= 0 else x
        )
    else:
        col_porcentaje = "__PORCENTAJE__"
        df[col_porcentaje] = porcentaje_default

    # ===== FILTRO DE SELECCIÓN - CORREGIDO =====
    if selected_row_ids is not None and len(selected_row_ids) > 0:
        wanted = set(int(x) for x in selected_row_ids if x is not None)

        # Calcular qué filas pertenecen a algún grupo duplicado
        col_nombre_local = _find_col(df, "NOMBRE")
        col_codigo_local = _find_col(df, "CODIGO")

        ids_en_grupos_nombre = set()
        if col_nombre_local:
            s = df[col_nombre_local].astype(str).str.strip()
            dup_mask_nombre = s.ne("") & df[col_nombre_local].duplicated(keep=False)
            ids_en_grupos_nombre = set(df.loc[dup_mask_nombre, ROW_ID_COL].astype(int))

        ids_en_grupos_codigo = set()
        if col_codigo_local:
            s_cod = df[col_codigo_local].astype(str).str.strip()
            dup_mask_codigo = s_cod.ne("") & s_cod.ne("nan") & df[col_codigo_local].duplicated(keep=False)
            ids_en_grupos_codigo = set(df.loc[dup_mask_codigo, ROW_ID_COL].astype(int))

        # Todos los IDs que estuvieron en algún grupo de duplicados
        todos_los_ids_duplicados = ids_en_grupos_nombre | ids_en_grupos_codigo

        # Mantener:
        # 1. Las filas que NO son duplicadas (estaban bien) → siempre pasan
        # 2. Las filas duplicadas que el usuario seleccionó → pasan
        # 3. Las filas duplicadas que el usuario NO seleccionó → se descartan
        keep_mask = df[ROW_ID_COL].apply(
            lambda row_id: (int(row_id) not in todos_los_ids_duplicados) or (int(row_id) in wanted)
        )
        df = df.loc[keep_mask].copy().reset_index(drop=True)

        print(f" Total duplicados detectados: {len(todos_los_ids_duplicados)}")
        print(f" Seleccionados de duplicados: {len(wanted)}")
        print(f" Filas finales (buenas + seleccionadas): {len(df)} de {before_rows}")

    # Códigos: usar process_product_code
    existing_codigo = set()
    codes_fixed = 0
    codigos_info = []

    def procesar_codigo_con_registro(v, row_idx):
        nonlocal codes_fixed
        resultado = process_product_code(v, existing_codigo, row_idx)
        
        if resultado["es_generico"]:
            codes_fixed += 1
        
        codigos_info.append({
            "fila": row_idx + 5,
            "original": resultado["codigo_original"],
            "final": resultado["codigo_final"],
            "es_generico": resultado["es_generico"],
            "razon": resultado["razon"]
        })
        
        return resultado["codigo_final"]

    if col_codigo:
        df[col_codigo] = [procesar_codigo_con_registro(v, i) for i, v in enumerate(df[col_codigo])]

    # Código padre y alterno
    if col_codigo_padre:
        df[col_codigo_padre] = df[col_codigo_padre].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

    if col_codigo_alterno:
        df[col_codigo_alterno] = df[col_codigo_alterno].apply(lambda x: clean_product_code(x) if pd.notna(x) else "")

    # ALMACENABLE
    if col_almacenable:
        df[col_almacenable] = df[col_almacenable].apply(
            lambda x: "SI" if str(x).upper() in ["SI", "S", "YES", "Y", "1", "TRUE"] else "NO"
        )
    else:
        col_almacenable = "__ALMACENABLE__"
        df[col_almacenable] = "SI"

    # Numéricos + defaults
    if col_pcost:
        df[col_pcost] = df[col_pcost].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
    else:
        col_pcost = "__PCOST__"
        df[col_pcost] = 0.0

    if col_pventa:
        df[col_pventa] = df[col_pventa].apply(to_number).apply(lambda x: 1.0 if _is_null(x) else x)
    else:
        col_pventa = "__PVENTA__"
        df[col_pventa] = 1.0

    if col_stock:
        df[col_stock] = df[col_stock].apply(to_number).apply(lambda x: 0.0 if _is_null(x) else x)
    else:
        col_stock = "__STOCK__"
        df[col_stock] = 0.0

    if col_stock_min:
        df[col_stock_min] = df[col_stock_min].apply(to_number)

    if col_cat:
        df[col_cat] = df[col_cat].apply(lambda x: x if str(x).strip() else "SIN CATEGORIA")
    else:
        col_cat = "__CAT__"
        df[col_cat] = "SIN CATEGORIA"

    # APLICAR IGV A TODOS LOS DATOS ANTES DE LA AUDITORÍA
    df_con_igv = df.copy()
        
    if apply_igv_sale and col_pventa:
        df_con_igv[col_pventa] = df_con_igv[col_pventa].apply(lambda x: x * IGV_FACTOR if not _is_null(x) else x)

    # REDONDEAR AQUÍ DESPUÉS DE IGV
    if round_numeric is not None:
        num_cols = df_con_igv.select_dtypes(include=["number"]).columns
        df_con_igv[num_cols] = df_con_igv[num_cols].round(round_numeric)

    # Auditoría + correcciones (usando df_con_igv como base)
    errores = []
    ok_mask = []
    corrected = df_con_igv.copy()

    def push_error(i, codigo, colname, valor, err, solucion, comentario):
        errores.append(
            {
                "Código": codigo,
                "Ubicación (Fila / Columna)": f"{i+2} / {colname}",
                "Valor Detectado con error": valor,
                "Errores Detectados": err,
                "Solución Sugerida (Dato Listo)": solucion,
                "Comentarios": comentario,
            }
        )

    for i in range(len(df_con_igv)):
        ok = True

        codigo = df_con_igv.at[i, col_codigo] if col_codigo else ""
        nombre = df_con_igv.at[i, col_nombre] if col_nombre else ""
        unidad = df_con_igv.at[i, col_unidad] if col_unidad else ""
        categoria = df_con_igv.at[i, col_cat] if col_cat else "SIN CATEGORIA"

        pc = float(df_con_igv.at[i, col_pcost])
        pv = float(df_con_igv.at[i, col_pventa])
        st = float(df_con_igv.at[i, col_stock])

        if not str(codigo).strip():
            ok = False
            push_error(i, codigo, col_codigo or "CODIGO", "", "CÓDIGO VACÍO", codigo, "Código es obligatorio.")

        if not str(nombre).strip():
            ok = False
            push_error(i, codigo, col_nombre or "NOMBRE", "", "NOMBRE VACÍO", "", "Nombre es obligatorio.")

        if not str(unidad).strip():
            ok = False
            push_error(i, codigo, col_unidad or "UNIDAD", "", "UNIDAD VACÍA", "UNIDAD", "Unidad es obligatoria. Se asigna UNIDAD.")

        if str(categoria).strip() == "SIN CATEGORIA":
            push_error(i, codigo, col_cat or "CATEGORIA", "", "CATEGORÍA VACÍA -> DEFAULT", "SIN CATEGORIA", "Se asignó default por categoría vacía/ inválida.")

        if st < 0:
            ok = False
            corrected.at[i, col_stock] = 0.0
            push_error(i, codigo, col_stock, st, "STOCK NEGATIVO", 0.0, "Stock no puede ser negativo. Se ajustó a 0.")

        # ===== REGLAS PARA PRECIO COSTO =====
        if pc < 0:
            ok = False
            corrected.at[i, col_pcost] = 0.0
            push_error(i, codigo, col_pcost, pc, "PRECIO COSTO NEGATIVO", 0.0, "Costo negativo. Se ajustó a 0.")
        elif pd.isna(df_con_igv.at[i, col_pcost]) or str(df_con_igv.at[i, col_pcost]).strip() == "":
            ok = False
            corrected.at[i, col_pcost] = 0.0
            push_error(i, codigo, col_pcost, "", "PRECIO COSTO VACÍO", 0.0, "Costo vacío. Se ajustó a 0.")

        # ===== REGLAS PARA PRECIO VENTA =====
        if pv < 0:
            ok = False
            corrected.at[i, col_pventa] = 1.0
            push_error(i, codigo, col_pventa, pv, "PRECIO VENTA NEGATIVO", 1.0, "Venta negativa. Se ajustó a 1.")
        elif pd.isna(df_con_igv.at[i, col_pventa]) or str(df_con_igv.at[i, col_pventa]).strip() == "":
            ok = False
            corrected.at[i, col_pventa] = 1.0
            push_error(i, codigo, col_pventa, "", "PRECIO VENTA VACÍO", 1.0, "Venta vacía. Se ajustó a 1.")
        else:
            pc_corregido = float(corrected.at[i, col_pcost])
            if pv <= pc_corregido:
                ok = False
                corrected.at[i, col_pventa] = 1.0
                push_error(i, codigo, col_pventa, pv, f"PRECIO VENTA ({pv}) <= PRECIO COSTO ({pc_corregido})", 1.0, "Venta debe ser mayor que costo. Se ajustó a 1.")

        ok_mask.append(ok)

    errores_df = pd.DataFrame(
        errores,
        columns=[
            "Código",
            "Ubicación (Fila / Columna)",
            "Valor Detectado con error",
            "Errores Detectados",
            "Solución Sugerida (Dato Listo)",
            "Comentarios",
        ],
    )

    # DataFrame de códigos procesados
    codigos_df = pd.DataFrame(codigos_info, columns=[
        "Fila", "Código Original", "Código Final", 
        "Es Genérico", "Razón"
    ])

    productos_ok = df_con_igv[pd.Series(ok_mask)].copy()
    productos_corregidos = corrected[~pd.Series(ok_mask)].copy()

    # eliminar row_id antes de escribir
    for dfx in (df_con_igv, corrected, productos_ok, productos_corregidos):
        if ROW_ID_COL in dfx.columns:
            dfx.drop(columns=[ROW_ID_COL], inplace=True)

    # ===== PLANTILLA API CON EL FORMATO EXACTO =====
    # Usamos 'corrected' que tiene los datos con las correcciones aplicadas
    df_final = corrected.copy()
    
    # Valores por defecto
    rango_precio_default = "0-0-0"
    tax_cost_percent_default = 18
    
    # Usar el nombre de la tienda para la columna
    nombre_columna_tienda = f"w_{tienda_nombre}"
    
    # Usar el warehouse_id si se proporcionó
    valor_warehouse = df_final[col_stock] if col_stock and col_stock in df_final.columns else 0
    
    # Crear DataFrame con el formato exacto
    plantilla_api = pd.DataFrame()
    
    # Asignar cada columna con validación de existencia
    plantilla_api["name"] = df_final[col_nombre] if col_nombre and col_nombre in df_final.columns else pd.Series([""] * len(df_final))
    plantilla_api["description"] = df_final[col_desc] if col_desc and col_desc in df_final.columns else pd.Series([""] * len(df_final))
    plantilla_api["parent_code"] = df_final[col_codigo_padre] if col_codigo_padre and col_codigo_padre in df_final.columns else pd.Series([""] * len(df_final))
    plantilla_api["code"] = df_final[col_codigo] if col_codigo and col_codigo in df_final.columns else pd.Series([""] * len(df_final))
    plantilla_api["alt_codes"] = df_final[col_codigo_alterno] if col_codigo_alterno and col_codigo_alterno in df_final.columns else pd.Series([""] * len(df_final))
    plantilla_api["category_name"] = df_final[col_cat] if col_cat and col_cat in df_final.columns else pd.Series(["SIN CATEGORIA"] * len(df_final))
    plantilla_api["stock"] = df_final[col_stock] if col_stock and col_stock in df_final.columns else pd.Series([0] * len(df_final))
    plantilla_api["stock_min"] = df_final[col_stock_min] if col_stock_min and col_stock_min in df_final.columns else pd.Series([0] * len(df_final))
    plantilla_api["cost"] = df_final[col_pcost] if col_pcost and col_pcost in df_final.columns else pd.Series([0] * len(df_final))
    plantilla_api["price"] = df_final[col_pventa] if col_pventa and col_pventa in df_final.columns else pd.Series([1] * len(df_final))
    plantilla_api["tax_cost_percent"] = tax_cost_percent_default
    plantilla_api["rango_precio_1"] = rango_precio_default
    plantilla_api["measure_unit_name"] = df_final[col_unidad] if col_unidad and col_unidad in df_final.columns else pd.Series(["UNIDAD"] * len(df_final))
    plantilla_api["brand_name"] = df_final[col_marca] if col_marca and col_marca in df_final.columns else pd.Series(["S/M"] * len(df_final))
    plantilla_api["model"] = df_final[col_modelo] if col_modelo and col_modelo in df_final.columns else pd.Series(["S/M"] * len(df_final))
    plantilla_api["storable"] = df_final[col_almacenable] if col_almacenable and col_almacenable in df_final.columns else pd.Series(["SI"] * len(df_final))
    plantilla_api[nombre_columna_tienda] = valor_warehouse
    plantilla_api["precio_venta_1"] = df_final[col_pventa] if col_pventa and col_pventa in df_final.columns else pd.Series([1] * len(df_final))
    
    # Orden exacto de columnas
    columnas_ordenadas = [
        "name", "description", "parent_code", "code", "alt_codes",
        "category_name", "stock", "stock_min", "cost", "price",
        "tax_cost_percent", "rango_precio_1", "measure_unit_name",
        "brand_name", "model", "storable", nombre_columna_tienda, "precio_venta_1"
    ]
    
    plantilla_api = plantilla_api[columnas_ordenadas]

    # ===== EXPORTACIÓN SEGÚN EL CASO =====
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        if selected_row_ids is not None and len(selected_row_ids) > 0:
            # CASO 1: Hay selección de filas - Exportar SOLO productos
            print(f" Exportando SOLO hoja productos con {len(plantilla_api)} filas")
            plantilla_api.to_excel(w, index=False, sheet_name="productos")
        else:
            # CASO 2: No hay selección - Exportar todas las hojas (QA completo)
            print(" Exportando todas las hojas (QA completo)")
            errores_df.to_excel(w, index=False, sheet_name="Errores_Detectados")
            codigos_df.to_excel(w, index=False, sheet_name="Códigos_Procesados")
            productos_ok.to_excel(w, index=False, sheet_name="Productos_OK")
            productos_corregidos.to_excel(w, index=False, sheet_name="Productos_Corregidos")
            plantilla_api.to_excel(w, index=False, sheet_name="productos")

    stats = {
        "rows_before": int(before_rows),
        "rows_ok": int(len(productos_ok)),
        "rows_corrected": int(len(productos_corregidos)),
        "errors_count": int(len(errores_df)),
        "codes_fixed": int(codes_fixed),
        "codigos_info": codigos_info,
        "warehouse_id": warehouse_id,
        "selected_count": len(selected_row_ids) if selected_row_ids else 0,
    }

    return out.getvalue(), stats