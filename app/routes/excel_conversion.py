# app/routes/excel_conversion.py
from fastapi import APIRouter, UploadFile, File, BackgroundTasks, HTTPException, Query
from fastapi.responses import StreamingResponse
import uuid
import os
import re
import io
from typing import Optional 

from app.services.conversion_processor import (
    generar_excel_conversion_bytes,
    leer_excel_conversion,
    ROW_ID_COL
)

router = APIRouter(prefix="/conversion", tags=["Conversion Excel"])

def cleanup_files(*paths: str):
    for p in paths:
        try:
            if p and os.path.exists(p):
                os.remove(p)
        except Exception:
            pass

def _parse_selected_row_ids_csv(selected_row_ids: str | None) -> set[int]:
    if not selected_row_ids:
        return set()
    parts = [p.strip() for p in selected_row_ids.split(",")]
    out = set()
    for p in parts:
        if not p:
            continue
        if not re.fullmatch(r"\d+", p):
            raise ValueError(f"ID inválido: {p}")
        out.add(int(p))
    return out

@router.post("/excel")
async def convertir_excel(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    apply_igv_cost: bool = Query(default=True, description="Aplicar IGV a precio de costo"),
    apply_igv_sale: bool = Query(default=True, description="Aplicar IGV a precio de venta"),
    is_selva: bool = Query(default=False, description="Modo selva (exonerado de IGV)"),
    tienda_nombre: str = Query(default="Tienda1", description="Nombre de la tienda para columna W-TIENDA1"),
    warehouse_id: Optional[int] = Query(default=None, description="ID de la tienda"),
    selected_row_ids: Optional[str] = Query(default=None, description="CSV de __ROW_ID__: ej 5,9,12"),
    round_numeric: Optional[int] = Query(default=None, description="Ej: 2 para redondear a 2 decimales"),
):
    input_name = f"input_conv_{uuid.uuid4()}.xlsx"
    
    try:
        with open(input_name, "wb") as f:
            f.write(await file.read())
        
        selected_set = _parse_selected_row_ids_csv(selected_row_ids) if selected_row_ids else set()
        
        excel_bytes, stats = generar_excel_conversion_bytes(
            input_path=input_name,
            selected_row_ids=selected_set,
            apply_igv_cost=apply_igv_cost,
            apply_igv_sale=apply_igv_sale,
            is_selva=is_selva,
            tienda_nombre=tienda_nombre,
            round_numeric=round_numeric,
            warehouse_id=warehouse_id,
        )
        
        background_tasks.add_task(cleanup_files, input_name)
        
        # Determinar nombre del archivo según si hay selección
        filename = "resultado_conversion_productos.xlsx" if selected_set else "resultado_conversion_QA.xlsx"
        
        headers = {
            "X-Rows-Before": str(stats.get("rows_before", "")),
            "X-Rows-OK": str(stats.get("rows_ok", "")),
            "X-Rows-Corrected": str(stats.get("rows_corrected", "")),
            "X-Errors-Count": str(stats.get("errors_count", "")),
            "X-Codes-Fixed": str(stats.get("codes_fixed", "")),
            "X-Selected-Count": str(stats.get("selected_count", "0")),
            "Content-Disposition": f'attachment; filename="{filename}"',
        }
        
        return StreamingResponse(
            io.BytesIO(excel_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers,
        )
        
    except Exception as e:
        cleanup_files(input_name)
        raise HTTPException(status_code=500, detail=str(e))

@router.post("/analyze")
async def analyze_conversion_excel(
    file: UploadFile = File(...),
):
    input_name = f"input_conv_{uuid.uuid4()}.xlsx"
    try:
        with open(input_name, "wb") as f:
            f.write(await file.read())
        
        df = leer_excel_conversion(input_name)
        
        grupos = []
        if "NOMBRE DEL PRODUCTO" in df.columns:
            s = df["NOMBRE DEL PRODUCTO"].astype(str).str.strip()
            dup_mask = s.ne("") & df["NOMBRE DEL PRODUCTO"].duplicated(keep=False)
            dups = df.loc[dup_mask]
            
            for nombre, grupo in dups.groupby("NOMBRE DEL PRODUCTO"):
                rows = []
                for _, row in grupo.iterrows():
                    row_dict = {}
                    for col in df.columns[:10]:
                        row_dict[col] = str(row[col])[:50]
                    row_dict[ROW_ID_COL] = int(row[ROW_ID_COL])
                    rows.append(row_dict)
                
                grupos.append({
                    "key": str(nombre),
                    "count": len(grupo),
                    "rows": rows
                })
        
        grupos_codigo = []
        if "CODIGO DEL PRODUCTO" in df.columns:
            s_codigo = df["CODIGO DEL PRODUCTO"].astype(str).str.strip()
            dup_codigo_mask = s_codigo.ne("") & s_codigo.ne("nan") & df["CODIGO DEL PRODUCTO"].duplicated(keep=False)
            dups_codigo = df.loc[dup_codigo_mask]
            
            for codigo, grupo in dups_codigo.groupby("CODIGO DEL PRODUCTO"):
                rows = []
                for _, row in grupo.iterrows():
                    row_dict = {}
                    for col in df.columns:
                        if col != ROW_ID_COL:
                            row_dict[col] = str(row[col])[:100]
                    row_dict["fila"] = int(row[ROW_ID_COL])
                    rows.append(row_dict)
                
                grupos_codigo.append({
                    "codigo": str(codigo),
                    "count": len(grupo),
                    "rows": rows
                })
        
        return {
            "has_duplicates": len(grupos) > 0,
            "groups": grupos,
            "has_code_duplicates": len(grupos_codigo) > 0,
            "code_duplicate_groups": grupos_codigo,
            "columns_hint": list(df.columns[:20])
        }
        
    finally:
        cleanup_files(input_name)