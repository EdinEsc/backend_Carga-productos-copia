# app/routes/upload.py

from fastapi import APIRouter, UploadFile, File, HTTPException, Query, Body
from fastapi.responses import StreamingResponse
import uuid
import io
from typing import Optional  

from app.services.excel_normalize_service import (
    normalize_to_dataframe,
    normalize_excel_bytes,
)

from app.services.excel_cleaners import ROW_ID_COL_DEFAULT

router = APIRouter(prefix="/excel", tags=["excel"])

UPLOADS: dict[str, bytes] = {}

@router.post("/analyze")
async def analyze_excel(
    file: UploadFile = File(...),
    round_numeric: Optional[int] = Query(default=None, description="Ej: 2 para redondear a 2 decimales"),
):
    """Analiza el Excel y detecta duplicados"""
    content = await file.read()

    df_norm, meta, stats = normalize_to_dataframe(content, round_numeric=round_numeric)

    col_nombre = meta.get("col_nombre")
    if not col_nombre:
        raise HTTPException(status_code=400, detail="No se encontró columna NOMBRE")

    ROW_ID_COL = ROW_ID_COL_DEFAULT
    df_norm[ROW_ID_COL] = range(5, 5 + len(df_norm))

    # Construir grupos de duplicados por NOMBRE
    groups = []
    if col_nombre and col_nombre in df_norm.columns:
        s = df_norm[col_nombre].astype(str).str.strip()
        dup_mask = s.ne("") & df_norm[col_nombre].duplicated(keep=False)
        dups = df_norm.loc[dup_mask]
        
        for nombre, grupo in dups.groupby(col_nombre):
            rows = []
            for _, row in grupo.iterrows():
                row_dict = {}
                for col in df_norm.columns[:10]:
                    if col != ROW_ID_COL:
                        row_dict[col] = str(row[col])[:100]
                row_dict["fila"] = int(row[ROW_ID_COL])
                rows.append(row_dict)
            
            groups.append({
                "key": str(nombre),
                "count": len(grupo),
                "rows": rows
            })

    # Construir grupos de duplicados por CÓDIGO
    grupos_codigo = []
    col_codigo = meta.get("col_codigo")
    if col_codigo and col_codigo in df_norm.columns:
        s_codigo = df_norm[col_codigo].astype(str).str.strip()
        dup_codigo_mask = s_codigo.ne("") & s_codigo.ne("nan") & df_norm[col_codigo].duplicated(keep=False)
        dups_codigo = df_norm.loc[dup_codigo_mask]
        
        for codigo, grupo in dups_codigo.groupby(col_codigo):
            rows = []
            for _, row in grupo.iterrows():
                row_dict = {}
                for col in df_norm.columns:
                    if col != ROW_ID_COL:
                        row_dict[col] = str(row[col])[:100]
                row_dict["fila"] = int(row[ROW_ID_COL])
                rows.append(row_dict)
            
            grupos_codigo.append({
                "codigo": str(codigo),
                "count": len(grupo),
                "rows": rows
            })

    upload_id = str(uuid.uuid4())
    UPLOADS[upload_id] = content

    return {
        "upload_id": upload_id,
        "has_duplicates": len(groups) > 0,
        "groups": groups,
        "has_code_duplicates": len(grupos_codigo) > 0,
        "code_duplicate_groups": grupos_codigo,
        "columns_hint": list(df_norm.columns),
        "stats": stats
    }

@router.post("/normalize")
async def normalize_excel(
    upload_id: str = Query(...),
    apply_igv_cost: bool = Query(default=False, description="Aplicar IGV a precio de costo"),
    apply_igv_sale: bool = Query(default=False, description="Aplicar IGV a precio de venta"),
    tienda_nombre: str = Query(default="Tienda1", description="Nombre de la tienda para columna W-TIENDA1"),
    warehouse_id: Optional[int] = Query(default=None, description="ID de la tienda"),
    selected_row_ids: list[int] = Body(default=[]),
    round_numeric: Optional[int] = Query(default=None, description="Ej: 2 para redondear a 2 decimales"),
):
    """Normaliza el Excel y genera el archivo QA con el formato correcto"""
    
    if upload_id not in UPLOADS:
        raise HTTPException(status_code=400, detail="upload_id inválido o expirado")

    content = UPLOADS[upload_id]

    try:
        cleaned_bytes, stats = normalize_excel_bytes(
            excel_bytes=content,
            round_numeric=round_numeric,
            selected_row_ids=selected_row_ids,
            apply_igv_cost=apply_igv_cost,
            apply_igv_sale=apply_igv_sale,
            tienda_nombre=tienda_nombre,
            warehouse_id=warehouse_id,
        )

        # Determinar nombre del archivo según selección
        filename = "archivo_productos.xlsx" if selected_row_ids else "archivo_normalizado_QA.xlsx"

        headers = {
            "X-Rows-Before": str(stats.get("rows_before", "")),
            "X-Rows-OK": str(stats.get("rows_ok", "")),
            "X-Rows-Corrected": str(stats.get("rows_corrected", "")),
            "X-Errors-Count": str(stats.get("errors_count", "")),
            "X-Codes-Fixed": str(stats.get("codes_fixed", "")),
            "X-Warehouse-ID": str(stats.get("warehouse_id", "")),
            "X-Selected-Count": str(stats.get("selected_count", "0")),
        }

        return StreamingResponse(
            io.BytesIO(cleaned_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={**headers, "Content-Disposition": f'attachment; filename="{filename}"'},
        )
        
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))