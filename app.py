"""MI39 Generator Online - DATA MASTER independiente por sesión."""
from __future__ import annotations

from io import BytesIO
from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
import streamlit as st
import openpyxl

APP_TITLE = "MI39 Generator"
SESSION_NAME = "MY_MI39"
TRANSACTION = "MI09"

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed",
)


def txt(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(Decimal(str(value)).normalize(), "f")
    return str(value).strip()


def first_char(value: Any) -> str:
    return txt(value)[:1]


def right(value: Any, width: int, field: str) -> str:
    value = txt(value)
    if len(value) > width:
        raise ValueError(f"{field}: '{value}' supera {width} caracteres.")
    return value.ljust(width)


def parse_date(value: Any, field: str, row: int, filename: str) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y%m%d")
    if isinstance(value, date):
        return value.strftime("%Y%m%d")
    value = txt(value)
    if not value:
        raise ValueError(f"{filename} · fila {row}: falta {field}.")
    if len(value) == 8 and value.isdigit():
        return value
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(value, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    raise ValueError(f"{filename} · fila {row}: fecha no reconocida en {field}: '{value}'.")


def parse_qty(value: Any, row: int, filename: str) -> Decimal:
    if value is None or txt(value) == "":
        raise ValueError(f"{filename} · fila {row}: falta la cantidad.")
    raw = txt(value).replace(" ", "")
    if "," in raw and "." not in raw:
        raw = raw.replace(",", ".")
    try:
        qty = Decimal(raw)
    except InvalidOperation:
        raise ValueError(f"{filename} · fila {row}: cantidad no válida '{raw}'.")
    if not qty.is_finite() or qty < 0:
        raise ValueError(f"{filename} · fila {row}: cantidad debe ser >= 0.")
    return qty


def read_master_from_bytes(master_bytes: bytes):
    """Lee catálogo general A/B/C/G y catálogo granel I:L."""
    wb = openpyxl.load_workbook(BytesIO(master_bytes), data_only=True, read_only=True)
    try:
        if "DATA MASTER" not in wb.sheetnames:
            raise ValueError("El archivo no contiene la pestaña 'DATA MASTER'.")
        ws = wb["DATA MASTER"]
        ws.reset_dimensions()

        materials = {}
        numeric_materials = {}
        plants = set()
        vendors = set()
        bulk_ids = set()

        for row in ws.iter_rows(min_row=2, max_col=12, values_only=True):
            material = txt(row[0] if len(row) > 0 else None)
            uom = txt(row[1] if len(row) > 1 else None)
            plant = txt(row[2] if len(row) > 2 else None)
            vendor = txt(row[6] if len(row) > 6 else None)

            if material:
                materials[material] = uom
                if material.isdigit():
                    numeric_materials.setdefault(str(int(material)), []).append(material)
            if plant:
                plants.add(plant)
            if vendor:
                vendors.add(vendor)

            # Columnas I, J, K y L: Material, Plant, ID y flag de granel.
            bulk_material = txt(row[8] if len(row) > 8 else None)
            bulk_plant = txt(row[9] if len(row) > 9 else None)
            bulk_id = txt(row[10] if len(row) > 10 else None)
            bulk_flag = txt(row[11] if len(row) > 11 else None)
            if bulk_material and bulk_plant and bulk_flag:
                # La clave oficial es K; se valida además contra I + J.
                expected_id = bulk_material + bulk_plant
                if bulk_id == expected_id:
                    bulk_ids.add(bulk_id)

        if not materials:
            raise ValueError("No se encontraron materiales en la columna A.")
        if not plants:
            raise ValueError("No se encontraron plantas en la columna C.")
        return {
            "materials": materials,
            "numeric_materials": numeric_materials,
            "plants": plants,
            "vendors": vendors,
            "bulk_ids": bulk_ids,
            "material_count": len(materials),
            "plant_count": len(plants),
            "vendor_count": len(vendors),
            "bulk_count": len(bulk_ids),
        }
    finally:
        wb.close()


def resolve_material(raw: Any, master: dict) -> str:
    material = txt(raw)
    materials = master["materials"]
    if material in materials:
        return material
    if material.isdigit():
        candidates = master["numeric_materials"].get(str(int(material)), [])
        if len(candidates) == 1:
            return candidates[0]
    return material


def process_uploads(uploaded_files, master: dict):
    groups = {}
    errors, warnings = [], []
    total_input_rows = 0
    files_ok = 0

    for uploaded in uploaded_files:
        filename = Path(uploaded.name).name
        try:
            data = BytesIO(uploaded.getvalue())
            wb = openpyxl.load_workbook(data, data_only=True, read_only=True)
        except Exception as exc:
            errors.append(f"{filename}: no se pudo abrir el Excel ({exc}).")
            continue

        if "UPLOAD" not in wb.sheetnames:
            errors.append(f"{filename}: no existe la pestaña UPLOAD.")
            wb.close()
            continue

        upload = wb["UPLOAD"]
        upload.reset_dimensions()
        file_rows = 0

        for row_num, row_values in enumerate(
            upload.iter_rows(min_row=2, max_col=10, values_only=True),
            start=2
        ):
            values = list(row_values)
            if all(v is None or txt(v) == "" for v in values):
                continue

            (raw_material, raw_qty, raw_uom, raw_stock, raw_count_date,
             raw_doc_date, raw_special, raw_plant, raw_sloc, raw_vendor) = values

            if raw_material is None or txt(raw_material) == "":
                errors.append(f"{filename} · fila {row_num}: falta Material Number.")
                continue

            material = resolve_material(raw_material, master)
            if material not in master["materials"]:
                errors.append(
                    f"{filename} · fila {row_num}: material {material} no existe en DATA MASTER (columna A)."
                )
                continue

            master_uom = master["materials"].get(material, "")
            input_uom = txt(raw_uom)
            if not master_uom:
                errors.append(
                    f"{filename} · fila {row_num}: el material {material} no tiene unidad de medida en DATA MASTER (columna B)."
                )
                continue
            if input_uom and input_uom != master_uom:
                errors.append(
                    f"{filename} · fila {row_num}: UME '{input_uom}' incorrecta para material "
                    f"{material}; DATA MASTER indica '{master_uom}'."
                )
                continue
            uom = input_uom or master_uom

            try:
                qty = parse_qty(raw_qty, row_num, filename)
                count_date = parse_date(raw_count_date, "Date of Last Count", row_num, filename)
                doc_date = parse_date(raw_doc_date, "Document Date in Document", row_num, filename)
            except ValueError as exc:
                errors.append(str(exc))
                continue

            stock_type = first_char(raw_stock)
            special = first_char(raw_special)
            plant, sloc, vendor = txt(raw_plant), txt(raw_sloc), txt(raw_vendor)

            invalid = False
            checks = [
                ("UME", uom, 3), ("Centro", plant, 4), ("Almacén", sloc, 4),
                ("Tipo stock", stock_type, 1), ("Indicador stock especial", special, 1),
                ("Proveedor", vendor, 10),
            ]
            for label, value, limit in checks:
                if len(value) > limit:
                    errors.append(f"{filename} · fila {row_num}: {label} '{value}' supera {limit} caracteres.")
                    invalid = True

            material_width = 18 if special else 40
            if len(material) > material_width:
                errors.append(f"{filename} · fila {row_num}: material {material} supera {material_width} caracteres.")
                invalid = True

            if not plant:
                errors.append(f"{filename} · fila {row_num}: falta Plant.")
                invalid = True
            elif plant not in master["plants"]:
                errors.append(
                    f"{filename} · fila {row_num}: la planta {plant} no existe en DATA MASTER (columna C)."
                )
                invalid = True

            if vendor and vendor not in master["vendors"]:
                errors.append(
                    f"{filename} · fila {row_num}: el proveedor {vendor} no existe en DATA MASTER (columna G)."
                )
                invalid = True

            # La existencia de la clave Material + Plant en I:L indica gestión a granel.
            bulk_id = material + plant
            if bulk_id in master["bulk_ids"]:
                warning = (
                    f"{filename} · fila {row_num}: el material {material} del centro {plant} "
                    f"está identificado como material gestionado a granel."
                )
                if warning not in warnings:
                    warnings.append(warning)

            if special == "O" and not vendor:
                errors.append(f"{filename} · fila {row_num}: stock especial O requiere proveedor.")
                invalid = True
            if invalid:
                continue

            # Mantiene el criterio de agrupación de la versión 2.1.
            key = (material, plant, sloc, stock_type, special, vendor, count_date, doc_date)

            if key not in groups:
                groups[key] = {
                    "material": material, "uom": uom, "stock_type": stock_type,
                    "special": special, "plant": plant, "sloc": sloc,
                    "vendor": vendor, "count_date": count_date, "doc_date": doc_date,
                    "quantity": Decimal("0"), "sources": set(), "source_rows": 0,
                }
            elif groups[key]["uom"] != uom:
                errors.append(
                    f"{filename} · fila {row_num}: la UME '{uom}' no coincide con "
                    f"'{groups[key]['uom']}' para el mismo material/centro/almacén/stock."
                )
                continue

            groups[key]["quantity"] += qty
            groups[key]["sources"].add(filename)
            groups[key]["source_rows"] += 1
            file_rows += 1
            total_input_rows += 1

        wb.close()
        files_ok += 1
        if file_rows == 0:
            warnings.append(f"{filename}: no contiene registros utilizables en UPLOAD.")

    if errors:
        return None, errors, warnings, total_input_rows, len(groups), files_ok

    lines, details = [], []
    for index, group in enumerate(groups.values(), start=1):
        g = group
        quantity = format(g["quantity"].normalize(), "f")
        if len(quantity) > 17:
            errors.append(f"Material {g['material']}: cantidad total {quantity} supera 17 caracteres.")
            continue

        # Zero Count solo cuando hay al menos una fila real de UPLOAD y la suma es cero.
        zero_count = g["source_rows"] > 0 and g["quantity"] == 0

        fields = [
            right(SESSION_NAME, 12, "Session name"),
            right(TRANSACTION, 20, "Transaction Code"),
            right(g["special"], 1, "Special Stock Indicator"),
            " ",
            right(g["plant"], 4, "Plant"),
            " " * 16,
            g["count_date"],
            g["doc_date"],
            " " * 8,
            " " * 8,
            g["count_date"][:4],
            " " * 10,
            f"{index:03d}",
            right(g["sloc"] if g["sloc"] else "    ", 4, "Storage Location"),
            " " * 10,
            "X" if zero_count else " ",
            right(g["uom"], 3, "Unit of entry"),
            quantity.zfill(17),
            right(g["stock_type"], 1, "Stock type"),
            " " * 10,
            right(g["material"], 18 if g["special"] else 40, "Material Number"),
            " " * 3,
        ]
        line = "".join(fields)
        if g["vendor"]:
            line += right(g["vendor"], 10, "Supplier's Account Number")
        lines.append(line)
        details.append({
            "Línea": index, "Material": g["material"], "Centro": g["plant"],
            "Almacén": g["sloc"], "Tipo stock": g["stock_type"],
            "Stock especial": g["special"], "Proveedor": g["vendor"],
            "UME": g["uom"], "Cantidad": quantity,
            "Zero Count": "X" if zero_count else "",
            "Filas origen": g["source_rows"],
            "Archivos origen": ", ".join(sorted(g["sources"])),
            "Longitud TXT": len(line),
        })

    if errors:
        return None, errors, warnings, total_input_rows, len(groups), files_ok
    return (lines, details), errors, warnings, total_input_rows, len(groups), files_ok


def render_header():
    st.markdown("""
    <div style="background:linear-gradient(110deg,#143653,#24577a);padding:22px 26px;border-radius:14px;color:white;margin-bottom:18px">
      <div style="font-size:13px;letter-spacing:2px;opacity:.85">SAP INVENTORY MANAGEMENT</div>
      <div style="font-size:30px;font-weight:700;margin-top:4px">MI39 Generator</div>
      <div style="font-size:14px;opacity:.9;margin-top:5px">Consolidación de múltiples Excel · Generación TXT</div>
    </div>
    """, unsafe_allow_html=True)


render_header()

st.info(
    "La DATA MASTER se carga por separado y permanece disponible durante la sesión. "
    "Los Excel de carga solo necesitan contener la pestaña UPLOAD."
)

with st.expander("Antes de cargar archivos: formato esperado", expanded=False):
    st.markdown(
        "- DATA_MASTER.xlsx debe contener la pestaña **DATA MASTER**.\n"
        "- Catálogo general: A Material, B UME, C Plant y G Vendor.\n"
        "- Catálogo de granel: I Material, J Plant, K ID Material + Plant y L indicador.\n"
        "- Cada Excel de carga debe contener la pestaña **UPLOAD**; se leen las columnas A:J desde la fila 2.\n"
        "- Se consolidan registros con la misma combinación de material, centro, almacén, "
        "tipo de stock, indicador de stock especial, proveedor y fechas.\n"
        "- Las cantidades se suman. Si el total consolidado es cero, se marca **Zero Count = X**.\n"
        "- Para stock especial **O**, se exige proveedor y se usa longitud de material de 18 caracteres; "
        "para stock normal, 40 caracteres."
    )

st.subheader("1. DATA MASTER")
master_upload = st.file_uploader(
    "Selecciona el archivo DATA_MASTER.xlsx",
    type=["xlsx", "xlsm"],
    accept_multiple_files=False,
    key="data_master_uploader",
    help="Se carga por separado y se conserva en la sesión actual.",
)

if master_upload is not None:
    new_bytes = master_upload.getvalue()
    if (
        st.session_state.get("data_master_bytes") != new_bytes
        or st.session_state.get("data_master_name") != master_upload.name
    ):
        try:
            parsed = read_master_from_bytes(new_bytes)
            st.session_state["data_master_bytes"] = new_bytes
            st.session_state["data_master_name"] = master_upload.name
            st.session_state["data_master_parsed"] = parsed
            # Al cambiar el maestro, invalidamos resultados calculados con el anterior.
            for key in ("mi39_result", "mi39_errors", "mi39_warnings", "mi39_stats", "mi39_names"):
                st.session_state.pop(key, None)
            st.success(f"DATA MASTER cargado correctamente: {master_upload.name}")
        except Exception as exc:
            st.session_state.pop("data_master_bytes", None)
            st.session_state.pop("data_master_parsed", None)
            st.error(f"No se pudo leer DATA MASTER: {exc}")

master = st.session_state.get("data_master_parsed")
if master:
    st.success(f"DATA MASTER activo: {st.session_state.get('data_master_name', '')}")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Materiales", f"{master['material_count']:,}".replace(",", "."))
    m2.metric("Plantas", master["plant_count"])
    m3.metric("Proveedores", master["vendor_count"])
    m4.metric("Materiales a granel", master["bulk_count"])
else:
    st.warning("Primero debes cargar el DATA_MASTER.xlsx para habilitar las validaciones.")

st.divider()
st.subheader("2. Archivos de carga")
uploaded_files = st.file_uploader(
    "Selecciona uno o varios libros Excel de carga",
    type=["xlsx", "xlsm"],
    accept_multiple_files=True,
    key="upload_files_uploader",
    help="Estos archivos solo necesitan la pestaña UPLOAD. Ya no es necesario incluir DATA MASTER.",
    disabled=not bool(master),
)

if uploaded_files:
    total_bytes = sum(len(f.getvalue()) for f in uploaded_files)
    st.caption(f"{len(uploaded_files)} archivo(s) seleccionado(s) · {total_bytes / (1024*1024):.2f} MB")
    with st.expander("Archivos seleccionados", expanded=False):
        for f in uploaded_files:
            st.write(f"📄 {f.name} — {len(f.getvalue())/1024:.1f} KB")

    if st.button("Analizar y consolidar", type="primary", use_container_width=True, disabled=not bool(master)):
        with st.spinner("Validando contra DATA MASTER y consolidando registros..."):
            result, errors, warnings, input_rows, group_count, files_ok = process_uploads(uploaded_files, master)
        st.session_state["mi39_result"] = result
        st.session_state["mi39_errors"] = errors
        st.session_state["mi39_warnings"] = warnings
        st.session_state["mi39_stats"] = (input_rows, group_count, files_ok)
        st.session_state["mi39_names"] = [f.name for f in uploaded_files]
        st.session_state["mi39_master_name"] = st.session_state.get("data_master_name", "")

if "mi39_result" in st.session_state:
    result = st.session_state["mi39_result"]
    errors = st.session_state["mi39_errors"]
    warnings = st.session_state["mi39_warnings"]
    input_rows, group_count, files_ok = st.session_state["mi39_stats"]

    st.divider()
    st.subheader("Resultado del análisis")

    c1, c2, c3 = st.columns(3)
    c1.metric("Archivos leídos", files_ok)
    c2.metric("Filas válidas", input_rows)
    c3.metric("Líneas consolidadas", group_count)

    for warning in warnings:
        st.warning(warning)

    if errors:
        st.error(f"Se encontraron {len(errors)} error(es). No se generó el TXT.")
        with st.expander("Ver errores", expanded=True):
            for err in errors:
                st.write(f"- {err}")
    elif result:
        lines, details = result
        st.success(f"Validación correcta: {len(lines)} línea(s) listas para generar el TXT.")

        st.subheader("Detalle de consolidación")
        st.dataframe(details, use_container_width=True, hide_index=True)

        zero_rows = sum(1 for row in details if row["Zero Count"] == "X")
        a, b = st.columns(2)
        a.metric("Registros Zero Count", zero_rows)
        b.metric("Registros con cantidad", len(details) - zero_rows)

        txt_content = ("\r\n".join(lines) + "\r\n").encode("utf-8")
        default_name = f"MI39_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        st.download_button(
            "⬇️ Descargar archivo TXT",
            data=txt_content,
            file_name=default_name,
            mime="text/plain",
            type="primary",
            use_container_width=True,
        )

        with st.expander("Vista previa del TXT", expanded=False):
            st.code("\n".join(lines[:20]), language="text")
            if len(lines) > 20:
                st.caption(f"Mostrando las primeras 20 de {len(lines)} líneas.")
    else:
        st.warning("No se encontraron registros utilizables para generar el TXT.")

st.divider()
st.caption(
    "MI39 Generator · Versión online · DATA MASTER y archivos de carga se procesan en memoria durante la sesión; "
    "la aplicación no implementa almacenamiento permanente de los Excel ni de los TXT."
)
