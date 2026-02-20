"""
Certificate Builder
===================
Generate certificates in bulk from an Excel file and a template image.
Name fields use GreatVibes font; Department/class fields use Aloevera font.

Usage:
    streamlit run app.py
"""

import io
import os
import re
import zipfile

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as pdf_canvas


# ── Constants ────────────────────────────────────────────────────────────────

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.path.join(SCRIPT_DIR, "fonts")

# Available fonts: display_name -> (reportlab_name, filename)
FONTS = {
    "GreatVibes": ("GreatVibes", "GreatVibes-Regular.ttf"),
    "Aloevera-Light": ("AloeveraLight", "Aloevera-Light.otf"),
}


# ── Font helpers ─────────────────────────────────────────────────────────────


def _get_font_path(font_key: str) -> str | None:
    """Return the full path for a font key, or None if missing."""
    if font_key not in FONTS:
        return None
    _, filename = FONTS[font_key]
    path = os.path.join(FONT_DIR, filename)
    return path if os.path.exists(path) else None


def _check_all_fonts() -> list[str]:
    """Return list of font keys that are missing."""
    return [k for k in FONTS if _get_font_path(k) is None]



# ── Data helpers ─────────────────────────────────────────────────────────────


def load_excel(uploaded) -> tuple:
    """Parse uploaded .xlsx, clean data, return (DataFrame, error_string)."""
    try:
        df = pd.read_excel(uploaded, engine="openpyxl")
    except Exception as e:
        return None, str(e)
    df.dropna(how="all", inplace=True)
    if df.empty:
        return None, "The Excel file contains no data rows."
    for c in df.select_dtypes(include="object"):
        df[c] = df[c].astype(str).str.strip().replace("nan", "")
    return df, None


def _safe(text: str) -> str:
    """Sanitize text for use in filenames."""
    t = re.sub(r"[^\w\s-]", "", str(text))
    return re.sub(r"\s+", "_", t.strip()) or "cert"


def _guess(keywords: list[str], cols: list[str]) -> str:
    """Guess which column matches keywords."""
    for kw in keywords:
        for c in cols:
            if kw in c.lower():
                return c
    return cols[0]


# ── Preview (PIL) ────────────────────────────────────────────────────────────


def _draw_aligned_text(draw, text, x, y, font, alignment, color):
    """Draw text on PIL ImageDraw respecting alignment."""
    bbox = draw.textbbox((0, 0), text, font=font)
    tw = bbox[2] - bbox[0]
    if alignment == "center":
        x -= tw // 2
    elif alignment == "right":
        x -= tw
    draw.text((x, y), text, font=font, fill=color)


def _auto_fit_font(font_path: str, text: str, base_size: int, max_width: int):
    """Return a font scaled down so text fits within max_width."""
    if max_width <= 0:
        # No constraint — return font at base size
        try:
            return ImageFont.truetype(font_path, base_size)
        except Exception:
            return ImageFont.load_default()

    # Quick check: if text already fits at base size, skip shrinking loop
    try:
        font = ImageFont.truetype(font_path, base_size)
    except Exception:
        return ImageFont.load_default()
    bbox = font.getbbox(text)
    if (bbox[2] - bbox[0]) <= max_width:
        return font

    fs = base_size
    while fs > 10:
        try:
            font = ImageFont.truetype(font_path, fs)
        except Exception:
            return ImageFont.load_default()
        bbox = font.getbbox(text)
        tw = bbox[2] - bbox[0]
        if tw <= max_width:
            return font
        fs -= 2  # step down by 2px

    try:
        return ImageFont.truetype(font_path, fs)
    except Exception:
        return ImageFont.load_default()


def _preview(
    template: Image.Image, fields: list[dict], row: dict,
    overrides: dict | None = None,
) -> Image.Image:
    """Render preview image with text fields overlaid on the template.

    overrides: optional dict mapping field label -> {"font_size": int}
               to override font size for specific fields on this row.
    """
    img = template.copy()
    draw = ImageDraw.Draw(img)

    for f in fields:
        col = f.get("column")
        if not col or col not in row:
            continue
        text = str(row[col]).strip()
        if not text or text == "nan":
            continue

        x_pos = int(f["x"])
        y_pos = int(f["y"])
        fs = int(f["font_size"])
        max_width = int(f.get("max_width", 0))

        # Apply per-row overrides if present
        label = f.get("label", "")
        if overrides and label in overrides:
            ov = overrides[label]
            if "x" in ov:
                x_pos = int(ov["x"])
            if "y" in ov:
                y_pos = int(ov["y"])
            if "font_size" in ov:
                fs = int(ov["font_size"])
            if "max_width" in ov:
                max_width = int(ov["max_width"])

        font_path = _get_font_path(f.get("font", "GreatVibes"))
        font = _auto_fit_font(font_path, text, fs, max_width)

        _draw_aligned_text(
            draw,
            text,
            x_pos,
            y_pos,
            font,
            f.get("alignment", "center"),
            f.get("color", "#000000"),
        )

    return img


# ── PDF generation (ReportLab) ───────────────────────────────────────────────


def _make_pdf(
    tpl_bytes: bytes,
    size: tuple,
    fields: list[dict],
    row: dict,
    overrides: dict | None = None,
) -> bytes:
    """Generate one PDF certificate using PIL for text rendering."""
    w, h = size

    # Render text onto template using PIL (supports TTF + OTF)
    tpl_img = Image.open(io.BytesIO(tpl_bytes)).convert("RGB")
    rendered = _preview(tpl_img, fields, row, overrides)

    # Write rendered image into a PDF page
    img_buf = io.BytesIO()
    rendered.save(img_buf, format="PNG")
    img_buf.seek(0)

    pdf_buf = io.BytesIO()
    c = pdf_canvas.Canvas(pdf_buf, pagesize=(w, h))
    c.drawImage(ImageReader(img_buf), 0, 0, w, h)
    c.save()
    pdf_buf.seek(0)
    return pdf_buf.getvalue()


def _generate_zip(
    tpl_bytes: bytes,
    size: tuple,
    fields: list[dict],
    df: pd.DataFrame,
    name_col: str,
    dept_col: str,
    all_overrides: dict | None = None,
) -> bytes:
    """Generate all PDF certificates and return ZIP bytes.

    all_overrides: dict mapping row index -> {field_label: {"font_size": int}}
    """
    zbuf = io.BytesIO()
    total = len(df)
    bar = st.progress(0, text="Starting...")

    seen: dict[str, int] = {}

    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, (_, row) in enumerate(df.iterrows()):
            rd = row.to_dict()
            row_ov = all_overrides.get(i) if all_overrides else None
            pdf = _make_pdf(tpl_bytes, size, fields, rd, row_ov)

            # Build filename
            np = _safe(rd.get(name_col, f"cert_{i + 1}"))
            dp = _safe(rd.get(dept_col, ""))
            fname = f"{np}_{dp}.pdf" if dp else f"{np}.pdf"

            # Deduplicate
            if fname in seen:
                seen[fname] += 1
                base, ext = os.path.splitext(fname)
                fname = f"{base}_{seen[fname]}{ext}"
            else:
                seen[fname] = 0

            zf.writestr(fname, pdf)
            bar.progress((i + 1) / total, text=f"Generated {i + 1} / {total}")

    bar.progress(1.0, text=f"Done! {total} certificates generated.")
    zbuf.seek(0)
    return zbuf.getvalue()


# ── Streamlit UI ─────────────────────────────────────────────────────────────


def main():
    st.set_page_config(page_title="Certificate Builder", layout="wide")
    st.title("Certificate Builder")
    st.caption(
        "Generate certificates in bulk from an Excel file and a template image."
    )

    # ── Font check ────────────────────────────────────────────────────────
    missing = _check_all_fonts()
    if missing:
        st.error(
            f"Missing font files in `fonts/` folder: "
            f"{', '.join(FONTS[k][1] for k in missing)}"
        )
        st.info("Place the font .ttf files in the `fonts/` directory and reload.")
        st.stop()

    font_names = list(FONTS.keys())

    # ── Sidebar ───────────────────────────────────────────────────────────
    with st.sidebar:
        st.header("Workflow")
        st.markdown(
            "1. **Upload** template & Excel\n"
            "2. **Map** columns\n"
            "3. **Position** fields & preview\n"
            "4. **Generate** & download ZIP"
        )
        st.divider()
        st.markdown("**Fonts:** GreatVibes (Name), Aloevera (Class)")

    # ── Step 1 — Upload ───────────────────────────────────────────────────
    st.header("Step 1 — Upload Files")
    c1, c2 = st.columns(2)

    # Certificate template: upload or select built-in
    with c1:
        tpl_option = st.radio(
            "Certificate template",
            ["Select template", "Upload template"],
            horizontal=True,
        )
        tpl_bytes = None
        if tpl_option == "Select template":
            builtin_path = os.path.join(SCRIPT_DIR, "sample", "gvn_cert.png")
            if os.path.exists(builtin_path):
                tpl_bytes = open(builtin_path, "rb").read()
                st.image(tpl_bytes, caption="gvn_cert.png", width=300)
            else:
                st.error("gvn_cert.png not found in sample/ folder.")
        else:
            tpl_file = st.file_uploader(
                "Upload template (PNG / JPG)", type=["png", "jpg", "jpeg"]
            )
            if tpl_file:
                tpl_bytes = tpl_file.read()

    with c2:
        xl_file = st.file_uploader("Student data (.xlsx)", type=["xlsx"])

    if not tpl_bytes or not xl_file:
        st.info("Select/upload a template and upload Excel to continue.")
        st.stop()

    tpl_img = Image.open(io.BytesIO(tpl_bytes)).convert("RGB")
    W, H = tpl_img.size

    df, err = load_excel(xl_file)
    if err:
        st.error(f"Excel error: {err}")
        st.stop()

    st.success(
        f"Template **{W} x {H}** px  —  "
        f"Excel **{len(df)} rows**, columns: {', '.join(df.columns)}"
    )
    with st.expander("Preview Excel data"):
        st.dataframe(df.head(10), use_container_width=True)

    cols = list(df.columns)

    # ── Step 2 — Position & Preview ───────────────────────────────────────
    st.header("Step 2 — Position Fields & Preview")

    # Golden line Y — single slider to align both Name and Dept
    golden_y = st.slider(
        "Golden line Y position (where Name & Dept are placed)",
        0, H, int(H * 0.68), key="golden_y_v3",
    )

    max_fs = max(500, H // 5)

    # --- Field 1: Name ---
    st.subheader("Name field")
    nc1, nc2 = st.columns(2)
    with nc1:
        name_column = st.selectbox(
            "Excel column for Name", cols,
            index=cols.index(_guess(["name", "student"], cols)),
            key="name_col_v3",
        )
        name_fs = st.slider("Name font size", 10, max_fs, 400, key="name_fs_v3")
    with nc2:
        name_font = st.selectbox("Name font", font_names, index=0, key="name_font_v3")
        name_color = st.color_picker("Name color", "#000000", key="name_clr_v3")
    name_mw = st.slider(
        "Name max width (auto-shrinks long names)",
        100, W, int(W * 0.40), key="name_mw_v3",
    )
    with st.expander("Advanced name positioning"):
        name_x = st.slider("Name X", 0, W, int(W * 0.30), key="name_x_v3")
        name_y_offset = st.slider("Name Y offset from golden line", -500, 500, 0, key="name_yoff_v3")
        name_align = st.selectbox("Name alignment", ["center", "left", "right"], key="name_al_v3")

    fields: list[dict] = []
    fields.append(dict(
        label="Name", column=name_column,
        x=name_x, y=golden_y + name_y_offset,
        font_size=name_fs, color=name_color,
        alignment=name_align, font=name_font, max_width=name_mw,
    ))

    # --- Field 2: Department ---
    st.subheader("Department / Class field")
    dc1, dc2 = st.columns(2)
    with dc1:
        dept_column = st.selectbox(
            "Excel column for Dept/Class", cols,
            index=cols.index(_guess(["department", "dept", "class", "branch", "course"], cols)),
            key="dept_col_v3",
        )
        dept_fs = st.slider("Dept font size", 10, max_fs, 235, key="dept_fs_v3")
    with dc2:
        dept_font = st.selectbox(
            "Dept font", font_names,
            index=font_names.index("Aloevera-Light"),
            key="dept_font_v3",
        )
        dept_color = st.color_picker("Dept color", "#000000", key="dept_clr_v3")
    dept_mw = st.slider(
        "Dept max width", 100, W, int(W * 0.20), key="dept_mw_v3",
    )
    with st.expander("Advanced dept positioning"):
        dept_x = st.slider("Dept X", 0, W, int(W * 0.45), key="dept_x_v3")
        dept_y_offset = st.slider("Dept Y offset from golden line", -500, 500, 0, key="dept_yoff_v3")
        dept_align = st.selectbox("Dept alignment", ["center", "left", "right"], key="dept_al_v3")

    fields.append(dict(
        label="Department", column=dept_column,
        x=dept_x, y=golden_y + dept_y_offset,
        font_size=dept_fs, color=dept_color,
        alignment=dept_align, font=dept_font, max_width=dept_mw,
    ))

    name_col = name_column
    dept_col = dept_column

    if name_col == dept_col:
        st.warning("Name and Department are mapped to the same column.")

    # --- Extra fields (optional) ---
    n_extra = st.number_input("Extra text fields", 0, 8, 0, key="n_extra_v3")
    if n_extra > 0:
        extra_tabs = st.tabs([f"Extra {i + 1}" for i in range(n_extra)])
        for i, tab in enumerate(extra_tabs):
            with tab:
                ea, eb = st.columns(2)
                with ea:
                    elbl = st.text_input("Label", f"Field {i + 3}", key=f"elbl_v3_{i}")
                    ecol = st.selectbox("Column", cols, key=f"ecol_v3_{i}")
                with eb:
                    efont = st.selectbox("Font", font_names, key=f"efont_v3_{i}")
                    ealign = st.selectbox("Alignment", ["center", "left", "right"], key=f"eal_v3_{i}")
                    ecolor = st.color_picker("Color", "#000000", key=f"eclr_v3_{i}")
                ecx, ecy, ecfs = st.columns(3)
                with ecx:
                    ex = st.slider("X", 0, W, W // 2, key=f"ex_v3_{i}")
                with ecy:
                    ey = st.slider("Y", 0, H, int(H * 0.5), key=f"ey_v3_{i}")
                with ecfs:
                    efs = st.slider("Font size", 10, max_fs, 40, key=f"efs_v3_{i}")
                emw = st.slider("Max width", 100, W, W, key=f"emw_v3_{i}")
                fields.append(dict(
                    label=elbl, column=ecol, x=ex, y=ey,
                    font_size=efs, color=ecolor, alignment=ealign,
                    font=efont, max_width=emw,
                ))

    # Live preview
    st.subheader("Live Preview")
    prev_idx = st.slider("Preview row", 0, len(df) - 1, 0)
    row_data = df.iloc[prev_idx].to_dict()

    # Get per-row overrides from session state
    if "row_overrides" not in st.session_state:
        st.session_state.row_overrides = {}
    all_overrides = st.session_state.row_overrides

    current_ov = all_overrides.get(prev_idx)
    preview_img = _preview(tpl_img, fields, row_data, current_ov)
    st.image(preview_img, use_container_width=True)

    with st.expander("Selected row data"):
        st.json({k: str(v) for k, v in row_data.items()})

    # ── Step 4 — Per-Student Adjustments ──────────────────────────────────
    st.header("Step 4 — Per-Student Adjustments")
    st.caption(
        "Edit **X, Y, Font Size, Max Width** per student for Name and Department. "
        "Values start with the global defaults from Step 3."
    )

    name_field = next((f for f in fields if f["label"] == "Name"), None)
    dept_field = next((f for f in fields if f["label"] == "Department"), None)

    if not name_field:
        st.warning("No field labelled **Name** found — add one in Step 3.")
    else:
        n_def = {
            "x": int(name_field["x"]),
            "y": int(name_field["y"]),
            "fs": int(name_field["font_size"]),
            "mw": int(name_field.get("max_width", W)),
        }
        d_def = None
        if dept_field:
            d_def = {
                "x": int(dept_field["x"]),
                "y": int(dept_field["y"]),
                "fs": int(dept_field["font_size"]),
                "mw": int(dept_field.get("max_width", W)),
            }

        # --- Name table ---
        st.subheader("Name adjustments")
        name_edit_data = []
        for idx, (_, row) in enumerate(df.iterrows()):
            name_val = str(row.get(name_col, "")).strip()
            ex = all_overrides.get(idx, {}).get("Name", {})
            name_edit_data.append({
                "Row": idx + 1,
                "Name": name_val,
                "X": int(ex.get("x", n_def["x"])),
                "Y": int(ex.get("y", n_def["y"])),
                "Font Size": int(ex.get("font_size", n_def["fs"])),
                "Max Width": int(ex.get("max_width", n_def["mw"])),
            })

        name_edited = st.data_editor(
            pd.DataFrame(name_edit_data),
            column_config={
                "Row": st.column_config.NumberColumn(disabled=True),
                "Name": st.column_config.TextColumn(disabled=True),
                "X": st.column_config.NumberColumn(min_value=0, max_value=W, step=10),
                "Y": st.column_config.NumberColumn(min_value=0, max_value=H, step=10),
                "Font Size": st.column_config.NumberColumn(min_value=10, max_value=max(500, H // 5), step=5),
                "Max Width": st.column_config.NumberColumn(min_value=100, max_value=W, step=10),
            },
            use_container_width=True,
            hide_index=True,
            key="name_editor",
        )

        # --- Department table ---
        if d_def:
            st.subheader("Department adjustments")
            dept_edit_data = []
            for idx, (_, row) in enumerate(df.iterrows()):
                dept_val = str(row.get(dept_col, "")).strip()
                ex = all_overrides.get(idx, {}).get("Department", {})
                dept_edit_data.append({
                    "Row": idx + 1,
                    "Department": dept_val,
                    "X": int(ex.get("x", d_def["x"])),
                    "Y": int(ex.get("y", d_def["y"])),
                    "Font Size": int(ex.get("font_size", d_def["fs"])),
                    "Max Width": int(ex.get("max_width", d_def["mw"])),
                })

            dept_edited = st.data_editor(
                pd.DataFrame(dept_edit_data),
                column_config={
                    "Row": st.column_config.NumberColumn(disabled=True),
                    "Department": st.column_config.TextColumn(disabled=True),
                    "X": st.column_config.NumberColumn(min_value=0, max_value=W, step=10),
                    "Y": st.column_config.NumberColumn(min_value=0, max_value=H, step=10),
                    "Font Size": st.column_config.NumberColumn(min_value=10, max_value=max(500, H // 5), step=5),
                    "Max Width": st.column_config.NumberColumn(min_value=100, max_value=W, step=10),
                },
                use_container_width=True,
                hide_index=True,
                key="dept_editor",
            )

        # Save all overrides back to session state
        new_overrides = {}
        for _, erow in name_edited.iterrows():
            idx = int(erow["Row"]) - 1
            ov = {}
            if int(erow["X"]) != n_def["x"]:
                ov["x"] = int(erow["X"])
            if int(erow["Y"]) != n_def["y"]:
                ov["y"] = int(erow["Y"])
            if int(erow["Font Size"]) != n_def["fs"]:
                ov["font_size"] = int(erow["Font Size"])
            if int(erow["Max Width"]) != n_def["mw"]:
                ov["max_width"] = int(erow["Max Width"])
            if ov:
                new_overrides.setdefault(idx, {})["Name"] = ov

        if d_def:
            for _, erow in dept_edited.iterrows():
                idx = int(erow["Row"]) - 1
                ov = {}
                if int(erow["X"]) != d_def["x"]:
                    ov["x"] = int(erow["X"])
                if int(erow["Y"]) != d_def["y"]:
                    ov["y"] = int(erow["Y"])
                if int(erow["Font Size"]) != d_def["fs"]:
                    ov["font_size"] = int(erow["Font Size"])
                if int(erow["Max Width"]) != d_def["mw"]:
                    ov["max_width"] = int(erow["Max Width"])
                if ov:
                    new_overrides.setdefault(idx, {})["Department"] = ov

        st.session_state.row_overrides = new_overrides

        if new_overrides:
            st.info(f"{len(new_overrides)} student(s) have custom overrides.")

    # ── Step 5 — Generate & Download ──────────────────────────────────────
    st.header("Step 5 — Generate & Download")
    st.write(f"Ready to generate **{len(df)}** PDF certificates.")

    if st.button("Generate All Certificates", type="primary"):
        zip_data = _generate_zip(
            tpl_bytes, (W, H), fields, df, name_col, dept_col,
            all_overrides=st.session_state.row_overrides,
        )
        st.download_button(
            label="Download certificates.zip",
            data=zip_data,
            file_name="certificates.zip",
            mime="application/zip",
        )


if __name__ == "__main__":
    main()
