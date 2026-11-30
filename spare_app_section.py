"""
Streamlit UI for the Spare (24L) label. A label is either uploaded artwork
(a PDF / image of the finished label) or Brand, Model and Feature typed in
by hand -- nothing comes from the SKU catalog.
"""

import streamlit as st

from mrp_app_section import render_page_preview
from spare_docx_builder import build_spare_label_docx
from spare_label_builder import (
    build_spare_label_pdf, expand_spare_entries, label_overflows, prepare_artwork,
    ARTWORK_PAD_MM, LABELS_PER_PAGE, TOP_MARGIN_MM, SIDE_MARGIN_MM, VERTICAL_PITCH_MM,
)

MAX_LABELS = 1500


def render_spare_section():
    if "spare_items" not in st.session_state:
        st.session_state.spare_items = []

    st.subheader("1. Add labels")
    tab_upload, tab_manual = st.tabs(["📄 Upload label artwork", "⌨️ Type it in"])

    with tab_upload:
        st.caption("Upload a PDF or image of the finished label. It is trimmed to its "
                   "content and scaled to fit the 24L label. A PDF with several pages "
                   "gives one design per page.")
        if "spare_upload_gen" not in st.session_state:
            st.session_state.spare_upload_gen = 0
        gen = st.session_state.spare_upload_gen
        files = st.file_uploader("Label artwork", type=["pdf", "png", "jpg", "jpeg"],
                                 accept_multiple_files=True, key=f"spare_upload_{gen}")
        designs = []
        for f in files:
            try:
                found = prepare_artwork(f.getvalue(), f.name)
            except Exception as e:
                st.error(f"Couldn't read {f.name}: {e}")
                continue
            if not found:
                st.warning(f"{f.name} looks blank — skipped.")
            designs += [dict(d, file_id=f.file_id) for d in found]

        upload_qty = {}
        for i, d in enumerate(designs):
            c1, c2 = st.columns([3, 2], vertical_alignment="center")
            c1.image(d["image"], caption=d["name"])
            upload_qty[i] = c2.number_input(
                "Number of labels to print", min_value=0, max_value=MAX_LABELS, value=1, step=1,
                key=f"spare_upload_qty_{gen}_{d['file_id']}_{i}")

        if designs and st.button("Add to list", type="primary", use_container_width=True,
                                 key="spare_upload_add"):
            added = 0
            for i, d in enumerate(designs):
                if upload_qty[i] > 0:
                    st.session_state.spare_items.append(
                        {"name": d["name"], "image": d["image"], "image_key": d["image_key"],
                         "qty": int(upload_qty[i])})
                    added += 1
            if added:
                st.session_state.spare_upload_gen += 1   # clears the uploader
                st.session_state.spare_flash = f"Added {added} design(s) to the print list."
                st.rerun()
            else:
                st.error("Set the number of labels to at least 1 for one design.")

    with tab_manual:
        st.caption("Type the details in — nothing is filled in automatically.")
        with st.form("spare_add_form", clear_on_submit=True):
            brand = st.text_input("Brand", placeholder="e.g. SIMGOT")
            model = st.text_input("Model", placeholder="e.g. EW300")
            feature = st.text_area("Feature", placeholder="e.g. Replacement ear tips, size M", height=80)
            qty = st.number_input("Number of labels to print", min_value=1, max_value=MAX_LABELS,
                                  value=1, step=1)
            submitted = st.form_submit_button("Add to list", type="primary", use_container_width=True)

        if submitted:
            missing = [name for name, val in (("Brand", brand), ("Model", model), ("Feature", feature))
                       if not val.strip()]
            if missing:
                st.error(f"Please fill in: {', '.join(missing)}")
            else:
                item = {"brand": brand.strip(), "model": model.strip(),
                        "feature": feature.strip(), "qty": int(qty)}
                if label_overflows(item):
                    st.warning("This text is too long to fit the label — shorten the feature text.")
                st.session_state.spare_items.append(item)
                st.success(f"Added {qty} x {item['brand']} {item['model']}")

    if st.session_state.get("spare_flash"):
        st.success(st.session_state.pop("spare_flash"))

    st.divider()

    st.subheader("2. Print list")
    if not st.session_state.spare_items:
        st.info("No labels added yet.")
        return

    for idx, item in enumerate(st.session_state.spare_items):
        c1, c2, c3, c4 = st.columns([3, 3, 2, 1], vertical_alignment="center")
        if "image" in item:
            c1.write(f"📄 {item['name']}")
            c2.image(item["image"], width=120)
        else:
            c1.write(f"{item['brand']}  ·  {item['model']}")
            c2.write(item["feature"].replace("\n", " "))
        c3.write(f"x{item['qty']}")
        if c4.button("🗑️", key=f"spare_del_{idx}"):
            st.session_state.spare_items.pop(idx)
            st.rerun()

    total_labels = sum(i["qty"] for i in st.session_state.spare_items)
    start_position = int(st.number_input(
        "Start at label position on the first sheet",
        min_value=1, max_value=LABELS_PER_PAGE, value=1, step=1, key="spare_start_pos",
        help="Positions run left→right, top→bottom (1–24). Use this to reuse a partly used sheet.",
    ))
    total_pages = (start_position - 1 + total_labels + LABELS_PER_PAGE - 1) // LABELS_PER_PAGE
    st.markdown(f"**Total labels: {total_labels}**  ·  **Sheets needed: {total_pages}** "
                f"({LABELS_PER_PAGE} labels/sheet)")

    with st.expander("⚙️ Alignment fine-tune (only if labels drift on your printed sheet)"):
        # The keys carry the default values: Streamlit keeps a widget's old value
        # for an open browser session even after the code's default changes, which
        # made an old calibration silently stay in use. A new default = a new key.
        tcol1, tcol2, tcol3 = st.columns(3)
        with tcol1:
            top_margin = st.number_input("Top margin (mm)", value=float(TOP_MARGIN_MM), step=0.5,
                                         format="%.1f", key=f"spare_top_{TOP_MARGIN_MM}")
        with tcol2:
            side_margin = st.number_input("Side margin (mm)", value=float(SIDE_MARGIN_MM), step=0.5,
                                          format="%.1f", key=f"spare_side_{SIDE_MARGIN_MM}")
        with tcol3:
            row_pitch = st.number_input("Row pitch (mm)", value=float(VERTICAL_PITCH_MM), step=0.1,
                                        format="%.1f", key=f"spare_pitch_{VERTICAL_PITCH_MM}")
        changed = [name for name, now, default in (
            ("top margin", top_margin, TOP_MARGIN_MM), ("side margin", side_margin, SIDE_MARGIN_MM),
            ("row pitch", row_pitch, VERTICAL_PITCH_MM)) if abs(now - default) > 1e-9]
        if changed:
            st.warning(f"Not the standard values ({', '.join(changed)}). Standard: top {TOP_MARGIN_MM} "
                       f"/ side {SIDE_MARGIN_MM} / pitch {VERTICAL_PITCH_MM} mm.")
            if st.button("Reset alignment to standard values", key="spare_reset_align"):
                for k in (f"spare_top_{TOP_MARGIN_MM}", f"spare_side_{SIDE_MARGIN_MM}",
                          f"spare_pitch_{VERTICAL_PITCH_MM}"):
                    st.session_state.pop(k, None)
                st.rerun()
        else:
            st.caption(f"Standard values in use: top {TOP_MARGIN_MM} / side {SIDE_MARGIN_MM} / "
                       f"pitch {VERTICAL_PITCH_MM} mm.")
        artwork_pad = st.slider(
            "Space around uploaded artwork (mm)", min_value=1.0, max_value=8.0,
            value=float(ARTWORK_PAD_MM), step=0.5, key=f"spare_art_pad_{ARTWORK_PAD_MM}",
            help="Uploaded artwork is scaled to fit inside the label with this much clear space "
                 "on every side. Raise it to make the artwork smaller and keep it away from the "
                 "die-cut edge.",
        )
        show_outlines = st.checkbox(
            "Test print: draw label outlines", key="spare_outlines",
            help="Print on plain A4 paper, lay it over a label sheet against the light and check "
                 "the outlines match the die-cuts. Turn off for the real label sheet.",
        )

    col_a, col_b = st.columns(2)
    with col_a:
        if st.button("Clear all", use_container_width=True, key="spare_clear"):
            st.session_state.spare_items = []
            st.rerun()
    with col_b:
        generate = st.button("Generate label sheet", type="primary", use_container_width=True,
                             key="spare_generate")

    if generate:
        sheet_args = dict(
            start_position=start_position,
            top_margin_mm=top_margin,
            left_margin_mm=side_margin,
            vertical_pitch_mm=row_pitch,
            show_outlines=show_outlines,
            artwork_pad_mm=artwork_pad,
        )
        entries = expand_spare_entries(st.session_state.spare_items)
        with st.spinner("Building Spare label sheet..."):
            docx_bytes = build_spare_label_docx(entries, **sheet_args)
            # the PDF is only rendered for the on-screen preview -- same 24L geometry
            pdf_bytes = build_spare_label_pdf(entries, **sheet_args).getvalue()
            preview = render_page_preview(pdf_bytes)
        st.success(f"Label sheet ready — {total_labels} labels.")
        dl_word, dl_pdf = st.columns(2)
        dl_word.download_button(
            label="⬇️ Download .docx (Word)",
            data=docx_bytes,
            file_name="spare_labels.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            on_click="ignore",
            use_container_width=True,
        )
        dl_pdf.download_button(
            label="⬇️ Download .pdf (exact positions)",
            data=pdf_bytes,
            file_name="spare_labels.pdf",
            mime="application/pdf",
            on_click="ignore",
            use_container_width=True,
            help="Every label is drawn at a fixed position, so it can't shift between "
                 "viewers or Word versions. Print at 100% / Actual size.",
        )
        st.image(preview, caption="Page 1 preview (A4)", width="stretch")

    st.divider()
    st.caption("24 labels per A4 sheet — 3 across x 8 down. "
               "From Word, keep scaling at 100% / 'No Scaling' (not 'Scale to paper size'); "
               "if Word warns that margins are outside the printable area, choose Ignore/Yes.")
