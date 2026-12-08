"""Streamlit front end. Run with:  streamlit run app.py"""
import streamlit as st

import engine

DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SAMPLES = engine.ROOT / "samples"

st.set_page_config(page_title="Contract Generator", page_icon="📄", layout="centered")
types = engine.load_config()

st.title("Contract Generator")
st.caption("Proof of concept. Use invented data only. Templates are not legally reviewed.")
single, batch = st.tabs(["Single contract", "Batch from Excel"])


def load_sample(key):
    for field in types[key]["fields"]:
        value = field["sample"]
        if field["type"] in ("money", "percent"):
            value = float(value)
        st.session_state[f"{key}_{field['name']}"] = value
    st.session_state[f"{key}_use_sample_tor"] = True


def widget(key, field):
    widget_key, label, kind = f"{key}_{field['name']}", field["label"], field["type"]
    if kind == "yesno":
        return st.toggle(label, key=widget_key)
    if kind == "date":
        return st.date_input(label, value=None, key=widget_key, format="DD/MM/YYYY")
    if kind in ("money", "percent"):
        return st.number_input(label, value=None, min_value=0.0, step=1.0, key=widget_key)
    return st.text_input(label, key=widget_key)


with single:
    key = st.radio("Contract type", list(types), horizontal=True,
                   format_func=lambda k: types[k]["label"])
    spec = types[key]
    st.button("Load sample data", on_click=load_sample, args=(key,))

    record, section = {}, None
    for field in spec["fields"]:
        if field["section"] != section:
            section = field["section"]
            st.subheader(section)
        if field.get("when") and not record.get(field["when"]):
            continue
        record[field["name"]] = widget(key, field)

    st.subheader("Terms of reference")
    use_sample = st.checkbox("Use the sample terms of reference", key=f"{key}_use_sample_tor")
    upload = None
    if not use_sample:
        upload = st.file_uploader("Upload a .docx", type="docx", key=f"{key}_tor")

    if st.button("Generate contract", type="primary"):
        if use_sample:
            tor = (SAMPLES / "sample_tor.docx").read_bytes()
        else:
            tor = upload.getvalue() if upload else None
        clean, errors = engine.validate(spec, record)
        if engine.check_tor(tor):
            errors.append(engine.check_tor(tor))
        if errors:
            st.error("Please fix the following:\n\n" + "\n".join(f"- {e}" for e in errors))
        else:
            # Shown only on this run, so an edited form never offers a stale file.
            st.success("Contract ready.")
            st.download_button("Download contract", engine.generate(spec, clean, tor),
                               file_name=engine.file_name(clean, spec), mime=DOCX,
                               on_click="ignore")

with batch:
    st.markdown("1. Download the input template and add one row per person.\n"
                "2. In `tor_file`, enter the file name of that person's terms of reference.\n"
                "3. Upload the workbook and the terms of reference files, then generate.")
    left, middle, right = st.columns(3)
    left.download_button("Blank input template", engine.excel_template(types),
                         "contract_input_template.xlsx", XLSX, on_click="ignore")
    middle.download_button("Sample workbook", (SAMPLES / "sample_batch.xlsx").read_bytes(),
                           "sample_batch.xlsx", XLSX, on_click="ignore")
    right.download_button("Sample ToR file", (SAMPLES / "sample_tor.docx").read_bytes(),
                          "sample_tor.docx", DOCX, on_click="ignore")

    book = st.file_uploader("Excel workbook", type="xlsx")
    tor_uploads = st.file_uploader("Terms of reference files", type="docx",
                                   accept_multiple_files=True)
    if st.button("Generate batch", type="primary", disabled=book is None):
        try:
            archive, report, count = engine.run_batch(
                types, book.getvalue(), {f.name: f.getvalue() for f in tor_uploads})
        except ValueError as exc:
            st.error(str(exc))
        else:
            failed = len(report) - count
            if not report:
                st.warning("The workbook has no data rows.")
            else:
                st.info(f"{count} generated, {failed} with problems.")
                st.dataframe(report, hide_index=True)
            if archive:
                st.download_button("Download contracts (ZIP)", archive, "contracts.zip",
                                   "application/zip", on_click="ignore")
