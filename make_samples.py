"""Rebuild the sample files in samples/."""
from docx import Document

import engine

types = engine.load_config()
samples = engine.ROOT / "samples"
samples.mkdir(exist_ok=True)

tor = Document()
tor.add_paragraph("Sample terms of reference (invented).").runs[0].italic = True
tor.add_paragraph("The post holder supports project delivery, including:")
for duty in ("Preparing work plans and reports", "Coordinating with partners",
             "Maintaining project records"):
    tor.add_paragraph(duty, style="List Bullet")
tor.save(samples / "sample_tor.docx")


def row(key, **changes):
    record = {f["name"]: f["sample"] for f in types[key]["fields"]}
    for f in types[key]["fields"]:
        if f.get("when") and not record[f["when"]]:
            record[f["name"]] = None
    record.update(changes, tor_file="sample_tor.docx")
    return {k: ("Yes" if v is True else "No" if v is False else v) for k, v in record.items()}


rows = {
    "local": [row("local"),
              # Deliberately bad row: end date is before the start date.
              row("local", employee_name="Robin Error", end_date=types["local"]["fields"][9]["sample"].replace(year=2026))],
    "expat": [row("expat", employee_name="Taylor Fictional", position_title="Technical Advisor",
                  daily_rate=400)],
}
(samples / "sample_batch.xlsx").write_bytes(engine.excel_template(types, rows))
