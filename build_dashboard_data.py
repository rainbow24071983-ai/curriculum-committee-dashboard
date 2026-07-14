"""Create browser-ready dashboard data from the appointment-order files."""

from __future__ import annotations

import json
import re
from collections import Counter
from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parent.parent
OUT = Path(__file__).resolve().parent / "dashboard-data.js"
PUBLIC_DIR = Path(__file__).resolve().parent / "publish"
PUBLIC_OUT = PUBLIC_DIR / "dashboard-data.js"
THAI_DIGITS = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")


def natural_key(path: Path) -> tuple[int, str]:
    match = re.match(r"\s*(\d+)", path.stem)
    return (int(match.group(1)) if match else 9999, path.name.casefold())


def school_label(filename: str) -> str:
    stem = Path(filename).stem.strip()
    stem = re.sub(r"^\d+\s*\.?\s*", "", stem)
    return stem or Path(filename).stem


def docx_metadata(path: Path) -> tuple[int | None, int | None]:
    document = Document(path)
    heading = "\n".join(paragraph.text for paragraph in document.paragraphs[:50]).translate(THAI_DIGITS)
    match = re.search(r"ที่\s*([0-9]{1,4})\s*/\s*2569", heading[:4000])
    order_number = int(match.group(1)) if match else None
    committee_rows = max((len(table.rows) for table in document.tables), default=0) or None
    return order_number, committee_rows


def main() -> None:
    files = sorted(
        (path for path in ROOT.iterdir() if path.is_file() and path.suffix.lower() in {".doc", ".docx", ".pdf"}),
        key=natural_key,
    )
    entries: list[dict[str, object]] = []
    for path in files:
        extension = path.suffix.lower().lstrip(".")
        order_number: int | None = None
        committee_rows: int | None = None
        if extension == "docx":
            try:
                order_number, committee_rows = docx_metadata(path)
            except Exception:
                pass
        entries.append(
            {
                "file": path.name,
                "school": school_label(path.name),
                "format": extension,
                "orderNo": order_number,
                "committeeRows": committee_rows,
            }
        )

    counts = Counter(entry["format"] for entry in entries)
    readable = [entry for entry in entries if entry["format"] == "docx"]
    with_order = [entry for entry in readable if entry["orderNo"] is not None]
    with_committee = [entry for entry in readable if entry["committeeRows"] is not None]
    committee_total = sum(int(entry["committeeRows"]) for entry in with_committee)
    payload = {
        "title": "คำสั่งแต่งตั้งคณะกรรมการบริหารหลักสูตรสถานศึกษา ปีการศึกษา 2569 สำนักงานเขตพื้นที่การศึกษาประถมศึกษาสกลนคร เขต 2",
        "summary": {
            "files": len(entries),
            "wordFiles": counts["doc"] + counts["docx"],
            "docFiles": counts["doc"],
            "docxFiles": counts["docx"],
            "pdfFiles": counts["pdf"],
            "ordersRead": len(with_order),
            "uniqueOrdersRead": len({entry["orderNo"] for entry in with_order}),
            "committeeTables": len(with_committee),
            "committeeRows": committee_total,
        },
        "reference": {
            "file": "คำสั่งแต่งตั้งคณะกรรมการบริหารหลักสูตร โคกสีไค.pdf",
            "order": "421/2569",
            "school": "โรงเรียนบ้านโคกสีไค",
            "effectiveDate": "11 พฤษภาคม 2569",
            "duties": 9,
            "meetings": "ไม่น้อยกว่าภาคเรียนละ 2 ครั้ง",
        },
        "entries": entries,
    }
    OUT.write_text("window.DASHBOARD_DATA = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")

    # The public package intentionally does not retain local file names or paths.
    # A sequential record ID is used only for optional restricted document links.
    public_entries = [
        {
            "id": f"record-{index:03d}",
            "school": entry["school"],
            "format": entry["format"],
            "orderNo": entry["orderNo"],
            "committeeRows": entry["committeeRows"],
        }
        for index, entry in enumerate(entries, start=1)
    ]
    public_reference = {key: value for key, value in payload["reference"].items() if key != "file"}
    public_payload = {
        "title": payload["title"],
        "summary": payload["summary"],
        "reference": public_reference,
        "entries": public_entries,
    }
    PUBLIC_DIR.mkdir(parents=True, exist_ok=True)
    PUBLIC_OUT.write_text("window.DASHBOARD_DATA = " + json.dumps(public_payload, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    print(f"Created {OUT.name} and publish/{PUBLIC_OUT.name} with {len(entries)} entries.")


if __name__ == "__main__":
    main()
