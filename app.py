from __future__ import annotations

import json
import sqlite3
from io import BytesIO
from datetime import date, timedelta
from pathlib import Path
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException
import pandas as pd
import streamlit as st


DB_PATH = Path(__file__).with_name("production.db")

PRINT_MATERIAL_LIST = st.components.v2.component(
    "production_material_print",
    html='<button class="print-button" type="button">자재 리스트 출력</button>',
    css="""
        .print-button {
            background: var(--st-primary-color);
            border: 0;
            border-radius: 0.5rem;
            color: white;
            cursor: pointer;
            font: inherit;
            padding: 0.5rem 1rem;
        }
        .print-button:focus-visible {
            outline: 2px solid var(--st-text-color);
            outline-offset: 2px;
        }
    """,
    js="""
export default function (component) {
  const { data, parentElement, setTriggerValue } = component
  const button = parentElement.querySelector(".print-button")
  if (!button) return

  button.onclick = () => {
    const printWindow = window.open("", "_blank")
    if (!printWindow) {
      setTriggerValue("popup_blocked", true)
      return
    }

    const printDocument = printWindow.document
    printDocument.title = data.title
    printDocument.documentElement.lang = "ko"

    const style = printDocument.createElement("style")
    style.textContent = `
      body { color: #111; font: 14px Arial, sans-serif; margin: 24px; }
      h1 { font-size: 22px; margin: 0 0 16px; }
      .return-button { margin: 0 0 20px; padding: 8px 12px; }
      dl { display: grid; grid-template-columns: max-content 1fr; gap: 6px 16px; margin: 0 0 20px; }
      dt { font-weight: 700; }
      dd { margin: 0; }
      table { border-collapse: collapse; width: 100%; }
      th, td { border: 1px solid #777; padding: 8px; text-align: left; }
      th { background: #eee; }
      @media print { .return-button { display: none; } }
      @media print { body { margin: 12mm; } }
    `

    const title = printDocument.createElement("title")
    title.textContent = data.title
    const heading = printDocument.createElement("h1")
    heading.textContent = data.title
    const returnButton = printDocument.createElement("button")
    returnButton.className = "return-button"
    returnButton.type = "button"
    returnButton.textContent = "생산관리로 돌아가기"
    const returnToApp = () => {
      if (printWindow.opener && !printWindow.opener.closed) {
        printWindow.opener.focus()
      }
      printWindow.close()
    }
    returnButton.onclick = returnToApp
    printWindow.addEventListener("afterprint", returnToApp, { once: true })

    const details = printDocument.createElement("dl")
    for (const [label, value] of data.details) {
      const term = printDocument.createElement("dt")
      term.textContent = label
      const description = printDocument.createElement("dd")
      description.textContent = value
      details.append(term, description)
    }

    const table = printDocument.createElement("table")
    const head = printDocument.createElement("thead")
    const headerRow = printDocument.createElement("tr")
    for (const label of data.columns) {
      const cell = printDocument.createElement("th")
      cell.scope = "col"
      cell.textContent = label
      headerRow.appendChild(cell)
    }
    head.appendChild(headerRow)
    const body = printDocument.createElement("tbody")
    for (const row of data.rows) {
      const tableRow = printDocument.createElement("tr")
      for (const value of row) {
        const cell = printDocument.createElement("td")
        cell.textContent = value
        tableRow.appendChild(cell)
      }
      body.appendChild(tableRow)
    }
    table.append(head, body)

    printDocument.head.replaceChildren(title, style)
    printDocument.body.replaceChildren(heading, returnButton, details, table)
    printWindow.setTimeout(() => {
      printWindow.focus()
      printWindow.print()
    }, 250)
  }

  return () => {
    button.onclick = null
  }
}
    """,
)


def parse_work_note(note: str) -> list[dict[str, str]]:
    try:
        parsed = json.loads(note)
    except json.JSONDecodeError:
        return [{"시간대": "", "작업내용": note}]
    if isinstance(parsed, list):
        return [
            {"시간대": str(row.get("시간대", "")), "작업내용": str(row.get("작업내용", ""))}
            for row in parsed
            if isinstance(row, dict)
        ]
    if isinstance(parsed, dict):
        return [
            {"시간대": "" if slot == "기존 기록" else slot, "작업내용": content}
            for slot, content in parsed.items()
            if isinstance(slot, str) and isinstance(content, str)
        ]
    return [{"시간대": "", "작업내용": note}]


def format_work_note(note: str) -> str:
    return "\n\n".join(
        f"{row['시간대']}\n{row['작업내용']}".strip()
        for row in parse_work_note(note)
        if row["시간대"].strip() or row["작업내용"].strip()
    )


def work_note_entries_frame(note: str | None = None) -> pd.DataFrame:
    entries = parse_work_note(note) if note is not None else []
    if not entries:
        entries = [{"시간대": "", "작업내용": ""}]
    return pd.DataFrame(entries, columns=["시간대", "작업내용"]).astype("string")


def collect_work_note_entries(frame: pd.DataFrame) -> list[dict[str, str]]:
    entries = []
    for time_slot, content in frame.itertuples(index=False, name=None):
        time_value = "" if pd.isna(time_slot) else str(time_slot).strip()
        content_value = "" if pd.isna(content) else str(content).strip()
        if time_value or content_value:
            entries.append({"시간대": time_value, "작업내용": content_value})
    return entries


def get_connection() -> sqlite3.Connection:
    return sqlite3.connect(DB_PATH)


def normalize_bom_import(frame: pd.DataFrame) -> pd.DataFrame:
    aliases = {
        "drawing": {"drawing", "도면번호", "도면"},
        "product": {
            "product",
            "품목",
            "품목assy",
            "assy",
            "assembly",
            "조립assy",
        },
        "material_code": {"materialcode", "자재코드"},
        "material_name": {"materialname", "자재명"},
        "unit": {"unit", "단위"},
        "qty_per_unit": {
            "qtyperunit",
            "품목당수량",
            "필요수량",
            "수량",
        },
    }

    column_map: dict[str, str] = {}
    for column in frame.columns:
        normalized = "".join(
            character
            for character in str(column).strip().casefold()
            if character.isalnum()
        )
        for field, names in aliases.items():
            if normalized in names:
                if field in column_map:
                    raise ValueError(f"{field}에 해당하는 열이 중복되었습니다.")
                column_map[field] = column
                break

    required_fields = {
        "drawing",
        "product",
        "material_code",
        "material_name",
        "qty_per_unit",
    }
    missing_fields = required_fields - column_map.keys()
    if missing_fields:
        labels = {
            "drawing": "도면번호",
            "product": "품목(Ass'y)",
            "material_code": "자재코드",
            "material_name": "자재명",
            "qty_per_unit": "품목당수량",
        }
        missing_labels = ", ".join(labels[field] for field in sorted(missing_fields))
        raise ValueError(f"BOM 시트에 필요한 열이 없습니다: {missing_labels}")

    normalized_frame = pd.DataFrame()
    for field in required_fields:
        normalized_frame[field] = frame[column_map[field]].astype("string").str.strip()
    normalized_frame["unit"] = (
        frame[column_map["unit"]].astype("string").str.strip()
        if "unit" in column_map
        else "EA"
    )
    normalized_frame["unit"] = normalized_frame["unit"].fillna("").replace("", "EA")
    normalized_frame["qty_per_unit"] = pd.to_numeric(
        frame[column_map["qty_per_unit"]], errors="coerce"
    )

    text_fields = ["drawing", "product", "material_code", "material_name"]
    invalid_text = normalized_frame[text_fields].isna() | normalized_frame[
        text_fields
    ].eq("")
    if invalid_text.any(axis=None):
        raise ValueError("도면번호, 품목, 자재코드, 자재명은 비워둘 수 없습니다.")
    if normalized_frame["qty_per_unit"].isna().any() or (
        normalized_frame["qty_per_unit"] <= 0
    ).any():
        raise ValueError("품목당수량은 0보다 큰 숫자여야 합니다.")

    duplicate_rows = normalized_frame.duplicated(
        subset=["drawing", "material_code"], keep=False
    )
    if duplicate_rows.any():
        duplicates = normalized_frame.loc[
            duplicate_rows, ["drawing", "material_code"]
        ].drop_duplicates()
        duplicate_labels = ", ".join(
            f"{row.drawing} / {row.material_code}"
            for row in duplicates.itertuples(index=False)
        )
        raise ValueError(f"도면번호와 자재코드가 중복되었습니다: {duplicate_labels}")

    return normalized_frame[
        [
            "product",
            "drawing",
            "material_code",
            "material_name",
            "unit",
            "qty_per_unit",
        ]
    ]


def merge_bom_import(conn: sqlite3.Connection, frame: pd.DataFrame) -> tuple[int, int]:
    added_count = 0
    updated_count = 0
    for row in frame.itertuples(index=False):
        existing_ids = conn.execute(
            "SELECT id FROM bom WHERE drawing = ? AND material_code = ?",
            (row.drawing, row.material_code),
        ).fetchall()
        if len(existing_ids) > 1:
            raise ValueError(
                f"기존 BOM에 중복 항목이 있습니다: {row.drawing} / {row.material_code}"
            )
        if existing_ids:
            conn.execute(
                """
                UPDATE bom
                SET product = ?, material_name = ?, unit = ?, qty_per_unit = ?
                WHERE id = ?
                """,
                (
                    row.product,
                    row.material_name,
                    row.unit,
                    float(row.qty_per_unit),
                    existing_ids[0][0],
                ),
            )
            updated_count += 1
        else:
            conn.execute(
                """
                INSERT INTO bom
                (product, drawing, material_code, material_name, unit, qty_per_unit)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    row.product,
                    row.drawing,
                    row.material_code,
                    row.material_name,
                    row.unit,
                    float(row.qty_per_unit),
                ),
            )
            added_count += 1
    return added_count, updated_count


def read_bom_excel(file_bytes: bytes) -> pd.DataFrame:
    try:
        workbook = pd.ExcelFile(BytesIO(file_bytes), engine="openpyxl")
    except (BadZipFile, InvalidFileException, OSError, ValueError) as error:
        raise ValueError("유효한 Excel(.xlsx) 파일을 선택해 주세요.") from error

    sheet_name = next(
        (name for name in workbook.sheet_names if name.strip().casefold() == "bom"),
        None,
    )
    if sheet_name is None:
        raise ValueError("Excel 파일에 이름이 'BOM'인 시트가 필요합니다.")
    try:
        frame = pd.read_excel(workbook, sheet_name=sheet_name)
    except (OSError, ValueError) as error:
        raise ValueError("BOM 시트의 표 데이터를 읽을 수 없습니다.") from error
    return normalize_bom_import(frame)


def initialize_database() -> None:
    with get_connection() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS work_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_date TEXT NOT NULL,
                work_order TEXT NOT NULL,
                product TEXT NOT NULL,
                drawing TEXT NOT NULL,
                planned_qty INTEGER NOT NULL DEFAULT 0,
                completed_qty INTEGER NOT NULL DEFAULT 0,
                progress_pct REAL NOT NULL DEFAULT 0,
                status TEXT NOT NULL DEFAULT '대기',
                work_location TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS bom (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product TEXT NOT NULL,
                drawing TEXT NOT NULL DEFAULT '',
                material_code TEXT NOT NULL,
                material_name TEXT NOT NULL,
                unit TEXT NOT NULL DEFAULT 'EA',
                qty_per_unit REAL NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS inventory (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                material_code TEXT NOT NULL UNIQUE,
                material_name TEXT NOT NULL,
                location TEXT NOT NULL,
                unit TEXT NOT NULL DEFAULT 'EA',
                remaining_qty REAL NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS material_receipts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                receipt_date TEXT NOT NULL,
                material_code TEXT NOT NULL,
                received_qty REAL NOT NULL CHECK (received_qty > 0)
            );

            CREATE TABLE IF NOT EXISTS work_order_material_sync (
                work_order_id INTEGER PRIMARY KEY,
                synced_assembly_qty REAL NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS material_consumption (
                work_order_id INTEGER NOT NULL,
                material_code TEXT NOT NULL,
                used_qty REAL NOT NULL DEFAULT 0,
                PRIMARY KEY (work_order_id, material_code)
            );

            CREATE TABLE IF NOT EXISTS material_usage_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                usage_date TEXT NOT NULL,
                movement_type TEXT NOT NULL CHECK (movement_type IN ('사용', '반납')),
                material_code TEXT NOT NULL,
                material_name TEXT NOT NULL DEFAULT '',
                quantity REAL NOT NULL CHECK (quantity > 0),
                work_order_id INTEGER NOT NULL,
                work_order TEXT NOT NULL,
                product TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS work_notes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                work_date TEXT NOT NULL,
                work_order_id INTEGER,
                work_order TEXT NOT NULL DEFAULT '',
                product TEXT NOT NULL DEFAULT '',
                author TEXT NOT NULL DEFAULT '',
                note TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
            """
        )

        usage_log_columns = {
            row[1] for row in conn.execute("PRAGMA table_info(material_usage_log)").fetchall()
        }
        if "material_name" not in usage_log_columns:
            conn.execute(
                "ALTER TABLE material_usage_log ADD COLUMN material_name TEXT NOT NULL DEFAULT ''"
            )

        bom_columns = {
            row[1] for row in conn.execute("PRAGMA table_info(bom)").fetchall()
        }
        if "drawing" not in bom_columns:
            conn.execute(
                "ALTER TABLE bom ADD COLUMN drawing TEXT NOT NULL DEFAULT ''"
            )

        work_order_columns = {
            row[1] for row in conn.execute("PRAGMA table_info(work_orders)").fetchall()
        }
        if "progress_pct" not in work_order_columns:
            conn.execute(
                "ALTER TABLE work_orders ADD COLUMN progress_pct REAL NOT NULL DEFAULT 0"
            )
        conn.execute(
            """
            UPDATE work_orders
            SET progress_pct = CASE
                WHEN planned_qty <= 0 THEN 0
                WHEN completed_qty >= planned_qty THEN 100
                ELSE ROUND(MIN(MAX(completed_qty * 100.0 / planned_qty, 0), 100), 1)
            END
            """
        )
        conn.execute(
            """
            UPDATE work_orders
            SET status = CASE
                WHEN progress_pct >= 100 THEN '완료'
                WHEN progress_pct > 0 THEN '작업중'
                ELSE '대기'
            END
            """
        )

        existing = conn.execute("SELECT COUNT(*) FROM work_orders").fetchone()[0]
        if existing == 0:
            today = date.today()
            sample_orders = [
                (today.isoformat(), "WO-2601", "ASSY-A1", "DWG-A1-REV3.pdf", 120, 72, 60, "작업중", "1라인"),
                (today.isoformat(), "WO-2602", "ASSY-B2", "DWG-B2-REV1.pdf", 80, 20, 25, "대기", "2라인"),
                ((today + timedelta(days=1)).isoformat(), "WO-2603", "ASSY-C1", "DWG-C1-REV2.pdf", 60, 0, 0, "대기", "1라인"),
                ((today + timedelta(days=2)).isoformat(), "WO-2604", "ASSY-A1", "DWG-A1-REV3.pdf", 100, 0, 0, "대기", "3라인"),
            ]
            conn.executemany(
                "INSERT INTO work_orders "
                "(schedule_date, work_order, product, drawing, planned_qty, completed_qty, progress_pct, status, work_location) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                sample_orders,
            )

        if conn.execute("SELECT COUNT(*) FROM bom").fetchone()[0] == 0:
            conn.executemany(
                "INSERT INTO bom "
                "(product, drawing, material_code, material_name, unit, qty_per_unit) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                [
                    ("ASSY-A1", "DWG-A1-REV3.pdf", "MAT-001", "알루미늄 브래킷", "EA", 2),
                    ("ASSY-A1", "DWG-A1-REV3.pdf", "MAT-002", "M6 볼트", "EA", 8),
                    ("ASSY-A1", "DWG-A1-REV3.pdf", "MAT-003", "패킹 실링", "EA", 2),
                    ("ASSY-B2", "DWG-B2-REV1.pdf", "MAT-002", "M6 볼트", "EA", 6),
                    ("ASSY-B2", "DWG-B2-REV1.pdf", "MAT-004", "스틸 프레임", "EA", 1),
                    ("ASSY-B2", "DWG-B2-REV1.pdf", "MAT-005", "커넥터 케이블", "EA", 2),
                    ("ASSY-C1", "DWG-C1-REV2.pdf", "MAT-001", "알루미늄 브래킷", "EA", 1),
                    ("ASSY-C1", "DWG-C1-REV2.pdf", "MAT-004", "스틸 프레임", "EA", 2),
                    ("ASSY-C1", "DWG-C1-REV2.pdf", "MAT-006", "고정 너트", "EA", 4),
                ],
            )

        unmapped_bom_rows = conn.execute(
            """
            SELECT id, product, material_code, material_name, unit, qty_per_unit
            FROM bom
            WHERE drawing = ''
            """
        ).fetchall()
        for bom_row in unmapped_bom_rows:
            bom_id, product, material_code, material_name, unit, qty_per_unit = bom_row
            drawings = [
                row[0]
                for row in conn.execute(
                    """
                    SELECT DISTINCT drawing
                    FROM work_orders
                    WHERE product = ? AND drawing <> ''
                    ORDER BY drawing
                    """,
                    (product,),
                ).fetchall()
            ]
            if drawings:
                conn.execute(
                    "UPDATE bom SET drawing = ? WHERE id = ?",
                    (drawings[0], bom_id),
                )
                conn.executemany(
                    """
                    INSERT INTO bom
                    (product, drawing, material_code, material_name, unit, qty_per_unit)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    [
                        (product, drawing, material_code, material_name, unit, qty_per_unit)
                        for drawing in drawings[1:]
                    ],
                )

        if conn.execute("SELECT COUNT(*) FROM inventory").fetchone()[0] == 0:
            conn.executemany(
                "INSERT OR IGNORE INTO inventory "
                "(material_code, material_name, location, unit, remaining_qty) "
                "VALUES (?, ?, ?, ?, ?)",
                [
                    ("MAT-001", "알루미늄 브래킷", "A-01-03", "EA", 180),
                    ("MAT-002", "M6 볼트", "B-02-01", "EA", 850),
                    ("MAT-003", "패킹 실링", "C-01-02", "EA", 290),
                    ("MAT-004", "스틸 프레임", "A-03-01", "EA", 95),
                    ("MAT-005", "커넥터 케이블", "B-01-04", "EA", 220),
                    ("MAT-006", "고정 너트", "B-03-02", "EA", 400),
                ],
            )

        conn.execute(
            """
            INSERT OR IGNORE INTO work_order_material_sync
            (work_order_id, synced_assembly_qty)
            SELECT id, planned_qty * progress_pct / 100.0
            FROM work_orders
            """
        )


@st.cache_data(ttl=60)
def load_work_orders() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query("SELECT * FROM work_orders ORDER BY schedule_date, id", conn)


@st.cache_data(ttl=60)
def load_bom() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query("SELECT * FROM bom ORDER BY drawing, product, material_code", conn)


@st.cache_data(ttl=60)
def load_inventory() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query("SELECT * FROM inventory ORDER BY material_code", conn)


@st.cache_data(ttl=60)
def load_material_receipts() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query(
            "SELECT * FROM material_receipts ORDER BY receipt_date DESC, id DESC",
            conn,
        )


@st.cache_data(ttl=60)
def load_material_usage_log() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query(
            "SELECT * FROM material_usage_log ORDER BY usage_date DESC, id DESC",
            conn,
        )


@st.cache_data(ttl=60)
def load_work_notes() -> pd.DataFrame:
    with get_connection() as conn:
        return pd.read_sql_query(
            "SELECT * FROM work_notes ORDER BY work_date DESC, created_at DESC, id DESC",
            conn,
        )


def clear_data_cache() -> None:
    load_work_orders.clear()
    load_bom.clear()
    load_inventory.clear()
    load_material_receipts.clear()
    load_material_usage_log.clear()
    load_work_notes.clear()


def reconcile_work_order_materials(
    conn: sqlite3.Connection,
    *,
    work_order_id: int,
    work_order: str,
    product: str,
    drawing: str,
    planned_qty: int,
    progress_pct: float,
    usage_date: str,
) -> None:
    sync_row = conn.execute(
        "SELECT synced_assembly_qty FROM work_order_material_sync WHERE work_order_id = ?",
        (work_order_id,),
    ).fetchone()
    if sync_row is None:
        previous_assembly_qty = 0.0
        conn.execute(
            """
            INSERT INTO work_order_material_sync (work_order_id, synced_assembly_qty)
            VALUES (?, 0)
            """,
            (work_order_id,),
        )
    else:
        previous_assembly_qty = float(sync_row[0])

    target_assembly_qty = max(float(planned_qty) * progress_pct / 100, 0)
    assembly_delta = target_assembly_qty - previous_assembly_qty
    bom_rows = conn.execute(
        """
        SELECT material_code, material_name, qty_per_unit
        FROM bom
        WHERE drawing = ?
        """,
        (drawing,),
    ).fetchall()

    for material_code, material_name, qty_per_unit in bom_rows:
        material_delta = float(qty_per_unit) * assembly_delta
        if material_delta > 1e-9:
            cursor = conn.execute(
                """
                UPDATE inventory
                SET remaining_qty = remaining_qty - ?
                WHERE material_code = ? AND remaining_qty >= ?
                """,
                (material_delta, material_code, material_delta),
            )
            if cursor.rowcount != 1:
                available_row = conn.execute(
                    "SELECT remaining_qty FROM inventory WHERE material_code = ?",
                    (material_code,),
                ).fetchone()
                available_qty = float(available_row[0]) if available_row else 0.0
                raise ValueError(
                    f"재고 부족으로 진척률을 저장할 수 없습니다. "
                    f"{material_code}: 필요 {material_delta:.1f}, 보유 {available_qty:.1f}"
                )

            conn.execute(
                """
                INSERT INTO material_consumption (work_order_id, material_code, used_qty)
                VALUES (?, ?, ?)
                ON CONFLICT(work_order_id, material_code)
                DO UPDATE SET used_qty = used_qty + excluded.used_qty
                """,
                (work_order_id, material_code, material_delta),
            )
            conn.execute(
                """
                INSERT INTO material_usage_log
                (usage_date, movement_type, material_code, material_name, quantity,
                 work_order_id, work_order, product)
                VALUES (?, '사용', ?, ?, ?, ?, ?, ?)
                """,
                (
                    usage_date,
                    material_code,
                    material_name,
                    material_delta,
                    work_order_id,
                    work_order,
                    product,
                ),
            )
        elif material_delta < -1e-9:
            consumed_row = conn.execute(
                """
                SELECT used_qty FROM material_consumption
                WHERE work_order_id = ? AND material_code = ?
                """,
                (work_order_id, material_code),
            ).fetchone()
            consumed_qty = float(consumed_row[0]) if consumed_row else 0.0
            return_qty = min(-material_delta, consumed_qty)
            if return_qty > 1e-9:
                conn.execute(
                    """
                    UPDATE inventory
                    SET remaining_qty = remaining_qty + ?
                    WHERE material_code = ?
                    """,
                    (return_qty, material_code),
                )
                remaining_consumed = consumed_qty - return_qty
                if remaining_consumed <= 1e-9:
                    conn.execute(
                        """
                        DELETE FROM material_consumption
                        WHERE work_order_id = ? AND material_code = ?
                        """,
                        (work_order_id, material_code),
                    )
                else:
                    conn.execute(
                        """
                        UPDATE material_consumption
                        SET used_qty = ?
                        WHERE work_order_id = ? AND material_code = ?
                        """,
                        (remaining_consumed, work_order_id, material_code),
                    )
                conn.execute(
                    """
                    INSERT INTO material_usage_log
                    (usage_date, movement_type, material_code, material_name, quantity,
                     work_order_id, work_order, product)
                    VALUES (?, '반납', ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        usage_date,
                        material_code,
                        material_name,
                        return_qty,
                        work_order_id,
                        work_order,
                        product,
                    ),
                )

    conn.execute(
        """
        UPDATE work_order_material_sync
        SET synced_assembly_qty = ?
        WHERE work_order_id = ?
        """,
        (target_assembly_qty, work_order_id),
    )


@st.dialog("당일 생산 일정 추가")
def add_work_order_dialog(schedule_date: date, products: list[str]) -> None:
    with st.form("add_work_order_form"):
        work_order = st.text_input("작업 내용")
        product = st.selectbox("조립 Ass'y", options=products) if products else st.text_input("조립 Ass'y")
        drawing = st.text_input("도면 번호")
        work_location = st.text_input("작업 위치")
        planned_qty = st.number_input(
            "조립 대상 수량 (자재 수량 계산용)",
            min_value=1,
            value=1,
            step=1,
        )
        progress_pct = st.number_input(
            "작업 진척률 (%)",
            min_value=0.0,
            max_value=100.0,
            value=0.0,
            step=1.0,
        )
        submitted = st.form_submit_button(
            "일정 저장",
            type="primary",
            icon=":material/save:",
        )

    if submitted:
        if not work_order.strip() or not product.strip():
            st.error("작업 내용과 조립 Ass'y를 입력해 주세요.")
            return

        completed_qty = round(planned_qty * progress_pct / 100)
        status = "완료" if progress_pct >= 100 else "작업중" if progress_pct > 0 else "대기"
        try:
            with get_connection() as conn:
                cursor = conn.execute(
                    """
                    INSERT INTO work_orders
                    (schedule_date, work_order, product, drawing, planned_qty, completed_qty,
                     progress_pct, status, work_location)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        schedule_date.isoformat(),
                        work_order.strip(),
                        product.strip(),
                        drawing.strip(),
                        int(planned_qty),
                        completed_qty,
                        float(progress_pct),
                        status,
                        work_location.strip(),
                    ),
                )
                reconcile_work_order_materials(
                    conn,
                    work_order_id=int(cursor.lastrowid),
                    work_order=work_order.strip(),
                    product=product.strip(),
                    drawing=drawing.strip(),
                    planned_qty=int(planned_qty),
                    progress_pct=float(progress_pct),
                    usage_date=schedule_date.isoformat(),
                )
        except ValueError as error:
            st.error(str(error))
            return
        clear_data_cache()
        st.rerun()


@st.dialog("생산일지 작성", width="large")
def add_work_note_dialog(default_date: date) -> None:
    with st.form("add_work_note_form"):
        work_date = st.date_input("작업 날짜", value=default_date, key="work_note_date")
        author = st.text_input("작성자", key="work_note_author")
        st.caption("표에 행을 추가해 시간대와 작업 내용을 원하는 대로 나누어 작성하세요.")
        note_frame = st.data_editor(
            work_note_entries_frame(),
            key="new_work_note_entries",
            num_rows="dynamic",
            hide_index=True,
            alt="시간대와 작업내용을 자유롭게 나누어 입력하는 생산일지 표",
            column_config={
                "시간대": st.column_config.TextColumn(
                    "시간대",
                    help="원하는 시작·종료 시간을 직접 입력하세요.",
                ),
                "작업내용": st.column_config.TextColumn("작업내용", width="large"),
            },
        )
        submitted = st.form_submit_button(
            "생산일지 저장",
            type="primary",
            icon=":material/save:",
        )

    if submitted:
        note_entries = collect_work_note_entries(note_frame)
        if not any(entry["작업내용"] for entry in note_entries):
            st.error("작업 내용을 하나 이상 입력해 주세요.")
            return

        with get_connection() as conn:
            conn.execute(
                """
                INSERT INTO work_notes
                (work_date, author, note)
                VALUES (?, ?, ?)
                """,
                (
                    work_date.isoformat(),
                    author.strip(),
                    json.dumps(note_entries, ensure_ascii=False),
                ),
            )
        clear_data_cache()
        st.rerun()


@st.dialog("생산일지 수정", width="large")
def edit_work_note_dialog(
    note_id: int,
    current_date: date,
    current_author: str,
    current_note: str,
) -> None:
    with st.form("edit_work_note_form"):
        work_date = st.date_input(
            "작업 날짜",
            value=current_date,
            key=f"edit_work_note_date_{note_id}",
        )
        author = st.text_input(
            "작성자",
            value=current_author,
            key=f"edit_work_note_author_{note_id}",
        )
        st.caption("표에서 시간과 작업 내용을 수정하고, 필요하면 행을 추가·삭제하세요.")
        note_frame = st.data_editor(
            work_note_entries_frame(current_note),
            key=f"edit_work_note_entries_{note_id}",
            num_rows="dynamic",
            hide_index=True,
            alt="시간대와 작업내용을 수정하는 생산일지 표",
            column_config={
                "시간대": st.column_config.TextColumn(
                    "시간대",
                    help="원하는 시작·종료 시간을 직접 입력하세요.",
                ),
                "작업내용": st.column_config.TextColumn("작업내용", width="large"),
            },
        )
        submitted = st.form_submit_button(
            "수정 내용 저장",
            type="primary",
            icon=":material/save:",
        )

    cancel_col, _ = st.columns([1, 5])
    if cancel_col.button("취소", key=f"cancel_work_note_edit_{note_id}"):
        st.session_state.pop("editing_work_note_id", None)
        st.rerun()

    if submitted:
        note_entries = collect_work_note_entries(note_frame)
        if not any(entry["작업내용"] for entry in note_entries):
            st.error("작업 내용을 하나 이상 입력해 주세요.")
            return
        with get_connection() as conn:
            conn.execute(
                """
                UPDATE work_notes
                SET work_date = ?, author = ?, note = ?
                WHERE id = ?
                """,
                (
                    work_date.isoformat(),
                    author.strip(),
                    json.dumps(note_entries, ensure_ascii=False),
                    note_id,
                ),
            )
        st.session_state.pop("editing_work_note_id", None)
        clear_data_cache()
        st.rerun()


def select_work_note_for_edit(note_ids: list[int]) -> None:
    click = st.session_state.get("edit_work_note_button")
    if click is not None and 0 <= click.row < len(note_ids):
        st.session_state["editing_work_note_id"] = note_ids[click.row]


st.set_page_config(
    page_title="당일 생산관리",
    page_icon=":material/factory:",
    layout="wide",
)

initialize_database()

st.title("생산 스케줄 관리", anchor=False)
st.caption("당일 작업 확인 → 도면 및 자재 확인 → 재고 부족 및 작업 진척률 계산")

work_orders = load_work_orders()
bom = load_bom()
inventory = load_inventory()
material_receipts = load_material_receipts()
material_usage_log = load_material_usage_log()
work_notes = load_work_notes()

work_orders["schedule_date"] = pd.to_datetime(work_orders["schedule_date"]).dt.date

if work_orders.empty:
    st.info("등록된 생산 일정이 없습니다. 일정을 추가해 시작하세요.")
else:
    st.sidebar.caption("등록된 일정의 날짜: " + ", ".join(
        day.isoformat() for day in sorted(work_orders["schedule_date"].unique(), reverse=True)
    ))

selected_date = st.sidebar.date_input("작업 날짜", value=date.today())

daily_orders = work_orders[work_orders["schedule_date"] == selected_date].copy()

planned_total = float(daily_orders["planned_qty"].sum()) if not daily_orders.empty else 0
overall_progress = (
    float(
        (daily_orders["planned_qty"] * daily_orders["progress_pct"]).sum()
        / planned_total
    )
    if planned_total > 0
    else 0
)

if not daily_orders.empty and not bom.empty:
    required_materials = daily_orders[["drawing", "planned_qty"]].merge(
        bom[["drawing", "material_code", "qty_per_unit"]],
        on="drawing",
        how="inner",
    )
    required_materials["required_qty"] = (
        required_materials["planned_qty"] * required_materials["qty_per_unit"]
    )
    required_by_material = (
        required_materials.groupby("material_code", as_index=False)["required_qty"]
        .sum()
    )
else:
    required_by_material = pd.DataFrame(
        {
            "material_code": pd.Series(dtype="string"),
            "required_qty": pd.Series(dtype="float"),
        }
    )

if not required_by_material.empty:
    received_by_material = (
        material_receipts[
            material_receipts["receipt_date"] == selected_date.isoformat()
        ]
        .groupby("material_code", as_index=False)["received_qty"]
        .sum()
    )
    receipt_progress = required_by_material.merge(
        received_by_material,
        on="material_code",
        how="left",
    )
    receipt_progress["received_qty"] = receipt_progress["received_qty"].fillna(0)
    receipt_progress["counted_qty"] = receipt_progress[
        ["required_qty", "received_qty"]
    ].min(axis=1)
    total_required = float(receipt_progress["required_qty"].sum())
    material_receipt_rate = (
        float(receipt_progress["counted_qty"].sum() / total_required * 100)
        if total_required > 0
        else 0
    )
else:
    material_receipt_rate = 0

top_metrics = st.container(horizontal=True)
top_metrics.metric("전체 작업 진척률", f"{overall_progress:.1f}%", border=True)
top_metrics.metric("자재 입고율", f"{material_receipt_rate:.1f}%", border=True)
st.caption("자재 입고율은 선택한 작업일의 실제 입고 등록 수량을 당일 BOM 필요량과 비교합니다.")

if daily_orders.empty:
    if not work_orders.empty:
        st.info("선택한 날짜에 등록된 작업이 없습니다.")
else:
    work_options = {
        f"{row.work_order} · {row.product} · {row.status}": int(row.id)
        for row in daily_orders.itertuples()
    }
    selected_label = st.sidebar.selectbox(
        "조립 작업",
        options=list(work_options),
    )
    selected_id = work_options[selected_label]
    selected = daily_orders[daily_orders["id"] == selected_id].iloc[0]

    progress_pct = float(selected["progress_pct"])
    derived_status = "완료" if progress_pct >= 100 else "작업중" if progress_pct > 0 else "대기"

    drawing_col, status_col = st.columns([2, 1])
    with drawing_col:
        with st.container(border=True):
            st.subheader("작업 내용 및 도면", divider="blue")
            st.markdown(f"**작업 내용:** {selected['work_order']}")
            st.markdown(f"**품목:** {selected['product']}")
            st.markdown(f"**도면 번호:** {selected['drawing']}")
            st.markdown(f"**작업 위치:** {selected['work_location']}")
            st.progress(
                min(max(progress_pct / 100, 0.0), 1.0),
                text=f"작업 진척률 {progress_pct:.1f}%",
            )
    with status_col:
        with st.container(border=True):
            st.subheader("작업 상태", divider="blue")
            st.metric("작업 상태", derived_status)
            st.metric("완료 퍼센트", f"{progress_pct:.1f}%")
            st.metric("미조립 퍼센트", f"{max(100 - progress_pct, 0):.1f}%")

    drawing_bom = bom[bom["drawing"] == selected["drawing"]].copy()
    if drawing_bom.empty:
        st.warning(
            f"도면번호 {selected['drawing']}에 연결된 자재 명세가 없습니다. "
            "자재 명세 탭에서 도면번호와 자재를 연결해 주세요."
        )
    else:
        material_view = drawing_bom.merge(
            inventory,
            on="material_code",
            how="left",
            suffixes=("", "_inventory"),
        )
        planned_qty = float(selected["planned_qty"])
        remaining_ratio = max(100 - progress_pct, 0) / 100
        remaining_assemblies = planned_qty * remaining_ratio

        material_view["파트 수량"] = (
            material_view["qty_per_unit"] * planned_qty
        )
        material_view["미조립 파트 수량"] = (
            material_view["qty_per_unit"] * remaining_assemblies
        )
        material_view["가용 잔여"] = material_view["remaining_qty"].fillna(0)
        material_view["부족 수량"] = (
            material_view["파트 수량"] - material_view["가용 잔여"]
        ).clip(lower=0)
        material_view["상태"] = material_view["부족 수량"].apply(
            lambda value: "충분" if value == 0 else "부족"
        )

        display_materials = pd.DataFrame(
            {
                "자재코드": material_view["material_code"],
                "자재명": material_view["material_name"],
                "필요 수량": material_view["파트 수량"].round(1),
                "자재 위치": material_view["location"].fillna("미등록"),
                "잔여 재고": material_view["가용 잔여"].round(1),
            }
        )

        st.subheader(f"당일 조립 자재 리스트 · Ass'y {selected['product']}", divider="blue")
        st.dataframe(
            display_materials,
            hide_index=True,
            alt=f"Ass'y {selected['product']}에 들어가는 여러 자재코드와 필요 수량",
            column_config={
                "필요 수량": st.column_config.NumberColumn(format="%.1f"),
                "잔여 재고": st.column_config.NumberColumn(format="%.1f"),
            },
        )
        print_result = PRINT_MATERIAL_LIST(
            data={
                "title": f"당일 조립 자재 리스트 · Ass'y {selected['product']}",
                "details": [
                    ["작업일", selected_date.isoformat()],
                    ["작업 내용", str(selected["work_order"])],
                    ["Ass'y", str(selected["product"])],
                    ["도면 번호", str(selected["drawing"])],
                    ["작업 위치", str(selected["work_location"])],
                ],
                "columns": display_materials.columns.tolist(),
                "rows": [
                    [str(value) for value in row]
                    for row in display_materials.itertuples(index=False, name=None)
                ],
            },
            key=f"print_material_list_{selected_id}",
            on_popup_blocked_change=lambda: None,
        )
        if print_result.popup_blocked:
            st.warning(
                "브라우저에서 팝업이 차단되었습니다. 이 사이트의 팝업을 허용한 뒤 다시 출력해 주세요."
            )

        remaining_parts = pd.DataFrame(
            {
                "자재코드": material_view["material_code"],
                "미조립 자재": material_view["material_name"],
                "미조립 수량": material_view["미조립 파트 수량"].round(1),
                "자재 위치": material_view["location"].fillna("미등록"),
            }
        )
        st.subheader(f"작업 후 미조립 부품 · Ass'y {selected['product']}", divider="blue")
        st.dataframe(
            remaining_parts,
            hide_index=True,
            alt=f"{selected['product']} 작업 후 미조립될 자재와 부품 수량",
            column_config={
                "미조립 수량": st.column_config.NumberColumn(format="%.1f"),
            },
        )

        shortage_count = int((material_view["부족 수량"] > 0).sum())
        if shortage_count:
            st.error(
                f"{shortage_count}개 자재가 부족합니다. 부족 수량을 확인한 뒤 작업을 조정하세요.",
                title="자재 부족",
            )
        else:
            st.success(
                "선택한 작업에 필요한 자재가 모두 확보되어 있습니다.",
                title="자재 준비 완료",
            )

    st.subheader("당일 생산 일정", divider="blue")
    schedule_display = daily_orders[
        [
            "work_order",
            "product",
            "drawing",
            "work_location",
            "progress_pct",
        ]
    ].copy()
    schedule_display.columns = [
        "작업 내용",
        "품목",
        "도면",
        "작업 위치",
        "작업 진척률",
    ]
    schedule_display["작업 진척률"] = schedule_display["작업 진척률"].round(1)
    schedule_display["작업 상태"] = schedule_display["작업 진척률"].apply(
        lambda value: "완료" if value >= 100 else "작업중" if value > 0 else "대기"
    )
    st.dataframe(
        schedule_display,
        hide_index=True,
        alt=f"{selected_date} 생산 일정과 각 작업의 진척률",
        column_config={
            "작업 진척률": st.column_config.ProgressColumn(
                "작업 진척률",
                format="%.1f%%",
                min_value=0,
                max_value=100,
            )
        },
    )

products = sorted(bom["product"].dropna().astype(str).unique().tolist())
with st.container(horizontal=True, vertical_alignment="center"):
    add_schedule_clicked = st.button(
        "당일 생산 일정 추가",
        icon=":material/add:",
        type="primary",
    )
    add_work_note_clicked = st.button(
        "생산일지",
        icon=":material/edit_note:",
    )

if add_schedule_clicked:
    add_work_order_dialog(selected_date, products)
if add_work_note_clicked:
    st.session_state.pop("work_note_date", None)
    st.session_state.pop("work_note_author", None)
    st.session_state.pop("new_work_note_entries", None)
    add_work_note_dialog(selected_date)

st.sidebar.divider()
with st.sidebar.expander("데이터 관리", expanded=False):
    st.caption("작업 일정, 자재 명세, 재고를 수정할 수 있습니다.")

tabs = st.tabs(
    ["작업 일정", "자재 명세", "재고 현황", "자재 입고", "자재 검색·이력", "생산일지"]
)

with tabs[0]:
    st.caption(
        "작업 진척률을 수정하고 저장하면 증가한 진척분의 BOM 자재가 자동 차감됩니다. "
        "차감할 재고가 부족하면 저장되지 않습니다."
    )
    editable_orders = st.data_editor(
        work_orders,
        key="work_orders_editor",
        num_rows="dynamic",
        hide_index=True,
        alt="작업 일정 편집 테이블",
        column_config={
            "id": None,
            "schedule_date": st.column_config.DateColumn("작업일", format="YYYY-MM-DD"),
            "work_order": st.column_config.TextColumn("작업 내용"),
            "product": st.column_config.TextColumn("품목"),
            "drawing": st.column_config.TextColumn("도면 번호"),
            "planned_qty": None,
            "completed_qty": None,
            "progress_pct": st.column_config.NumberColumn(
                "작업 상태 (퍼센트)",
                min_value=0,
                max_value=100,
                format="%.1f%%",
            ),
            "status": None,
            "work_location": st.column_config.TextColumn("작업 위치"),
        },
    )
    if st.button("작업 일정 저장", icon=":material/save:", type="primary"):
        try:
            with get_connection() as conn:
                saved_ids: set[int] = set()
                for row in editable_orders.itertuples(index=False):
                    work_order = str(row.work_order).strip()
                    product = str(row.product).strip()
                    if not work_order or work_order.lower() == "nan" or not product or product.lower() == "nan":
                        raise ValueError("작업 내용과 Ass'y를 입력해 주세요.")
                    if pd.isna(row.schedule_date):
                        raise ValueError(f"{work_order}의 작업 날짜를 입력해 주세요.")

                    progress_pct = float(getattr(row, "progress_pct", 0) or 0)
                    progress_pct = min(max(progress_pct, 0), 100)
                    planned_value = getattr(row, "planned_qty", 0)
                    planned_qty = 0 if pd.isna(planned_value) else int(planned_value)
                    if planned_qty < 0:
                        raise ValueError(f"{work_order}의 조립 대상 수량은 0 이상이어야 합니다.")

                    id_value = getattr(row, "id", None)
                    work_order_id = None if id_value is None or pd.isna(id_value) else int(id_value)
                    if work_order_id is None:
                        cursor = conn.execute(
                            """
                            INSERT INTO work_orders
                            (schedule_date, work_order, product, drawing, planned_qty, completed_qty,
                             progress_pct, status, work_location)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                pd.Timestamp(row.schedule_date).date().isoformat(),
                                work_order,
                                product,
                                str(row.drawing),
                                planned_qty,
                                round(planned_qty * progress_pct / 100),
                                progress_pct,
                                "완료" if progress_pct >= 100 else "작업중" if progress_pct > 0 else "대기",
                                str(row.work_location),
                            ),
                        )
                        work_order_id = int(cursor.lastrowid)
                        conn.execute(
                            """
                            INSERT INTO work_order_material_sync
                            (work_order_id, synced_assembly_qty)
                            VALUES (?, 0)
                            """,
                            (work_order_id,),
                        )
                    else:
                        existing_order = conn.execute(
                            "SELECT product, drawing FROM work_orders WHERE id = ?",
                            (work_order_id,),
                        ).fetchone()
                        if existing_order is None:
                            raise ValueError(f"{work_order} 작업 내용을 찾을 수 없습니다.")
                        if existing_order[0] != product or existing_order[1] != str(row.drawing):
                            used_row = conn.execute(
                                """
                                SELECT COALESCE(SUM(used_qty), 0)
                                FROM material_consumption WHERE work_order_id = ?
                                """,
                                (work_order_id,),
                            ).fetchone()
                            if float(used_row[0]) > 1e-9:
                                raise ValueError(
                                    f"{work_order}는 자재 사용 이력이 있어 Ass'y 또는 도면을 변경할 수 없습니다."
                                )

                    reconcile_work_order_materials(
                        conn,
                        work_order_id=work_order_id,
                        work_order=work_order,
                        product=product,
                        drawing=str(row.drawing),
                        planned_qty=planned_qty,
                        progress_pct=progress_pct,
                        usage_date=pd.Timestamp(row.schedule_date).date().isoformat(),
                    )

                    conn.execute(
                        """
                        UPDATE work_orders
                        SET schedule_date = ?, work_order = ?, product = ?, drawing = ?,
                            planned_qty = ?, completed_qty = ?, progress_pct = ?, status = ?,
                            work_location = ?
                        WHERE id = ?
                        """,
                        (
                            pd.Timestamp(row.schedule_date).date().isoformat(),
                            work_order,
                            product,
                            str(row.drawing),
                            planned_qty,
                            round(planned_qty * progress_pct / 100),
                            progress_pct,
                            "완료" if progress_pct >= 100 else "작업중" if progress_pct > 0 else "대기",
                            str(row.work_location),
                            work_order_id,
                        ),
                    )
                    saved_ids.add(work_order_id)

                if saved_ids:
                    placeholders = ",".join("?" for _ in saved_ids)
                    conn.execute(
                        f"DELETE FROM work_orders WHERE id NOT IN ({placeholders})",
                        tuple(saved_ids),
                    )
                else:
                    conn.execute("DELETE FROM work_orders")
        except ValueError as error:
            st.error(str(error), title="작업 일정 저장 실패")
        else:
            clear_data_cache()
            st.success("작업 일정과 자재 사용량이 저장되었습니다.")
            st.rerun()

with tabs[1]:
    with st.container(border=True):
        st.subheader("도면/BOM 데이터 불러오기")
        import_result = st.session_state.pop("bom_import_result", None)
        if import_result:
            st.success(import_result)
        st.caption(
            "Excel(.xlsx) 파일의 'BOM' 시트에 도면번호, 품목(Ass'y), 자재코드, "
            "자재명, 품목당수량 열을 넣어 주세요. 단위 열은 선택사항입니다. "
            "기존 데이터는 유지하고 같은 도면번호·자재코드만 갱신합니다."
        )
        with st.form("bom_import_form"):
            uploaded_bom_file = st.file_uploader(
                "BOM Excel 파일",
                type=["xlsx"],
                key="bom_import_upload",
                max_upload_size=10,
            )
            import_bom_clicked = st.form_submit_button(
                "도면/BOM 불러오기",
                icon=":material/upload_file:",
                type="primary",
            )
        if import_bom_clicked:
            if uploaded_bom_file is None:
                st.error("먼저 BOM Excel 파일을 선택해 주세요.", title="불러오기 실패")
            else:
                try:
                    imported_bom = read_bom_excel(uploaded_bom_file.getvalue())
                    with get_connection() as conn:
                        added_count, updated_count = merge_bom_import(
                            conn, imported_bom
                        )
                except (ValueError, sqlite3.Error) as error:
                    st.error(str(error), title="불러오기 실패")
                else:
                    clear_data_cache()
                    st.session_state.pop("bom_editor", None)
                    st.session_state["bom_import_result"] = (
                        f"도면/BOM 불러오기 완료: 신규 {added_count}개, "
                        f"갱신 {updated_count}개"
                    )
                    st.rerun()

    drawing_options = sorted(
        {
            str(drawing).strip()
            for drawing in bom["drawing"].dropna()
            if str(drawing).strip()
        }
    )
    if drawing_options:
        selected_bom_drawing = st.selectbox(
            "도면번호로 자재 찾기",
            options=drawing_options,
            key="bom_drawing_search",
        )
        drawing_materials = bom.loc[
            bom["drawing"] == selected_bom_drawing,
            [
                "product",
                "drawing",
                "material_code",
                "material_name",
                "unit",
                "qty_per_unit",
            ],
        ].rename(
            columns={
                "product": "품목(Ass'y)",
                "drawing": "도면번호",
                "material_code": "자재코드",
                "material_name": "자재명",
                "unit": "단위",
                "qty_per_unit": "품목당수량",
            }
        )
        st.dataframe(
            drawing_materials,
            hide_index=True,
            alt="선택한 도면에 연결된 자재 목록",
        )
    else:
        st.info("불러온 BOM에서 검색할 도면번호를 찾을 수 없습니다.")

    editable_bom = st.data_editor(
        bom,
        key="bom_editor",
        num_rows="dynamic",
        hide_index=True,
        alt="도면별 자재 명세 편집 테이블",
        column_config={
            "id": None,
            "product": st.column_config.TextColumn("품목"),
            "drawing": st.column_config.TextColumn(
                "도면번호",
                help="일정의 도면번호와 정확히 일치해야 자재가 자동 표시됩니다.",
            ),
            "material_code": st.column_config.TextColumn("자재코드"),
            "material_name": st.column_config.TextColumn("자재명"),
            "unit": st.column_config.TextColumn("단위"),
            "qty_per_unit": st.column_config.NumberColumn("품목당 수량", min_value=0),
        },
    )
    if st.button("자재 명세 저장", icon=":material/save:", type="primary"):
        with get_connection() as conn:
            conn.execute("DELETE FROM bom")
            conn.executemany(
                "INSERT INTO bom "
                "(product, drawing, material_code, material_name, unit, qty_per_unit) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                [
                    (
                        row.product,
                        row.drawing,
                        row.material_code,
                        row.material_name,
                        row.unit,
                        float(row.qty_per_unit or 0),
                    )
                    for row in editable_bom.itertuples(index=False)
                ],
            )
        clear_data_cache()
        st.success("자재 명세가 저장되었습니다.")
        st.rerun()

with tabs[2]:
    editable_inventory = st.data_editor(
        inventory,
        key="inventory_editor",
        num_rows="dynamic",
        hide_index=True,
        alt="자재 재고와 보관 위치 편집 테이블",
        column_config={
            "id": None,
            "material_code": st.column_config.TextColumn("자재코드"),
            "material_name": st.column_config.TextColumn("자재명"),
            "location": st.column_config.TextColumn("보관 위치"),
            "unit": st.column_config.TextColumn("단위"),
            "remaining_qty": st.column_config.NumberColumn("잔여 수량", min_value=0),
        },
    )
    if st.button("재고 현황 저장", icon=":material/save:", type="primary"):
        with get_connection() as conn:
            conn.execute("DELETE FROM inventory")
            conn.executemany(
                "INSERT INTO inventory "
                "(material_code, material_name, location, unit, remaining_qty) "
                "VALUES (?, ?, ?, ?, ?)",
                [
                    (
                        row.material_code,
                        row.material_name,
                        row.location,
                        row.unit,
                        float(row.remaining_qty or 0),
                    )
                    for row in editable_inventory.itertuples(index=False)
                ],
            )
        clear_data_cache()
        st.success("재고 현황이 저장되었습니다.")
        st.rerun()

with tabs[3]:
    st.subheader("자재 입고 등록", divider="blue")
    material_catalog = pd.concat(
        [
            bom[["material_code", "material_name"]],
            inventory[["material_code", "material_name"]],
        ],
        ignore_index=True,
    ).drop_duplicates("material_code")

    if material_catalog.empty:
        st.warning("입고 등록 전에 자재 명세 또는 재고에 자재를 등록해 주세요.")
    else:
        material_options = {
            f"{row.material_code} · {row.material_name}": row.material_code
            for row in material_catalog.itertuples(index=False)
        }
        with st.form("material_receipt_form"):
            receipt_date = st.date_input("입고 날짜", value=selected_date)
            material_label = st.selectbox(
                "입고 자재",
                options=list(material_options),
            )
            received_qty = st.number_input(
                "입고 수량",
                min_value=0.1,
                value=1.0,
                step=1.0,
            )
            receipt_submitted = st.form_submit_button(
                "입고 기록 저장",
                type="primary",
                icon=":material/add:",
            )

        if receipt_submitted:
            with get_connection() as conn:
                conn.execute(
                    """
                    INSERT INTO material_receipts
                    (receipt_date, material_code, received_qty)
                    VALUES (?, ?, ?)
                    """,
                    (
                        receipt_date.isoformat(),
                        material_options[material_label],
                        float(received_qty),
                    ),
                )
            clear_data_cache()
            st.success("자재 입고 기록이 저장되었습니다.")
            st.rerun()

    st.subheader("입고 기록 내역", divider="blue")
    if material_receipts.empty:
        st.info("등록된 자재 입고 기록이 없습니다.")
    else:
        receipt_display = material_receipts.merge(
            material_catalog,
            on="material_code",
            how="left",
        )
        receipt_display = receipt_display[
            ["receipt_date", "material_code", "material_name", "received_qty"]
        ].copy()
        receipt_display["receipt_date"] = pd.to_datetime(
            receipt_display["receipt_date"]
        ).dt.date
        receipt_display.columns = ["입고 날짜", "자재코드", "자재명", "입고 수량"]
        st.dataframe(
            receipt_display,
            hide_index=True,
            alt="자재별 날짜와 실제 입고 수량 기록",
            column_config={
                "입고 날짜": st.column_config.DateColumn("입고 날짜"),
                "입고 수량": st.column_config.NumberColumn(format="%.1f"),
            },
        )

with tabs[4]:
    st.subheader("자재 검색 및 사용 이력", divider="blue")
    st.caption(
        "작업 일정 저장 시 진척률 증가분에 해당하는 BOM 자재가 자동 차감되며, "
        "재고가 부족하면 일정 저장을 막습니다."
    )
    material_search = st.text_input(
        "자재코드 또는 자재명 검색",
        type="search",
        placeholder="예: MAT-001 또는 브래킷",
    ).strip()

    material_catalog = pd.concat(
        [
            bom[["material_code", "material_name"]],
            inventory[["material_code", "material_name"]],
            material_usage_log[["material_code", "material_name"]],
        ],
        ignore_index=True,
    ).drop_duplicates("material_code")
    if material_search:
        catalog_match = material_catalog.apply(
            lambda column: column.astype(str).str.contains(
                material_search,
                case=False,
                regex=False,
            )
        ).any(axis=1)
        material_catalog = material_catalog[catalog_match]

    inventory_display = inventory.merge(
        material_catalog[["material_code"]],
        on="material_code",
        how="inner",
    )
    inventory_display = inventory_display[
        ["material_code", "material_name", "remaining_qty", "location"]
    ].copy()
    inventory_display.columns = ["자재코드", "자재명", "현재 잔여 수량", "자재 위치"]
    st.markdown("**현재 재고**")
    if inventory_display.empty:
        st.info("검색 조건에 맞는 재고 자재가 없습니다.")
    else:
        st.dataframe(
            inventory_display,
            hide_index=True,
            alt="검색한 자재의 현재 재고와 보관 위치",
            column_config={
                "현재 잔여 수량": st.column_config.NumberColumn(format="%.1f"),
            },
        )

    receipt_events = pd.DataFrame(
        {
            "입고일": material_receipts["receipt_date"],
            "사용일": None,
            "구분": "입고",
            "자재코드": material_receipts["material_code"],
            "자재명": material_receipts["material_code"].map(
                material_catalog.set_index("material_code")["material_name"]
            ),
            "수량": material_receipts["received_qty"],
            "Ass'y": "",
            "작업 내용": "",
        }
    )
    usage_events = pd.DataFrame(
        {
            "입고일": None,
            "사용일": material_usage_log["usage_date"],
            "구분": material_usage_log["movement_type"],
            "자재코드": material_usage_log["material_code"],
            "자재명": material_usage_log["material_name"],
            "수량": material_usage_log["quantity"],
            "Ass'y": material_usage_log["product"],
            "작업 내용": material_usage_log["work_order"],
        }
    )
    movement_history = pd.concat(
        [receipt_events, usage_events],
        ignore_index=True,
    )
    if material_search and not movement_history.empty:
        history_match = movement_history[["자재코드", "자재명"]].apply(
            lambda column: column.astype(str).str.contains(
                material_search,
                case=False,
                regex=False,
            )
        ).any(axis=1)
        movement_history = movement_history[history_match]

    movement_history["_정렬일"] = movement_history["사용일"].fillna(
        movement_history["입고일"]
    )
    movement_history = movement_history.sort_values(
        ["_정렬일", "자재코드"],
        ascending=[False, True],
        na_position="last",
    ).drop(columns="_정렬일")
    st.markdown("**입고일·사용 수량·Ass’y 이력**")
    if movement_history.empty:
        st.info("검색 조건에 맞는 입고 또는 사용 이력이 없습니다.")
    else:
        st.dataframe(
            movement_history,
            hide_index=True,
            alt="자재별 입고일과 사용일, 사용 수량, Ass'y 및 작업 내용 이력",
            column_config={
                "수량": st.column_config.NumberColumn(format="%.1f"),
            },
        )

with tabs[5]:
    st.subheader("생산일지", divider="blue")
    st.caption("생산일지 작성 버튼에서 표의 행을 추가해 원하는 시간대로 구분할 수 있습니다.")
    st.caption("기록을 수정하려면 각 행 끝의 연필 아이콘을 누르세요.")
    if work_notes.empty:
        st.info("저장된 작업 내용이 없습니다.")
    else:
        notes_display = work_notes[
            ["id", "work_date", "author", "note", "created_at"]
        ].copy()
        notes_display["note"] = notes_display["note"].map(format_work_note)
        notes_display.columns = [
            "id",
            "작업 날짜",
            "작성자",
            "작업 내용",
            "작성 시각",
        ]
        note_ids = notes_display["id"].astype(int).tolist()
        notes_display["수정"] = ":material/edit:"
        st.dataframe(
            notes_display,
            hide_index=True,
            alt="날짜와 작성자별 생산일지 기록",
            column_config={
                "id": None,
                "작업 내용": st.column_config.TextColumn("작업 내용", width="large"),
                "수정": st.column_config.ButtonColumn(
                    "수정",
                    help="이 생산일지를 수정합니다.",
                    key="edit_work_note_button",
                    on_click=select_work_note_for_edit,
                    args=(note_ids,),
                    type="tertiary",
                ),
            },
        )
        editing_note_id = st.session_state.get("editing_work_note_id")
        if editing_note_id is not None:
            editing_note = work_notes[work_notes["id"] == editing_note_id]
            if editing_note.empty:
                st.session_state.pop("editing_work_note_id", None)
            else:
                note_row = editing_note.iloc[0]
                edit_work_note_dialog(
                    int(note_row["id"]),
                    pd.to_datetime(note_row["work_date"]).date(),
                    str(note_row["author"]),
                    str(note_row["note"]),
                )
