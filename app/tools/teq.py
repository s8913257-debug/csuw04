import io
import json
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any
from urllib.parse import quote

import openpyxl
from fastapi import APIRouter, Depends, File, Form, Request, UploadFile
from fastapi.responses import Response

from app.core.auth import require_user
from app.core.file_utils import export_to_csv_bytes, parse_tabular_file
from app.core.history import save_history
from app.tools import ToolEntry

TOOL_ID = "teq"
TOOL_NAME = "戴奧辛 TEQ 計算機"
TOOL_CATEGORY = "上課工具"
TOOL_DESC = "計算戴奧辛同源物在 ND=0、1/2 DL、DL 三種模式下的總毒性當量（TEQ）、貢獻佔比與 13C 回收率檢核。"

REQUIRED_COLUMNS = ["Sample", "Congener", "Conc (pg/g)", "DL (pg/g)"]
OPTIONAL_RECOVERY_COL = "13C Recovery (%)"

WHO_2005_TEF_LIST: list[tuple[str, str]] = [
    ("2,3,7,8-TeCDD", "1"),
    ("1,2,3,7,8-PeCDD", "1"),
    ("1,2,3,4,7,8-HxCDD", "0.1"),
    ("1,2,3,6,7,8-HxCDD", "0.1"),
    ("1,2,3,7,8,9-HxCDD", "0.1"),
    ("1,2,3,4,6,7,8-HpCDD", "0.01"),
    ("OCDD", "0.0003"),
    ("2,3,7,8-TeCDF", "0.1"),
    ("1,2,3,7,8-PeCDF", "0.03"),
    ("2,3,4,7,8-PeCDF", "0.3"),
    ("1,2,3,4,7,8-HxCDF", "0.1"),
    ("1,2,3,6,7,8-HxCDF", "0.1"),
    ("2,3,4,6,7,8-HxCDF", "0.1"),
    ("1,2,3,7,8,9-HxCDF", "0.1"),
    ("1,2,3,4,6,7,8-HpCDF", "0.01"),
    ("1,2,3,4,7,8,9-HpCDF", "0.01"),
    ("OCDF", "0.0003"),
]

SUMMARY_COLUMNS = [
    "Sample",
    "有效項數 / 總項數",
    "ND 項數",
    "Total TEQ (ND=0)",
    "Total TEQ (ND=1/2 DL)",
    "Total TEQ (ND=DL)",
    "單位",
    "回收率異常數",
    "品管狀態",
]

DETAIL_COLUMNS = [
    "Sample",
    "Congener",
    "Conc (pg/g)",
    "DL (pg/g)",
    "TEF",
    "TEQ (ND=0)",
    "佔比 % (ND=0)",
    "TEQ (ND=1/2 DL)",
    "佔比 % (ND=1/2 DL)",
    "TEQ (ND=DL)",
    "佔比 % (ND=DL)",
    "13C Recovery (%)",
    "狀態／備註",
]

Q4 = Decimal("0.0001")
Q2 = Decimal("0.01")

router = APIRouter(prefix=f"/tools/{TOOL_ID}", tags=[TOOL_ID])


def _parse_decimal(text: str) -> Decimal | None:
    if not text:
        return None
    try:
        val = Decimal(text.strip())
    except InvalidOperation:
        return None
    if not val.is_finite():
        return None
    return val


def _fmt_teq(val: Decimal | None) -> str:
    if val is None:
        return ""
    return f"{val.quantize(Q4, rounding=ROUND_HALF_UP):.4f}"


def _fmt_pct(val: Decimal | None, total: Decimal) -> str:
    if val is None:
        return ""
    if total == 0:
        return "0.00%"
    pct = (val / total) * Decimal("100")
    return f"{pct.quantize(Q2, rounding=ROUND_HALF_UP):.2f}%"


def _build_default_tef_map() -> tuple[dict[str, Decimal], list[dict[str, str]]]:
    tef_map = {name: Decimal(val) for name, val in WHO_2005_TEF_LIST}
    display = [{"Congener": name, "TEF": val} for name, val in WHO_2005_TEF_LIST]
    return tef_map, display


async def _load_tef_map(
    tef_file: UploadFile | None,
) -> tuple[dict[str, Decimal], list[dict[str, str]], str]:
    if not tef_file or not tef_file.filename:
        tef_map, display = _build_default_tef_map()
        return tef_map, display, "內建 WHO 2005 TEF"

    _, rows, tef_filename = await parse_tabular_file(
        tef_file,
        required_columns=["Congener", "TEF"],
    )
    if not rows:
        raise ValueError(f"自訂 TEF 檔案「{tef_filename}」沒有任何資料列。")

    tef_map: dict[str, Decimal] = {}
    display: list[dict[str, str]] = []
    for row in rows:
        congener = row.get("Congener", "").strip()
        tef_str = row.get("TEF", "").strip()
        if not congener:
            raise ValueError(f"自訂 TEF 檔案「{tef_filename}」出現空白的 Congener 名稱。")
        tef_val = _parse_decimal(tef_str)
        if tef_val is None or tef_val < 0:
            raise ValueError(
                f"自訂 TEF 檔案中「{congener}」的 TEF 數值格式錯誤：{tef_str or '空白'}"
            )
        tef_map[congener] = tef_val
        display.append({"Congener": congener, "TEF": tef_str})

    return tef_map, display, f"自訂檔案（{tef_filename}）"


def _compute_teq_tables(
    rows: list[dict[str, str]],
    has_recovery_col: bool,
    tef_map: dict[str, Decimal],
    rec_min: Decimal,
    rec_max: Decimal,
) -> tuple[list[dict[str, str]], list[dict[str, str]], list[str]]:
    """
    計算樣品彙總表與同源物明細表。
    使用精確 Decimal 加總後再四捨五入，確保合計與佔比計算準確。
    """
    sample_order: list[str] = []
    sample_buckets: dict[str, list[dict[str, Any]]] = {}

    for row in rows:
        sample = row.get("Sample", "").strip() or "（未填 Sample）"
        congener = row.get("Congener", "").strip()
        conc_str = row.get("Conc (pg/g)", "").strip()
        dl_str = row.get("DL (pg/g)", "").strip()
        rec_str = row.get(OPTIONAL_RECOVERY_COL, "").strip() if has_recovery_col else ""

        if sample not in sample_buckets:
            sample_order.append(sample)
            sample_buckets[sample] = []

        notes: list[str] = []
        tef_val = tef_map.get(congener)
        if tef_val is None:
            notes.append("查無對應 TEF")

        is_nd = conc_str.lower() == "nd"
        conc_val: Decimal | None = None
        if not is_nd:
            conc_val = _parse_decimal(conc_str)
            if conc_val is None or conc_val < 0:
                notes.append(f"濃度格式錯誤：{conc_str or '空白'}")

        dl_val = _parse_decimal(dl_str)
        if is_nd and (dl_val is None or dl_val < 0):
            notes.append("ND 缺少有效 DL")

        rec_abnormal = False
        if has_recovery_col:
            rec_val = _parse_decimal(rec_str)
            if rec_val is None:
                notes.append("回收率格式錯誤或未提供")
            elif rec_val < rec_min or rec_val > rec_max:
                rec_abnormal = True
                notes.append(f"回收率異常（超出 {rec_min}%～{rec_max}%）")

        teq_lb: Decimal | None = None
        teq_mb: Decimal | None = None
        teq_ub: Decimal | None = None

        if tef_val is not None:
            if is_nd:
                teq_lb = Decimal("0")
                if dl_val is not None and dl_val >= 0:
                    teq_mb = Decimal("0.5") * dl_val * tef_val
                    teq_ub = dl_val * tef_val
            elif conc_val is not None:
                base_teq = conc_val * tef_val
                teq_lb = base_teq
                teq_mb = base_teq
                teq_ub = base_teq

        sample_buckets[sample].append(
            {
                "sample": sample,
                "congener": congener,
                "conc_str": conc_str,
                "dl_str": dl_str,
                "tef_val": tef_val,
                "is_nd": is_nd,
                "rec_str": rec_str,
                "rec_abnormal": rec_abnormal,
                "teq_lb": teq_lb,
                "teq_mb": teq_mb,
                "teq_ub": teq_ub,
                "note": "；".join(notes) if notes else "正常",
                "has_error": any(
                    n for n in notes if not n.startswith("回收率異常")
                ),
            }
        )

    summary_rows: list[dict[str, str]] = []
    detail_rows: list[dict[str, str]] = []

    for sample in sample_order:
        items = sample_buckets[sample]
        total_items = len(items)
        nd_count = sum(1 for it in items if it["is_nd"])
        rec_err_count = sum(1 for it in items if it["rec_abnormal"])
        valid_count = sum(1 for it in items if it["teq_lb"] is not None)
        data_err_count = sum(1 for it in items if it["has_error"])

        sum_lb = sum((it["teq_lb"] for it in items if it["teq_lb"] is not None), Decimal("0"))
        sum_mb = sum((it["teq_mb"] for it in items if it["teq_mb"] is not None), Decimal("0"))
        sum_ub = sum((it["teq_ub"] for it in items if it["teq_ub"] is not None), Decimal("0"))

        qc_flags: list[str] = []
        if data_err_count > 0:
            qc_flags.append(f"{data_err_count} 項資料異常")
        if rec_err_count > 0:
            qc_flags.append(f"{rec_err_count} 項回收率異常")
        qc_status = "；".join(qc_flags) if qc_flags else "正常"

        summary_rows.append(
            {
                "Sample": sample,
                "有效項數 / 總項數": f"{valid_count} / {total_items}",
                "ND 項數": str(nd_count),
                "Total TEQ (ND=0)": _fmt_teq(sum_lb),
                "Total TEQ (ND=1/2 DL)": _fmt_teq(sum_mb),
                "Total TEQ (ND=DL)": _fmt_teq(sum_ub),
                "單位": "pg TEQ/g",
                "回收率異常數": str(rec_err_count),
                "品管狀態": qc_status,
            }
        )

        for it in items:
            detail_rows.append(
                {
                    "Sample": it["sample"],
                    "Congener": it["congener"],
                    "Conc (pg/g)": it["conc_str"],
                    "DL (pg/g)": it["dl_str"],
                    "TEF": str(it["tef_val"]) if it["tef_val"] is not None else "",
                    "TEQ (ND=0)": _fmt_teq(it["teq_lb"]),
                    "佔比 % (ND=0)": _fmt_pct(it["teq_lb"], sum_lb),
                    "TEQ (ND=1/2 DL)": _fmt_teq(it["teq_mb"]),
                    "佔比 % (ND=1/2 DL)": _fmt_pct(it["teq_mb"], sum_mb),
                    "TEQ (ND=DL)": _fmt_teq(it["teq_ub"]),
                    "佔比 % (ND=DL)": _fmt_pct(it["teq_ub"], sum_ub),
                    "13C Recovery (%)": it["rec_str"],
                    "狀態／備註": it["note"],
                }
            )

    return summary_rows, detail_rows, sample_order


def _write_sheet(ws: Any, columns: list[str], rows: list[dict[str, Any]]) -> None:
    ws.append(columns)
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    for row in rows:
        ws.append([row.get(col, "") for col in columns])
    for col_cells in ws.columns:
        max_len = 0
        col_letter = col_cells[0].column_letter
        for cell in col_cells:
            max_len = max(max_len, len(str(cell.value or "")))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 10), 45)


def _export_teq_xlsx_bytes(
    summary_rows: list[dict[str, str]],
    detail_rows: list[dict[str, str]],
) -> bytes:
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "樣品總TEQ彙總"
    _write_sheet(ws_summary, SUMMARY_COLUMNS, summary_rows)

    ws_detail = wb.create_sheet(title="同源物明細")
    _write_sheet(ws_detail, DETAIL_COLUMNS, detail_rows)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _base_context(user: dict[str, Any], tef_display: list[dict[str, str]] | None = None) -> dict[str, Any]:
    if tef_display is None:
        _, tef_display = _build_default_tef_map()
    return {
        "user": user,
        "tool_name": TOOL_NAME,
        "tool_category": TOOL_CATEGORY,
        "tool_desc": TOOL_DESC,
        "default_tef": tef_display,
        "rec_min": "40",
        "rec_max": "130",
        "result": None,
        "error": None,
    }


@router.get("")
def teq_page(request: Request, user: dict[str, Any] = Depends(require_user)):
    templates = request.app.state.templates
    return templates.TemplateResponse(
        request=request,
        name="tools/teq.html",
        context=_base_context(user),
    )


@router.post("")
async def teq_process(
    request: Request,
    file: UploadFile = File(...),
    tef_file: UploadFile | None = File(None),
    rec_min: str = Form("40"),
    rec_max: str = Form("130"),
    note: str = Form(""),
    save_to_history: bool = Form(False),
    user: dict[str, Any] = Depends(require_user),
):
    templates = request.app.state.templates
    ctx = _base_context(user)
    ctx["rec_min"] = rec_min
    ctx["rec_max"] = rec_max

    try:
        min_val = _parse_decimal(rec_min)
        max_val = _parse_decimal(rec_max)
        if min_val is None or max_val is None or min_val < 0 or min_val >= max_val:
            raise ValueError("13C 回收率合格範圍設定有誤，請確認下限小於上限且皆為有效正數。")

        tef_map, tef_display, tef_source = await _load_tef_map(tef_file)
        ctx["default_tef"] = tef_display

        columns, rows, filename = await parse_tabular_file(
            file,
            required_columns=REQUIRED_COLUMNS,
        )
        if not rows:
            raise ValueError(f"檔案「{filename}」沒有任何資料列。")

        has_recovery_col = OPTIONAL_RECOVERY_COL in columns
        summary_rows, detail_rows, sample_order = _compute_teq_tables(
            rows=rows,
            has_recovery_col=has_recovery_col,
            tef_map=tef_map,
            rec_min=min_val,
            rec_max=max_val,
        )

        abnormal_samples = sum(1 for r in summary_rows if r["品管狀態"] != "正常")
        total_rec_err = sum(int(r["回收率異常數"]) for r in summary_rows)
        summary_text = (
            f"共 {len(sample_order)} 個樣品、{len(detail_rows)} 筆同源物紀錄"
            f"（TEF 來源：{tef_source}）；回收率異常 {total_rec_err} 筆。"
        )

        history_id = None
        if save_to_history:
            history_id = save_history(
                user=user,
                tool_id=TOOL_ID,
                tool_name=TOOL_NAME,
                category=TOOL_CATEGORY,
                batch_or_filename=filename,
                columns=SUMMARY_COLUMNS,
                rows=summary_rows,
                summary=summary_text,
                note=note,
            )

        payload_json = json.dumps(
            {
                "filename": filename,
                "summary_rows": summary_rows,
                "detail_rows": detail_rows,
            },
            ensure_ascii=False,
        )

        ctx["result"] = {
            "filename": filename,
            "tef_source": tef_source,
            "summary_columns": SUMMARY_COLUMNS,
            "summary_rows": summary_rows,
            "detail_columns": DETAIL_COLUMNS,
            "detail_rows": detail_rows,
            "sample_list": sample_order,
            "sample_count": len(sample_order),
            "detail_count": len(detail_rows),
            "abnormal_samples": abnormal_samples,
            "total_rec_err": total_rec_err,
            "summary": summary_text,
            "history_id": history_id,
            "payload_json": payload_json,
        }
        return templates.TemplateResponse(
            request=request,
            name="tools/teq.html",
            context=ctx,
        )
    except ValueError as err:
        ctx["error"] = str(err)
        return templates.TemplateResponse(
            request=request,
            name="tools/teq.html",
            context=ctx,
            status_code=400,
        )


@router.post("/download")
def teq_download(
    payload_json: str = Form(...),
    fmt: str = Form("xlsx"),
    user: dict[str, Any] = Depends(require_user),
):
    data = json.loads(payload_json)
    orig_name = data.get("filename", "result").rsplit(".", 1)[0]
    summary_rows = data.get("summary_rows", [])
    detail_rows = data.get("detail_rows", [])
    safe_base = f"{TOOL_NAME}_{orig_name}".replace("/", "_").replace("\\", "_").replace(" ", "_")

    if fmt == "csv_summary":
        content = export_to_csv_bytes(SUMMARY_COLUMNS, summary_rows)
        media_type = "text/csv; charset=utf-8"
        dl_name = f"{safe_base}_樣品總TEQ彙總.csv"
    elif fmt == "csv_detail":
        content = export_to_csv_bytes(DETAIL_COLUMNS, detail_rows)
        media_type = "text/csv; charset=utf-8"
        dl_name = f"{safe_base}_同源物明細.csv"
    else:
        content = _export_teq_xlsx_bytes(summary_rows, detail_rows)
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        dl_name = f"{safe_base}.xlsx"

    encoded = quote(dl_name)
    return Response(
        content=content,
        media_type=media_type,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded}"},
    )


TOOL_ENTRY = ToolEntry(
    id=TOOL_ID,
    name=TOOL_NAME,
    category=TOOL_CATEGORY,
    description=TOOL_DESC,
    router=router,
)
