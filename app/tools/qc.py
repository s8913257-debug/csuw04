import io
import json
import math
from datetime import datetime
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

TOOL_ID = "qc"
TOOL_NAME = "QC 管制圖"
TOOL_CATEGORY = "上課工具"
TOOL_DESC = "讀取品管回收率數據，自動分組繪製互動式管制圖（CL / ±2SD / ±3SD），並檢查超界與連續 7 點同側趨勢異常。"

REQUIRED_COLUMNS = ["Date", "QC Sample", "Element", "Recovery (%)"]

SUMMARY_COLUMNS = [
    "分組 (QC Sample / Element)",
    "有效點數 / 總筆數",
    "中心線 CL (%)",
    "標準差 SD (%)",
    "警告界線 (±2SD)",
    "管制界線 (±3SD)",
    "界線來源",
    "失控筆數",
    "警告筆數",
    "趨勢異常筆數",
]

DETAIL_COLUMNS = [
    "Date",
    "QC Sample",
    "Element",
    "Recovery (%)",
    "Z-score",
    "品管判定",
    "嚴重等級",
]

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


def _parse_date(text: str) -> datetime | None:
    cleaned = text.strip()
    if not cleaned:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(cleaned, fmt)
        except ValueError:
            continue
    return None


def _fmt2(val: float | Decimal) -> str:
    d = Decimal(str(val)) if not isinstance(val, Decimal) else val
    return f"{d.quantize(Q2, rounding=ROUND_HALF_UP):.2f}"


def _analyze_qc_groups(
    rows: list[dict[str, str]],
    limit_mode: str,
    custom_cl: float | None,
    custom_sd: float | None,
) -> tuple[list[dict[str, Any]], list[dict[str, str]], list[dict[str, str]]]:
    """
    依 (QC Sample, Element) 分組計算統計量、管制界線與品管判定。
    回傳 (groups_for_ui, summary_rows, all_detail_rows)。
    """
    group_order: list[tuple[str, str]] = []
    buckets: dict[tuple[str, str], list[dict[str, Any]]] = {}

    for idx, row in enumerate(rows):
        date_str = row.get("Date", "").strip()
        qc_sample = row.get("QC Sample", "").strip() or "（未填 QC Sample）"
        element = row.get("Element", "").strip() or "（未填 Element）"
        rec_str = row.get("Recovery (%)", "").strip()

        key = (qc_sample, element)
        if key not in buckets:
            group_order.append(key)
            buckets[key] = []

        parsed_date = _parse_date(date_str)
        rec_val = _parse_decimal(rec_str)

        error_reason = ""
        if parsed_date is None:
            error_reason = "日期格式錯誤"
        elif rec_val is None:
            error_reason = "回收率格式錯誤"

        buckets[key].append(
            {
                "orig_idx": idx,
                "date_str": date_str,
                "parsed_date": parsed_date,
                "qc_sample": qc_sample,
                "element": element,
                "rec_str": rec_str,
                "rec_float": float(rec_val) if rec_val is not None else None,
                "error_reason": error_reason,
            }
        )

    groups_ui: list[dict[str, Any]] = []
    summary_rows: list[dict[str, str]] = []
    all_detail_rows: list[dict[str, str]] = []

    for qc_sample, element in group_order:
        items = buckets[(qc_sample, element)]
        group_label = f"{qc_sample} - {element}"

        valid_items = [it for it in items if not it["error_reason"]]
        invalid_items = [it for it in items if it["error_reason"]]
        valid_items.sort(key=lambda it: (it["parsed_date"], it["orig_idx"]))

        vals = [it["rec_float"] for it in valid_items]
        n_valid = len(vals)
        n_total = len(items)

        can_chart = True
        chart_error = ""
        if limit_mode == "custom":
            assert custom_cl is not None and custom_sd is not None
            cl = custom_cl
            sd = custom_sd
            limit_source = "手動自訂"
        else:
            if n_valid < 2:
                can_chart = False
                chart_error = "有效數據不足 2 筆，無法計算標準差與管制界線。"
                cl = 0.0
                sd = 0.0
                limit_source = "自動計算（數據不足）"
            else:
                cl = sum(vals) / n_valid
                variance = sum((v - cl) ** 2 for v in vals) / (n_valid - 1)
                sd = math.sqrt(variance)
                if sd == 0:
                    can_chart = False
                    chart_error = "所有有效數據數值完全相同（標準差為 0），無法繪製管制界線。"
                limit_source = "自動計算 (Mean ± 2SD/3SD)"

        uwl = cl + 2 * sd
        lwl = cl - 2 * sd
        ucl = cl + 3 * sd
        lcl = cl - 3 * sd

        # 檢查連續 7 點同側趨勢
        trend_indices: set[int] = set()
        if can_chart and n_valid >= 7:
            run_start = 0
            current_side = 0  # 1: > cl, -1: < cl, 0: == cl
            for i, val in enumerate(vals):
                side = 1 if val > cl else (-1 if val < cl else 0)
                if side != 0 and side == current_side:
                    if i - run_start + 1 >= 7:
                        for k in range(run_start, i + 1):
                            trend_indices.add(k)
                else:
                    current_side = side
                    run_start = i

        out_cnt = 0
        warn_cnt = 0
        trend_cnt = 0
        group_detail_rows: list[dict[str, str]] = []
        chart_points: list[dict[str, Any]] = []

        for i, it in enumerate(valid_items):
            val = it["rec_float"]
            flags: list[str] = []
            severity = "normal"

            if can_chart:
                z_score = (val - cl) / sd
                z_str = _fmt2(z_score)
                if val > ucl or val < lcl:
                    flags.append("失控（超過 ±3SD）")
                    severity = "out"
                    out_cnt += 1
                elif val > uwl or val < lwl:
                    flags.append("警告（超過 ±2SD）")
                    severity = "warn"
                    warn_cnt += 1

                if i in trend_indices:
                    flags.append("趨勢異常（連續7點同側）")
                    if severity == "normal":
                        severity = "trend"
                    trend_cnt += 1
            else:
                z_str = ""
                flags.append("無法判定")

            status_text = "；".join(flags) if flags else "正常"
            sev_label = {
                "normal": "正常",
                "warn": "警告",
                "out": "失控",
                "trend": "趨勢異常",
            }.get(severity, "異常")

            row_dict = {
                "Date": it["date_str"],
                "QC Sample": it["qc_sample"],
                "Element": it["element"],
                "Recovery (%)": it["rec_str"],
                "Z-score": z_str,
                "品管判定": status_text,
                "嚴重等級": sev_label,
            }
            group_detail_rows.append(row_dict)
            all_detail_rows.append(row_dict)

            if can_chart:
                chart_points.append(
                    {
                        "date": it["date_str"],
                        "value": val,
                        "z": z_str,
                        "status": status_text,
                        "severity": severity,
                        "is_trend": i in trend_indices,
                    }
                )

        for it in invalid_items:
            row_dict = {
                "Date": it["date_str"],
                "QC Sample": it["qc_sample"],
                "Element": it["element"],
                "Recovery (%)": it["rec_str"],
                "Z-score": "",
                "品管判定": it["error_reason"],
                "嚴重等級": "格式異常",
            }
            group_detail_rows.append(row_dict)
            all_detail_rows.append(row_dict)

        summary_row = {
            "分組 (QC Sample / Element)": group_label,
            "有效點數 / 總筆數": f"{n_valid} / {n_total}",
            "中心線 CL (%)": _fmt2(cl) if can_chart else "",
            "標準差 SD (%)": _fmt2(sd) if can_chart else "",
            "警告界線 (±2SD)": f"{_fmt2(lwl)} ～ {_fmt2(uwl)}" if can_chart else "",
            "管制界線 (±3SD)": f"{_fmt2(lcl)} ～ {_fmt2(ucl)}" if can_chart else "",
            "界線來源": limit_source,
            "失控筆數": str(out_cnt),
            "警告筆數": str(warn_cnt),
            "趨勢異常筆數": str(trend_cnt),
        }
        summary_rows.append(summary_row)

        groups_ui.append(
            {
                "key": f"{qc_sample}__{element}",
                "label": group_label,
                "qc_sample": qc_sample,
                "element": element,
                "n_valid": n_valid,
                "n_total": n_total,
                "can_chart": can_chart,
                "chart_error": chart_error,
                "limit_source": limit_source,
                "cl": round(cl, 2),
                "sd": round(sd, 2),
                "uwl": round(uwl, 2),
                "lwl": round(lwl, 2),
                "ucl": round(ucl, 2),
                "lcl": round(lcl, 2),
                "out_cnt": out_cnt,
                "warn_cnt": warn_cnt,
                "trend_cnt": trend_cnt,
                "points": chart_points,
                "detail_rows": group_detail_rows,
            }
        )

    return groups_ui, summary_rows, all_detail_rows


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


def _export_qc_xlsx_bytes(
    summary_rows: list[dict[str, str]],
    detail_rows: list[dict[str, str]],
) -> bytes:
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "各組統計摘要"
    _write_sheet(ws_summary, SUMMARY_COLUMNS, summary_rows)

    ws_detail = wb.create_sheet(title="品管明細")
    _write_sheet(ws_detail, DETAIL_COLUMNS, detail_rows)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _base_context(user: dict[str, Any]) -> dict[str, Any]:
    return {
        "user": user,
        "tool_name": TOOL_NAME,
        "tool_category": TOOL_CATEGORY,
        "tool_desc": TOOL_DESC,
        "limit_mode": "auto",
        "custom_cl": "100",
        "custom_sd": "5",
        "result": None,
        "error": None,
    }


@router.get("")
def qc_page(request: Request, user: dict[str, Any] = Depends(require_user)):
    templates = request.app.state.templates
    return templates.TemplateResponse(
        request=request,
        name="tools/qc.html",
        context=_base_context(user),
    )


@router.post("")
async def qc_process(
    request: Request,
    file: UploadFile = File(...),
    limit_mode: str = Form("auto"),
    custom_cl: str = Form("100"),
    custom_sd: str = Form("5"),
    note: str = Form(""),
    save_to_history: bool = Form(False),
    user: dict[str, Any] = Depends(require_user),
):
    templates = request.app.state.templates
    ctx = _base_context(user)
    ctx["limit_mode"] = limit_mode
    ctx["custom_cl"] = custom_cl
    ctx["custom_sd"] = custom_sd

    try:
        cl_float: float | None = None
        sd_float: float | None = None
        if limit_mode == "custom":
            cl_dec = _parse_decimal(custom_cl)
            sd_dec = _parse_decimal(custom_sd)
            if cl_dec is None or sd_dec is None or sd_dec <= 0:
                raise ValueError("手動自訂界線設定有誤：中心線 (CL) 必須為有效數字，且標準差 (SD) 必須大於 0。")
            cl_float = float(cl_dec)
            sd_float = float(sd_dec)

        _, rows, filename = await parse_tabular_file(
            file,
            required_columns=REQUIRED_COLUMNS,
        )
        if not rows:
            raise ValueError(f"檔案「{filename}」沒有任何資料列。")

        groups_ui, summary_rows, all_detail_rows = _analyze_qc_groups(
            rows=rows,
            limit_mode=limit_mode,
            custom_cl=cl_float,
            custom_sd=sd_float,
        )

        total_out = sum(g["out_cnt"] for g in groups_ui)
        total_warn = sum(g["warn_cnt"] for g in groups_ui)
        total_trend = sum(g["trend_cnt"] for g in groups_ui)
        summary_text = (
            f"共 {len(groups_ui)} 組、{len(all_detail_rows)} 筆資料；"
            f"失控 {total_out} 筆、警告 {total_warn} 筆、趨勢異常 {total_trend} 筆。"
        )

        history_id = None
        if save_to_history:
            history_id = save_history(
                user=user,
                tool_id=TOOL_ID,
                tool_name=TOOL_NAME,
                category=TOOL_CATEGORY,
                batch_or_filename=filename,
                columns=DETAIL_COLUMNS,
                rows=all_detail_rows,
                summary=summary_text,
                note=note,
            )

        payload_json = json.dumps(
            {
                "filename": filename,
                "summary_rows": summary_rows,
                "detail_rows": all_detail_rows,
            },
            ensure_ascii=False,
        )

        groups_json = json.dumps(groups_ui, ensure_ascii=False)

        ctx["result"] = {
            "filename": filename,
            "groups": groups_ui,
            "groups_json": groups_json,
            "detail_columns": DETAIL_COLUMNS,
            "total_out": total_out,
            "total_warn": total_warn,
            "total_trend": total_trend,
            "summary": summary_text,
            "history_id": history_id,
            "payload_json": payload_json,
        }
        return templates.TemplateResponse(
            request=request,
            name="tools/qc.html",
            context=ctx,
        )
    except ValueError as err:
        ctx["error"] = str(err)
        return templates.TemplateResponse(
            request=request,
            name="tools/qc.html",
            context=ctx,
            status_code=400,
        )


@router.post("/download")
def qc_download(
    payload_json: str = Form(...),
    fmt: str = Form("xlsx"),
    user: dict[str, Any] = Depends(require_user),
):
    data = json.loads(payload_json)
    orig_name = data.get("filename", "result").rsplit(".", 1)[0]
    summary_rows = data.get("summary_rows", [])
    detail_rows = data.get("detail_rows", [])
    safe_base = f"{TOOL_NAME}_{orig_name}".replace("/", "_").replace("\\", "_").replace(" ", "_")

    if fmt == "csv":
        content = export_to_csv_bytes(DETAIL_COLUMNS, detail_rows)
        media_type = "text/csv; charset=utf-8"
        dl_name = f"{safe_base}_品管明細.csv"
    else:
        content = _export_qc_xlsx_bytes(summary_rows, detail_rows)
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
