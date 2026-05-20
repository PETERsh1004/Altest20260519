import os
import sys
import shutil
import uuid
import glob
import pandas as pd
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import uvicorn

A_REQUIRED_FIELDS = {"仓库简称", "库存状态", "是否在围栏内"}
MERGE_COLUMNS = ["仓库简称", "库存状态", "是否在围栏内"]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(TEMPLATES_DIR, exist_ok=True)

app = FastAPI(title="内控月末核对整车数据")


def find_header_row(fp, sheet_name):
    df_raw = pd.read_excel(fp, sheet_name=sheet_name, header=None, nrows=5)
    for i in range(min(5, len(df_raw))):
        row = df_raw.iloc[i].astype(str).str.strip()
        if row.str.contains("车辆Vin").any() or row.str.contains("Vin").any():
            return i
    return 0


def smart_read_excel(fp, sheet_name):
    hr = find_header_row(fp, sheet_name)
    df = pd.read_excel(fp, sheet_name=sheet_name, header=hr)
    df.columns = df.columns.astype(str).str.strip()
    return df


def pick_data_sheet(b_file, sheet_names):
    candidates = []
    for s in sheet_names:
        df = smart_read_excel(b_file, s)
        has_vin = any("Vin" in c or "vin" in c or "VIN" in c or "车辆" in c for c in df.columns)
        if has_vin:
            candidates.append((s, df.shape[0]))
    if not candidates:
        return max(sheet_names, key=lambda s: smart_read_excel(b_file, s).shape[0])
    return max(candidates, key=lambda x: x[1])[0]


def run_reconciliation(session_dir, log_fn):
    all_files = [
        f for f in glob.glob(os.path.join(session_dir, "*.xls*"))
        if not os.path.basename(f).startswith("~$")
        and "核对清单" not in os.path.basename(f)
    ]
    if not all_files:
        raise FileNotFoundError("未找到任何 Excel 文件")

    a_files = []
    b_files = []
    log_fn("正在分析文件类型...")

    for f in all_files:
        xls = pd.ExcelFile(f)
        is_a = False
        for s in xls.sheet_names:
            df = smart_read_excel(f, s)
            if A_REQUIRED_FIELDS.issubset(set(df.columns)):
                is_a = True
                a_df = df
                break
        if is_a:
            a_files.append((f, a_df))
        else:
            b_files.append(f)

    if len(a_files) != 1:
        raise ValueError(f"库存文件(A文件)应有1个，实际找到{len(a_files)}个")
    if len(b_files) < 1:
        raise ValueError("未找到销量文件(B文件)")

    a_file_path, a_df = a_files[0]
    log_fn(f"识别到A文件: {os.path.basename(a_file_path)}")

    frame_col = next(c for c in a_df.columns if "车架" in c or "Vin" in c or "vin" in c or "VIN" in c)
    a_df[frame_col] = a_df[frame_col].astype(str).str.strip()
    a_df = a_df.drop_duplicates(subset=frame_col)
    a_lookup = a_df.set_index(frame_col)[MERGE_COLUMNS].to_dict(orient="index")

    c_files = []
    for b_file in b_files:
        basename = os.path.basename(b_file)
        log_fn(f"正在处理: {basename}")

        xls = pd.ExcelFile(b_file)
        target_sheet = pick_data_sheet(b_file, xls.sheet_names)
        b_df = smart_read_excel(b_file, target_sheet)
        vin_col = next(c for c in b_df.columns if "Vin" in c or "vin" in c or "VIN" in c or "车辆" in c)
        b_df[vin_col] = b_df[vin_col].astype(str).str.strip()

        for c in b_df.columns:
            if b_df[c].dtype == "int64" or b_df[c].dtype == "Int64":
                b_df[c] = b_df[c].astype(str)

        results = []
        for _, row in b_df.iterrows():
            vin = row.get(vin_col)
            new_row = row.to_dict()
            if vin in a_lookup:
                new_row["仓库简称"] = a_lookup[vin].get("仓库简称", "")
                new_row["库存状态"] = a_lookup[vin].get("库存状态", "")
                new_row["是否在围栏内"] = a_lookup[vin].get("是否在围栏内", "")
            else:
                new_row["仓库简称"] = ""
                new_row["库存状态"] = "已交付"
                new_row["是否在围栏内"] = ""
            results.append(new_row)
        result_df = pd.DataFrame(results)
        cols_order = MERGE_COLUMNS + [c for c in result_df.columns if c not in MERGE_COLUMNS]
        result_df = result_df[cols_order]

        c_path = os.path.join(session_dir, f"{os.path.splitext(basename)[0]}核对清单.xlsx")

        sheet_configs = [
            ("不在库", result_df[~result_df["库存状态"].isin(["已交付", "在库"])]),
            ("VDC", result_df[(result_df["库存状态"] == "在库") & (result_df["仓库简称"].isin(["F1VDC", "F2VDC"]))]),
            ("合肥CDC", result_df[(result_df["库存状态"] == "在库") & (result_df["仓库简称"].isin(["合肥1CDC", "合肥2CDC"])) & (result_df["大区"] != "合肥")]),
        ]

        with pd.ExcelWriter(c_path, engine="openpyxl") as writer:
            for sheet_name, sheet_df in sheet_configs:
                sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)

        import openpyxl
        wb = openpyxl.load_workbook(c_path)
        order_cols = [c for c in result_df.columns if "订单号" in c]
        for ws in wb.worksheets:
            if ws.max_row <= 1:
                continue
            header = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
            for oc in order_cols:
                if oc not in header:
                    continue
                col_idx = header[oc]
                for row in range(2, ws.max_row + 1):
                    cell = ws.cell(row, col_idx)
                    cell.number_format = "@"
                    cell.value = str(cell.value) if cell.value is not None else ""
        wb.save(c_path)

        c_files.append(c_path)
        log_fn(f"  -> 生成: {os.path.basename(c_path)}")

    log_fn("全部处理完成!")
    return c_files


@app.get("/", response_class=HTMLResponse)
async def index():
    html_path = os.path.join(TEMPLATES_DIR, "index.html")
    if os.path.exists(html_path):
        with open(html_path, "r", encoding="utf-8") as f:
            return f.read()
    return HTMLResponse("<h1>页面未找到</h1>")


@app.post("/api/upload")
async def upload_files(files: list[UploadFile] = File(...)):
    session_id = uuid.uuid4().hex[:12]
    session_dir = os.path.join(UPLOAD_DIR, session_id)
    os.makedirs(session_dir, exist_ok=True)

    saved = []
    for f in files:
        if not f.filename:
            continue
        ext = os.path.splitext(f.filename)[1].lower()
        if ext not in (".xls", ".xlsx"):
            raise HTTPException(400, f"不支持的文件格式: {f.filename}，请上传 .xls/.xlsx 文件")
        dest = os.path.join(session_dir, f.filename)
        content = await f.read()
        with open(dest, "wb") as out:
            out.write(content)
        saved.append(f.filename)

    return {"session_id": session_id, "files": saved}


@app.post("/api/run")
async def run_reconciliation_api(session_id: str = Form(...)):
    session_dir = os.path.join(UPLOAD_DIR, session_id)
    if not os.path.isdir(session_dir):
        raise HTTPException(400, "Session不存在，请重新上传文件")

    logs = []
    def log_fn(msg):
        logs.append(msg)

    try:
        c_files = run_reconciliation(session_dir, log_fn)
        c_basenames = [os.path.basename(f) for f in c_files]
        return {"success": True, "logs": logs, "files": c_basenames, "session_id": session_id}
    except Exception as e:
        return {"success": False, "logs": logs, "error": str(e)}


@app.get("/api/download/{session_id}/{filename}")
async def download_file(session_id: str, filename: str):
    file_path = os.path.join(UPLOAD_DIR, session_id, filename)
    if not os.path.isfile(file_path):
        raise HTTPException(404, "文件不存在")
    return FileResponse(
        file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    print("=" * 50)
    print("   内控月末核对整车数据 - Web 服务")
    print("=" * 50)
    print("  启动地址: http://localhost:8000")
    print("=" * 50)
    uvicorn.run(app, host="0.0.0.0", port=8000)
