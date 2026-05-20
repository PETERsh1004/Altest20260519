import os
import glob
from typing import List, Optional
from typing_extensions import TypedDict, Annotated
import operator
import pandas as pd
from langgraph.graph import StateGraph, START, END
from langchain_core.messages import AnyMessage, HumanMessage

A_REQUIRED_FIELDS = {"仓库简称", "库存状态", "是否在围栏内"}
MERGE_COLUMNS = ["仓库简称", "库存状态", "是否在围栏内"]

class GraphState(TypedDict):
    messages: Annotated[List[AnyMessage], operator.add]
    input_dir: str
    a_file: Optional[str]
    b_files: List[str]
    c_files: List[str]
    current_step: str

class InputState(TypedDict):
    input_dir: str

def _find_header_row(file_path: str, sheet_name: str) -> int:
    """Find the row index that contains '车辆Vin' as column header."""
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
    for i in range(min(5, len(df_raw))):
        row = df_raw.iloc[i].astype(str).str.strip()
        if row.str.contains("车辆Vin").any() or row.str.contains("Vin").any():
            return i
    return 0

def _smart_read_excel(file_path: str, sheet_name: str) -> pd.DataFrame:
    header_row = _find_header_row(file_path, sheet_name)
    df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
    df.columns = df.columns.astype(str).str.strip()
    return df

def identify_files(state: GraphState):
    input_dir = state["input_dir"]
    all_files = [f for f in glob.glob(os.path.join(input_dir, "*.xls*"))
                 if not os.path.basename(f).startswith("~$")
                 and "核对清单" not in os.path.basename(f)]
    a_files = []
    b_files = []
    for f in all_files:
        xls = pd.ExcelFile(f)
        is_a = False
        for s in xls.sheet_names:
            df = _smart_read_excel(f, s)
            cols = set(df.columns)
            if A_REQUIRED_FIELDS.issubset(cols):
                is_a = True
                break
        if is_a:
            a_files.append(f)
        else:
            b_files.append(f)
    if len(a_files) != 1:
        raise ValueError(f"Expected exactly 1 A file, found {len(a_files)}")
    if len(b_files) < 1:
        raise ValueError("No B files found")
    return {
        "a_file": a_files[0],
        "b_files": b_files,
        "messages": [HumanMessage(content=f"识别到A文件: {os.path.basename(a_files[0])}, B文件: {[os.path.basename(f) for f in b_files]}")]
    }

def _pick_data_sheet(b_file: str, sheet_names: list[str]) -> str:
    """Pick the sheet with most rows that has a VIN column."""
    candidates = []
    for s in sheet_names:
        df = _smart_read_excel(b_file, s)
        has_vin = any(
            "Vin" in c or "vin" in c or "VIN" in c or "车辆" in c
            for c in df.columns
        )
        if has_vin:
            candidates.append((s, df.shape[0]))
    if not candidates:
        return max(sheet_names, key=lambda s: _smart_read_excel(b_file, s).shape[0])
    return max(candidates, key=lambda x: x[1])[0]

def merge_a_to_b(a_file: str, b_file: str) -> pd.DataFrame:
    a_df = pd.read_excel(a_file)
    a_df.columns = a_df.columns.astype(str).str.strip()

    b_xls = pd.ExcelFile(b_file)
    target_sheet = _pick_data_sheet(b_file, b_xls.sheet_names)
    b_df = _smart_read_excel(b_file, target_sheet)

    vin_col = next(
        (c for c in b_df.columns if "Vin" in c or "vin" in c or "VIN" in c or "车辆" in c),
        None
    )
    frame_col = next(
        (c for c in a_df.columns if "车架" in c or "Vin" in c or "vin" in c or "VIN" in c),
        None
    )
    if not vin_col or not frame_col:
        raise ValueError(f"Cannot find VIN columns in B ({vin_col}) or A ({frame_col})")

    a_df[frame_col] = a_df[frame_col].astype(str).str.strip()
    a_df = a_df.drop_duplicates(subset=frame_col)
    a_lookup = a_df.set_index(frame_col)[MERGE_COLUMNS].to_dict(orient="index")

    b_df[vin_col] = b_df[vin_col].astype(str).str.strip()
    result_data = []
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
        result_data.append(new_row)

    result_df = pd.DataFrame(result_data)
    cols = MERGE_COLUMNS + [c for c in result_df.columns if c not in MERGE_COLUMNS]
    return result_df[cols]

def generate_c_for_b(b_df: pd.DataFrame, b_filename: str, output_dir: str):
    base_name = os.path.splitext(os.path.basename(b_filename))[0]
    c_path = os.path.join(output_dir, f"{base_name}核对清单.xlsx")

    for c in b_df.columns:
        if b_df[c].dtype == "int64" or b_df[c].dtype == "Int64":
            b_df[c] = b_df[c].astype(str)

    sheet_configs = [
        ("不在库", b_df[~b_df["库存状态"].isin(["已交付", "在库"])]),
        ("VDC", b_df[(b_df["库存状态"] == "在库") & (b_df["仓库简称"].isin(["F1VDC", "F2VDC"]))]),
        ("合肥CDC", b_df[(b_df["库存状态"] == "在库") & (b_df["仓库简称"].isin(["合肥1CDC", "合肥2CDC"])) & (b_df["大区"] != "合肥")]),
    ]

    with pd.ExcelWriter(c_path, engine="openpyxl") as writer:
        for sheet_name, sheet_df in sheet_configs:
            sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)

    import openpyxl
    wb = openpyxl.load_workbook(c_path)
    order_cols = [c for c in b_df.columns if "订单号" in c]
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
    return c_path

def process_b_file(state: GraphState):
    if not state.get("b_files"):
        return {"c_files": state.get("c_files", []), "current_step": "done"}
    a_file = state["a_file"]
    b_files = state["b_files"]
    c_files = state.get("c_files", [])
    remaining = b_files.copy()
    b_file = remaining.pop(0)
    b_df = merge_a_to_b(a_file, b_file)
    output_dir = state["input_dir"]
    c_path = generate_c_for_b(b_df, b_file, output_dir)
    c_files.append(c_path)
    return {
        "b_files": remaining,
        "c_files": c_files,
        "a_file": a_file,
        "messages": [HumanMessage(content=f"已完成: {os.path.basename(b_file)} -> {os.path.basename(c_path)}")],
        "current_step": "processing"
    }

def should_continue(state: GraphState):
    if state.get("b_files"):
        return "continue"
    return "done"

graph_builder = StateGraph(GraphState, input=InputState)
graph_builder.add_node("identify_files", identify_files)
graph_builder.add_node("process_b_file", process_b_file)

graph_builder.add_edge(START, "identify_files")
graph_builder.add_edge("identify_files", "process_b_file")
graph_builder.add_conditional_edges(
    "process_b_file",
    should_continue,
    {"continue": "process_b_file", "done": END}
)

graph = graph_builder.compile()
