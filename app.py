from io import BytesIO
import os
import re
import httpx
from bs4 import BeautifulSoup
from docx import Document
from google import genai
from google.genai import types
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from pypdf import PdfReader
from pydantic import BaseModel, Field
import streamlit as st

# ==========================================
# 0. 讀取 Secrets / 環境變數與模型備援清單
# ==========================================
FALLBACK_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-3.8-flash",
]


def get_secret(key: str, default: str = "") -> str:
    val = os.getenv(key)
    if val:
        return str(val).strip()
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return default


# ==========================================
# 1. 定義 AI 輸出的結構化格式
# ==========================================
class RequirementItem(BaseModel):
    item_name: str = Field(description="需求項目名稱")
    spec_summary: str = Field(description="規格、數量、型號或功能摘要")
    details: list[str] = Field(
        default_factory=list,
        description="條列式細節：拆解技術規格、功能模組、施工方法、材質或介面要求",
    )
    remarks: str = Field(default="", description="保固、驗收、相容性或補充說明")
    source_hint: str = Field(default="", description="出處（例如：招標網頁、規格書第3頁）")


class ClassifiedRequirements(BaseModel):
    software: list[RequirementItem] = Field(default_factory=list, description="軟體類需求")
    hardware: list[RequirementItem] = Field(default_factory=list, description="硬體類需求")
    peripherals: list[RequirementItem] = Field(default_factory=list, description="周邊設備類需求")
    engineering: list[RequirementItem] = Field(default_factory=list, description="工程、施工、裝修或佈線類需求")
    others: list[RequirementItem] = Field(default_factory=list, description="其他服務、耗材、維運或未歸類需求")


class DocumentItem(BaseModel):
    doc_name: str = Field(description="文件名稱（例如：廠商登記或設立證明、押標金票據、服務建議書、出廠證明、保固書等）")
    copies: str = Field(default="未載明", description="份數與形式要求（例如：正本1份、影本2份、一式5份、電子檔光碟1份、需蓋大小章）")
    notes: str = Field(default="", description="文件內容要求、密封規定、效期限制或補充說明")
    source_hint: str = Field(default="", description="出處（例如：投標須知第5點、契約第12條）")


class RequiredDocuments(BaseModel):
    bidding: list[DocumentItem] = Field(default_factory=list, description="投標階段所需繳交或封裝之文件與份數")
    opening: list[DocumentItem] = Field(default_factory=list, description="開標階段所需攜帶、出示或現場審驗之文件與份數（如委託代理授權書、印章、證件正本）")
    acceptance: list[DocumentItem] = Field(default_factory=list, description="驗收／請款階段所需檢附之文件與份數（如竣工圖、測試報告、保固切結書、發票、出廠/完稅證明）")


class DeliveryMilestone(BaseModel):
    stage_name: str = Field(description="批次或階段名稱（例如：第1批交貨、簽約後30日內、履約期限、驗收階段）")
    timeframe: str = Field(description="明確日期、天數限制或時間區間（若未載明請填「未載明」）")
    deliverables: list[str] = Field(default_factory=list, description="該批次或階段應交付的項目、數量或工作內容")
    conditions: str = Field(default="", description="交貨地點、罰則、付款條件或前置條件")


class TenderSummary(BaseModel):
    tender_title: str = Field(default="未載明", description="標案名稱或案號")
    agency: str = Field(default="未載明", description="招標機關或單位名稱")
    contact_person: str = Field(default="未載明", description="聯絡人姓名、職稱、電話、傳真或Email")
    schedule: str = Field(default="未載明", description="等標期、截標時間、開標時間、決標時間等招標時程資訊")
    budget: str = Field(default="未載明", description="預算金額、採購金額、底價或分年預算說明")
    requirements: ClassifiedRequirements = Field(default_factory=ClassifiedRequirements)
    required_documents: RequiredDocuments = Field(
        default_factory=RequiredDocuments,
        description="案件要求之所有文件與份數，依投標、開標、驗收三階段分類",
    )
    delivery_schedule: list[DeliveryMilestone] = Field(
        default_factory=list,
        description="分批交貨、履約階段、里程碑或時間要求清單（依時間先後或批次順序排列）",
    )
    precautions: list[str] = Field(
        default_factory=list,
        description="條列式重要注意事項：投標資格、押標金/履約保證金、履約期限、驗收標準、違約罰則或特殊限制",
    )


# ==========================================
# 2. 前置密碼驗證
# ==========================================
def require_password() -> bool:
    app_password = get_secret("APP_PASSWORD")
    if not app_password:
        return True
    if st.session_state.get("authenticated"):
        return True

    st.markdown("### 🔐 聿得公開招標助手")
    st.caption("此系統僅供授權人員使用，請輸入密碼後進入。")
    with st.form("password_gate"):
        entered = st.text_input("存取密碼", type="password")
        ok = st.form_submit_button("解鎖進入", type="primary", use_container_width=True)
        if ok:
            if entered == app_password:
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("密碼不正確，請再試一次。")
    return False


# ==========================================
# 3. 網頁與文件文字擷取函式
# ==========================================
def fetch_url_text(url: str) -> str:
    if not url.strip():
        return ""
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
        }
        resp = httpx.get(url.strip(), headers=headers, timeout=20.0, follow_redirects=True)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()
        lines = [line.strip() for line in soup.get_text("\n").splitlines() if line.strip()]
        return "\n".join(lines)[:25000]
    except Exception as e:
        return f"[網頁擷取失敗：{e}]"


def extract_file_text(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    try:
        if name.endswith(".pdf"):
            reader = PdfReader(uploaded_file)
            pages = [f"--- 第 {i+1} 頁 ---\n" + (p.extract_text() or "") for i, p in enumerate(reader.pages)]
            return "\n".join(pages)
        elif name.endswith(".docx"):
            doc = Document(uploaded_file)
            paras = [p.text for p in doc.paragraphs if p.text.strip()]
            tables = []
            for table in doc.tables:
                for row in table.rows:
                    tables.append(" | ".join(c.text.strip().replace("\n", " ") for c in row.cells))
            return "\n".join(paras + tables)
        elif name.endswith(".xlsx"):
            wb = openpyxl.load_workbook(uploaded_file, data_only=True)
            out = []
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                out.append(f"--- 工作表：{sheet} ---")
                for row in ws.iter_rows(values_only=True):
                    if any(v is not None for v in row):
                        out.append(" | ".join("" if v is None else str(v) for v in row))
            return "\n".join(out)
        elif name.endswith((".txt", ".md", ".csv")):
            return uploaded_file.getvalue().decode("utf-8", errors="ignore")
        else:
            return f"[暫不支援的檔案格式：{uploaded_file.name}]"
    except Exception as e:
        return f"[檔案解析失敗（{uploaded_file.name}）：{e}]"


# ==========================================
# 4. 呼叫 AI 進行結構化判讀（含多模型自動備援）
# ==========================================
def analyze_tender(api_key: str, combined_content: str) -> tuple[TenderSummary, str]:
    client = genai.Client(api_key=api_key)
    prompt = f"""
你是專業的標案分析師。請根據以下提供的公開招標網頁與標案文件內容，萃取出精準且細節充足的招標資訊。

規則：
1. 只依據提供的內容萃取，若無明確資訊請填「未載明」，不可捏造。
2. 需求請依性質歸類到「軟體」、「硬體」、「周邊」、「工程」或「其他」，並把規格、功能、數量、施工或介面要求拆成多條 `details` 列出：
   - 軟體：系統開發、授權、App、資料庫、雲端服務、資安軟體等。
   - 硬體：伺服器、主機、工作站、網路交換器、儲存設備等核心設備。
   - 周邊：螢幕、鍵盤滑鼠、印表機、條碼機、UPS、線材、機櫃配件等。
   - 工程：機房建置、弱電/網路佈線、裝修、空調、電力工程、施工項目等。
   - 其他：教育訓練、保固維運、駐點人力、耗材或無法歸入上述四類之項目。
3. 請完整萃取本案要求的所有文件與份數，放入 `required_documents`，並嚴格依階段分類：
   - `bidding`（投標所需文件）：投標時須裝封寄送或上傳的文件（如資格證明、納稅證明、信用證明、投標標價清單、押標金憑據、企劃書/服務建議書等）及規定份數。
   - `opening`（開標所需文件）：開標現場須攜帶或出示查驗的文件（如委託代理授權書、負責人或代理人身分證件、公司大小章/印鑑、正本核驗文件等）及份數。
   - `acceptance`（驗收所需文件）：履約完成及驗收時須提交的文件（如出廠證明、進口報單、測試/檢驗報告、教育訓練紀錄、保固書、竣工圖說、操作手冊、發票等）及份數。
   - 若文件未註明份數，請在 `copies` 填「未載明」；若有寫正本/影本/一式幾份/電子檔，請完整標註。
4. 若內容提到「分批交貨」、「階段性交付」、「履約期限」、「交貨天數／日期」、「里程碑」或「驗收時程」，請整理進 `delivery_schedule` 時間表，每一筆列出批次／階段、時間要求、交付項目與條件。若完全無交貨或時間要求，可留空陣列。
5. 注意事項請以清楚的條列方式整理投標資格、押標金／保證金、履約期限、驗收條件、罰則或特殊限制。

招標資料如下：
{combined_content[:120000]}
"""
    last_error = None
    for model_name in FALLBACK_MODELS:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=TenderSummary,
                    temperature=0.1,
                ),
            )
            return TenderSummary.model_validate_json(response.text), model_name
        except Exception as e:
            last_error = e
            continue

    raise RuntimeError(f"所有備援模型皆呼叫失敗，最後錯誤訊息：{last_error}")


# ==========================================
# 5. 檔名清理與多工作表 Excel 報表生成
# ==========================================
def sanitize_filename(name: str, fallback: str = "標案判讀整理報表") -> str:
    cleaned = (name or "").strip()
    if not cleaned or cleaned == "未載明":
        cleaned = fallback
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', "_", cleaned)
    cleaned = cleaned.strip(" .")
    if not cleaned:
        cleaned = fallback
    return f"{cleaned[:80]}.xlsx"


def build_excel_report(result: TenderSummary) -> BytesIO:
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    sub_font = Font(name="微軟正黑體", size=11, bold=True, color="1F4E78")
    body_font = Font(name="微軟正黑體", size=10)
    thin_side = Side(style="thin", color="BFBFBF")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def style_sheet(ws, col_widths: dict[int, int]):
        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cell.border = cell_border
                    if not cell.font or cell.font.name != "微軟正黑體":
                        cell.font = body_font
                    cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws_overview = wb.active
    ws_overview.title = "標案總覽與注意事項"

    ws_overview.append(["欄位", "內容"])
    for cell in ws_overview[1]:
        cell.fill = header_fill
        cell.font = header_font

    basic_rows = [
        ("標案名稱／案號", result.tender_title),
        ("招標單位", result.agency),
        ("聯絡人資訊", result.contact_person),
        ("開投決標時間", result.schedule),
        ("預算金額", result.budget),
    ]
    for label, val in basic_rows:
        ws_overview.append([label, val])
        ws_overview.cell(row=ws_overview.max_row, column=1).font = sub_font
        ws_overview.cell(row=ws_overview.max_row, column=1).fill = sub_fill

    ws_overview.append([])
    ws_overview.append(["項次", "重要注意事項（條列）"])
    note_header_row = ws_overview.max_row
    for cell in ws_overview[note_header_row]:
        cell.fill = header_fill
        cell.font = header_font

    if result.precautions:
        for idx, note in enumerate(result.precautions, start=1):
            ws_overview.append([idx, f"• {note}"])
    else:
        ws_overview.append([1, "• 未載明特別注意事項"])

    style_sheet(ws_overview, {1: 22, 2: 90})

    ws_docs = wb.create_sheet(title="應附文件清單")
    ws_docs.append(["階段分類", "項次", "文件名稱", "份數／形式要求", "準備說明與注意事項", "資料出處"])
    for cell in ws_docs[1]:
        cell.fill = header_fill
        cell.font = header_font

    doc_stages = [
        ("投標所需文件", result.required_documents.bidding),
        ("開標所需文件", result.required_documents.opening),
        ("驗收所需文件", result.required_documents.acceptance),
    ]
    for stage_label, doc_list in doc_stages:
        for idx, doc_item in enumerate(doc_list, start=1):
            ws_docs.append(
                [stage_label, idx, doc_item.doc_name, doc_item.copies, doc_item.notes or "—", doc_item.source_hint]
            )

    if ws_docs.max_row == 1:
        ws_docs.append(["無", "-", "未擷取到明確應附文件清單", "", "", ""])

    style_sheet(ws_docs, {1: 18, 2: 8, 3: 34, 4: 24, 5: 50, 6: 22})

    ws_sched = wb.create_sheet(title="交貨與期程時間表")
    ws_sched.append(["項次", "批次／階段", "時間要求", "交付項目與內容（條列）", "交貨／履約條件"])
    for cell in ws_sched[1]:
        cell.fill = header_fill
        cell.font = header_font

    if result.delivery_schedule:
        for idx, m in enumerate(result.delivery_schedule, start=1):
            deliverables_bullet = "\n".join(f"• {d}" for d in m.deliverables) if m.deliverables else "• 未載明交付項目"
            ws_sched.append([idx, m.stage_name, m.timeframe, deliverables_bullet, m.conditions or "—"])
    else:
        ws_sched.append(["-", "未載明分批交貨或時間要求", "未載明", "• 無相關期程資料", "—"])

    style_sheet(ws_sched, {1: 8, 2: 24, 3: 24, 4: 55, 5: 32})

    ws_all = wb.create_sheet(title="需求總表")
    ws_all.append(["需求類別", "項次", "項目名稱", "規格／數量摘要", "細節說明（條列）", "備註", "資料出處"])
    for cell in ws_all[1]:
        cell.fill = header_fill
        cell.font = header_font

    categories = [
        ("軟體", result.requirements.software),
        ("硬體", result.requirements.hardware),
        ("周邊", result.requirements.peripherals),
        ("工程", result.requirements.engineering),
        ("其他", result.requirements.others),
    ]

    for cat_name, items in categories:
        for idx, item in enumerate(items, start=1):
            details_bullet = "\n".join(f"• {d}" for d in item.details) if item.details else "• 無額外細項"
            ws_all.append(
                [cat_name, idx, item.item_name, item.spec_summary, details_bullet, item.remarks or "—", item.source_hint]
            )

    if ws_all.max_row == 1:
        ws_all.append(["無", "-", "未擷取到明確需求項目", "", "", "", ""])

    style_sheet(ws_all, {1: 12, 2: 8, 3: 28, 4: 34, 5: 55, 6: 26, 7: 20})

    for cat_name, items in categories:
        ws_cat = wb.create_sheet(title=f"{cat_name}需求")
        ws_cat.append(["項次", "項目名稱", "規格／數量摘要", "細節說明（條列）", "備註", "資料出處"])
        for cell in ws_cat[1]:
            cell.fill = header_fill
            cell.font = header_font

        if items:
            for idx, item in enumerate(items, start=1):
                details_bullet = "\n".join(f"• {d}" for d in item.details) if item.details else "• 無額外細項"
                ws_cat.append(
                    [idx, item.item_name, item.spec_summary, details_bullet, item.remarks or "—", item.source_hint]
                )
        else:
            ws_cat.append(["-", "無相關需求項目", "", "", "", ""])

        style_sheet(ws_cat, {1: 8, 2: 28, 3: 34, 4: 58, 5: 26, 6: 20})

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==========================================
# 6. 畫面渲染輔助函式（條列式細節）
# ==========================================
def render_requirement_list(items: list[RequirementItem]):
    if not items:
        st.caption("此分類目前無相關需求項目。")
        return

    for idx, item in enumerate(items, start=1):
        with st.container(border=True):
            st.markdown(f"### {idx}. {item.item_name}")
            st.markdown(f"- **規格／數量摘要**：{item.spec_summary}")
            if item.source_hint:
                st.markdown(f"- **資料出處**：{item.source_hint}")
            if item.remarks:
                st.markdown(f"- **備註／驗收補充**：{item.remarks}")
            if item.details:
                st.markdown("- **細節條列**：")
                for d in item.details:
                    st.markdown(f"  - {d}")


def render_document_section(stage_title: str, docs: list[DocumentItem]):
    st.markdown(f"#### {stage_title}（{len(docs)} 項）")
    if not docs:
        st.caption("此階段未載明特定應附文件。")
        return

    doc_df = pd.DataFrame(
        [
            {
                "項次": i + 1,
                "文件名稱": d.doc_name,
                "份數／形式要求": d.copies,
                "準備說明與注意事項": d.notes or "—",
                "資料出處": d.source_hint or "—",
            }
            for i, d in enumerate(docs)
        ]
    )
    st.dataframe(doc_df, use_container_width=True, hide_index=True)


# ==========================================
# 7. Streamlit 介面與分頁展示
# ==========================================
st.set_page_config(page_title="聿得公開招標助手", page_icon="📋", layout="wide")

if not require_password():
    st.stop()

shared_api_key = get_secret("GEMINI_API_KEY")

title_col, logout_col = st.columns([6, 1])
with title_col:
    st.title("聿得公開招標助手")
with logout_col:
    if get_secret("APP_PASSWORD"):
        st.write("")
        if st.button("登出", use_container_width=True):
            st.session_state["authenticated"] = False
            st.rerun()

with st.sidebar:
    st.markdown("### ⚙️ 系統設定")
    if shared_api_key:
        st.success("已自動載入系統 API Key（免手動輸入）")
        api_key = shared_api_key
    else:
        st.warning("尚未在 Secrets 設定 `GEMINI_API_KEY`，可暫時手動輸入：")
        api_key = st.text_input("Gemini API Key", value="", type="password")

    fallback_web_text = st.text_area("備用：若網址被擋，可手動貼上網頁文字", height=160)

tender_url = st.text_input("貼上公開招標網址")
uploaded_files = st.file_uploader(
    "匯入標案文件（可多選：PDF, DOCX, XLSX, TXT, CSV）",
    type=["pdf", "docx", "xlsx", "txt", "csv"],
    accept_multiple_files=True,
)

if st.button("開始分析", type="primary"):
    if not api_key:
        st.error("找不到 Gemini API Key，請先在 Streamlit Community Cloud 的 Secrets 設定 `GEMINI_API_KEY`。")
        st.stop()

    parts = []
    if tender_url.strip():
        with st.spinner("正在擷取招標網頁..."):
            web_text = fetch_url_text(tender_url)
            parts.append(f"=== 招標網址：{tender_url} ===\n{web_text}")

    if fallback_web_text.strip():
        parts.append(f"=== 手動貼上網頁內容 ===\n{fallback_web_text.strip()}")

    for f in uploaded_files or []:
        with st.spinner(f"正在解析文件：{f.name}..."):
            file_text = extract_file_text(f)
            parts.append(f"=== 標案文件：{f.name} ===\n{file_text}")

    if not parts:
        st.warning("請至少輸入招標網址或上傳一份標案文件。")
        st.stop()

    with st.spinner("AI 正在判讀標案資訊、應附文件、交貨時間表與分類需求..."):
        try:
            summary_obj, used_model = analyze_tender(api_key, "\n\n".join(parts))
            st.session_state["tender_result"] = summary_obj
            st.session_state["used_model"] = used_model
        except Exception as err:
            st.error(f"分析失敗：{err}")
            st.stop()

if "tender_result" in st.session_state:
    result: TenderSummary = st.session_state["tender_result"]
    used_model = st.session_state.get("used_model", "")

    st.divider()
    header_col, btn_col = st.columns([4, 1])
    with header_col:
        st.subheader(f"標案名稱：{result.tender_title}")
        if used_model:
            st.caption(f"本次分析使用模型：`{used_model}`")
    with btn_col:
        excel_bytes = build_excel_report(result)
        excel_filename = sanitize_filename(result.tender_title)
        st.download_button(
            label="📥 匯出 Excel 報表",
            data=excel_bytes,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    req = result.requirements
    docs = result.required_documents
    total_docs_count = len(docs.bidding) + len(docs.opening) + len(docs.acceptance)

    tab_labels = [
        "📋 基本資訊與注意事項",
        f"📄 應附文件與份數 ({total_docs_count})",
        f"⏱️ 交貨與期程時間表 ({len(result.delivery_schedule)})",
        f"💻 軟體 ({len(req.software)})",
        f"🖥️ 硬體 ({len(req.hardware)})",
        f"🔌 周邊 ({len(req.peripherals)})",
        f"🏗️ 工程 ({len(req.engineering)})",
        f"📦 其他 ({len(req.others)})",
    ]
    tabs = st.tabs(tab_labels)

    with tabs[0]:
        c1, c2 = st.columns(2)
        with c1:
            st.info(f"**招標單位**\n\n{result.agency}")
            sh in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cell.border = cell_border
                    if not cell.font or cell.font.name != "微軟正黑體":
                        cell.font = body_font
                    cell.alignment = Alignment(vertical="top", wrap_text=True)

    # --- 工作表 1：標案總覽與注意事項 ---
    ws_overview = wb.active
    ws_overview.title = "標案總覽與注意事項"

    ws_overview.append(["欄位", "內容"])
    for cell in ws_overview[1]:
        cell.fill = header_fill
        cell.font = header_font

    basic_rows = [
        ("標案名稱／案號", result.tender_title),
        ("招標單位", result.agency),
        ("聯絡人資訊", result.contact_person),
        ("開投決標時間", result.schedule),
        ("預算金額", result.budget),
    ]
    for label, val in basic_rows:
        ws_overview.append([label, val])
        ws_overview.cell(row=ws_overview.max_row, column=1).font = sub_font
        ws_overview.cell(row=ws_overview.max_row, column=1).fill = sub_fill

    ws_overview.append([])
    ws_overview.append(["項次", "重要注意事項（條列）"])
    note_header_row = ws_overview.max_row
    for cell in ws_overview[note_header_row]:
        cell.fill = header_fill
        cell.font = header_font

    if result.precautions:
        for idx, note in enumerate(result.precautions, start=1):
            ws_overview.append([idx, f"• {note}"])
    else:
        ws_overview.append([1, "• 未載明特別注意事項"])

    style_sheet(ws_overview, {1: 22, 2: 90})

    # --- 工作表 2：應附文件清單（投標／開標／驗收） ---
    ws_docs = wb.create_sheet(title="應附文件清單")
    ws_docs.append(["階段分類", "項次", "文件名稱", "份數／形式要求", "準備說明與注意事項", "資料出處"])
    for cell in ws_docs[1]:
        cell.fill = header_fill
        cell.font = header_font

    doc_stages = [
        ("投標所需文件", result.required_documents.bidding),
        ("開標所需文件", result.required_documents.opening),
        ("驗收所需文件", result.required_documents.acceptance),
    ]
    for stage_label, doc_list in doc_stages:
        for idx, doc_item in enumerate(doc_list, start=1):
            ws_docs.append(
                [stage_label, idx, doc_item.doc_name, doc_item.copies, doc_item.notes or "—", doc_item.source_hint]
            )

    if ws_docs.max_row == 1:
        ws_docs.append(["無", "-", "未擷取到明確應附文件清單", "", "", ""])

    style_sheet(ws_docs, {1: 18, 2: 8, 3: 34, 4: 24, 5: 50, 6: 22})

    # --- 工作表 3：交貨與期程時間表 ---
    ws_sched = wb.create_sheet(title="交貨與期程時間表")
    ws_sched.append(["項次", "批次／階段", "時間要求", "交付項目與內容（條列）", "交貨／履約條件"])
    for cell in ws_sched[1]:
        cell.fill = header_fill
        cell.font = header_font

    if result.delivery_schedule:
        for idx, m in enumerate(result.delivery_schedule, start=1):
            deliverables_bullet = "\n".join(f"• {d}" for d in m.deliverables) if m.deliverables else "• 未載明交付項目"
            ws_sched.append([idx, m.stage_name, m.timeframe, deliverables_bullet, m.conditions or "—"])
    else:
        ws_sched.append(["-", "未載明分批交貨或時間要求", "未載明", "• 無相關期程資料", "—"])

    style_sheet(ws_sched, {1: 8, 2: 24, 3: 24, 4: 55, 5: 32})

    # --- 工作表 4：所有需求彙整表 ---
    ws_all = wb.create_sheet(title="需求總表")
    ws_all.append(["需求類別", "項次", "項目名稱", "規格／數量摘要", "細節說明（條列）", "備註", "資料出處"])
    for cell in ws_all[1]:
        cell.fill = header_fill
        cell.font = header_font

    categories = [
        ("軟體", result.requirements.software),
        ("硬體", result.requirements.hardware),
        ("周邊", result.requirements.peripherals),
        ("工程", result.requirements.engineering),
        ("其他", result.requirements.others),
    ]

    for cat_name, items in categories:
        for idx, item in enumerate(items, start=1):
            details_bullet = "\n".join(f"• {d}" for d in item.details) if item.details else "• 無額外細項"
            ws_all.append(
                [cat_name, idx, item.item_name, item.spec_summary, details_bullet, item.remarks or "—", item.source_hint]
            )

    if ws_all.max_row == 1:
        ws_all.append(["無", "-", "未擷取到明確需求項目", "", "", "", ""])

    style_sheet(ws_all, {1: 12, 2: 8, 3: 28, 4: 34, 5: 55, 6: 26, 7: 20})

    # --- 工作表 5~9：各分類獨立工作表 ---
    for cat_name, items in categories:
        ws_cat = wb.create_sheet(title=f"{cat_name}需求")
        ws_cat.append(["項次", "項目名稱", "規格／數量摘要", "細節說明（條列）", "備註", "資料出處"])
        for cell in ws_cat[1]:
            cell.fill = header_fill
            cell.font = header_font

        if items:
            for idx, item in enumerate(items, start=1):
                details_bullet = "\n".join(f"• {d}" for d in item.details) if item.details else "• 無額外細項"
                ws_cat.append(
                    [idx, item.item_name, item.spec_summary, details_bullet, item.remarks or "—", item.source_hint]
                )
        else:
            ws_cat.append(["-", "無相關需求項目", "", "", "", ""])

        style_sheet(ws_cat, {1: 8, 2: 28, 3: 34, 4: 58, 5: 26, 6: 20})

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==========================================
# 6. 畫面渲染輔助函式（條列式細節）
# ==========================================
def render_requirement_list(items: list[RequirementItem]):
    if not items:
        st.caption("此分類目前無相關需求項目。")
        return

    for idx, item in enumerate(items, start=1):
        with st.container(border=True):
            st.markdown(f"### {idx}. {item.item_name}")
            st.markdown(f"- **規格／數量摘要**：{item.spec_summary}")
            if item.source_hint:
                st.markdown(f"- **資料出處**：{item.source_hint}")
            if item.remarks:
                st.markdown(f"- **備註／驗收補充**：{item.remarks}")
            if item.details:
                st.markdown("- **細節條列**：")
                for d in item.details:
                    st.markdown(f"  - {d}")


def render_document_section(stage_title: str, docs: list[DocumentItem]):
    st.markdown(f"#### {stage_title}（{len(docs)} 項）")
    if not docs:
        st.caption("此階段未載明特定應附文件。")
        return

    doc_df = pd.DataFrame(
        [
            {
                "項次": i + 1,
                "文件名稱": d.doc_name,
                "份數／形式要求": d.copies,
                "準備說明與注意事項": d.notes or "—",
                "資料出處": d.source_hint or "—",
            }
            for i, d in enumerate(docs)
        ]
    )
    st.dataframe(doc_df, use_container_width=True, hide_index=True)


# ==========================================
# 7. Streamlit 介面與分頁展示
# ==========================================
st.set_page_config(page_title="聿得公開招標助手", page_icon="📋", layout="wide")

if not require_password():
    st.stop()

shared_api_key = get_secret("GEMINI_API_KEY")

title_col, logout_col = st.columns([6, 1])
with title_col:
    st.title("聿得公開招標助手")
with logout_col:
    if get_secret("APP_PASSWORD"):
        st.write("")
        if st.button("登出", use_container_width=True):
            st.session_state["authenticated"] = False
            st.rerun()

with st.sidebar:
    st.markdown("### ⚙️ 系統設定")
    if shared_api_key:
        st.success("已自動載入系統 API Key（免手動輸入）")
        api_key = shared_api_key
    else:
        st.warning("尚未在 Secrets 設定 `GEMINI_API_KEY`，可暫時手動輸入：")
        api_key = st.text_input("Gemini API Key", value="", type="password")

    fallback_web_text = st.text_area("備用：若網址被擋，可手動貼上網頁文字", height=160)

tender_url = st.text_input("貼上公開招標網址")
uploaded_files = st.file_uploader(
    "匯入標案文件（可多選：PDF, DOCX, XLSX, TXT, CSV）",
    type=["pdf", "docx", "xlsx", "txt", "csv"],
    accept_multiple_files=True,
)

if st.button("開始分析", type="primary"):
    if not api_key:
        st.error("找不到 Gemini API Key，請先在 Streamlit Community Cloud 的 Secrets 設定 `GEMINI_API_KEY`。[span_0](start_span)[span_0](end_span)")
        st.stop()

    parts = []
    if tender_url.strip():
        with st.spinner("正在擷取招標網頁..."):
            web_text = fetch_url_text(tender_url)
            parts.append(f"=== 招標網址：{tender_url} ===\n{web_text}")

    if fallback_web_text.strip():
        parts.append(f"=== 手動貼上網頁內容 ===\n{fallback_web_text.strip()}")

    for f in uploaded_files or []:
        with st.spinner(f"正在解析文件：{f.name}..."):
            file_text = extract_file_text(f)
            parts.append(f"=== 標案文件：{f.name} ===\n{file_text}")

    if not parts:
        st.warning("請至少輸入招標網址或上傳一份標案文件。")
        st.stop()

    with st.spinner("AI 正在判讀標案資訊、應附文件、交貨時間表與分類需求..."):
        try:
            summary_obj, used_model = analyze_tender(api_key, "\n\n".join(parts))
            st.session_state["tender_result"] = summary_obj
            st.session_state["used_model"] = used_model
        except Exception as err:
            st.error(f"分析失敗：{err}")
            st.stop()

if "tender_result" in st.session_state:
    result: TenderSummary = st.session_state["tender_result"]
    used_model = st.session_state.get("used_model", "")

    st.divider()
    header_col, btn_col = st.columns([4, 1])
    with header_col:
        st.subheader(f"標案名稱：{result.tender_title}")
        if used_model:
            st.caption(f"本次分析使用模型：`{used_model}`")
    with btn_col:
        excel_bytes = build_excel_report(result)
        excel_filename = sanitize_filename(result.tender_title)
        st.download_button(
            label="📥 匯出 Excel 報表",
            data=excel_bytes,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    req = result.requirements
    docs = result.required_documents
    total_docs_count = len(docs.bidding) + len(docs.opening) + len(docs.acceptance)

tab_labels = [
    "📋 基本資訊與注意事項",
    f"📄 應附文件與份數 ({total_docs_count})",
    f"⏱️ 交貨與期程時間表 ({len(result.delivery_schedule)})",
    f"💻 軟體 ({len(req.software)})",
    f"🖥️ 硬體 ({len(req.hardware)})",
    f"🔌 周邊 ({len(req.peripherals)})",
    f"🏗️ 工程 ({len(req.engineering)})",
    f"📦 其他 ({len(req.others)})",
    ]
