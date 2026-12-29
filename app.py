import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, traceback

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

# 檢查 Secrets 設定
has_gemini = "GEMINI_API_KEY" in st.secrets
has_gsheet = "gcp_service_account" in st.secrets and "SHEET_URL" in st.secrets

with st.sidebar:
    st.header("⚙️ 雲端連線與賽程設定")
    if has_gemini:
        st.success("✅ AI 辨識金鑰已自動載入")
        api_key = st.secrets["GEMINI_API_KEY"]
    else:
        api_key = st.text_input("Google Gemini API Key", type="password")

    if has_gsheet:
        st.success("✅ Google 試算表已自動連線")
        sheet_url = st.secrets["SHEET_URL"]
    else:
        st.warning("⚠️ 尚未設定 Google 試算表連線（請依教學將憑證貼入 Secrets）")
        sheet_url = st.text_input("貼上 Google 試算表網址")

    st.divider()
    st.subheader("📅 本次結算賽程")
    month_num = st.number_input("本次月份數字（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興", placeholder="例如：再興、美麗華、揚昇")
    
    cn_months = {1:"一月", 2:"二月", 3:"三月", 4:"四月", 5:"五月", 6:"六月", 7:"七月", 8:"八月", 9:"九月", 10:"十月", 11:"十一月", 12:"十二月"}
    default_tab_name = f"{cn_months.get(month_num, f'{month_num}月')}{course_name.strip()}"
    month_label = st.text_input("本次儲存分頁名稱", value=default_tab_name)

    st.divider()
    st.subheader("⏭️ 預約下個月賽程（選填）")
    next_course_name = st.text_input("下個月球場名稱", value="", placeholder="例如：美麗華、揚昇")
    next_month_num = 1 if month_num == 12 else month_num + 1
    next_tab_preview = f"{cn_months.get(next_month_num)}{next_course_name.strip()}" if next_course_name.strip() else ""
    if next_tab_preview:
        st.info(f"📌 第一階段結算時將同步預建下月分頁：**{next_tab_preview}**（已自動帶入最新差點）")

    if has_gsheet:
        st.divider()
        st.link_button("📊 開啟雲端總試算表查看", sheet_url)

def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    pid = creds_dict.get("project_id", "even-equinox-519108-c2")
    if "https://" in str(creds_dict.get("client_email", "")):
        creds_dict["client_email"] = f"golf-bot@{pid}.iam.gserviceaccount.com"
    creds_dict["auth_uri"] = "https://" + "accounts.google.com/o/oauth2/auth"
    creds_dict["token_uri"] = "https://" + "oauth2.googleapis.com/token"
    creds_dict["auth_provider_x509_cert_url"] = "https://" + "www.googleapis.com/oauth2/v1/certs"
    creds_dict["client_x509_cert_url"] = f"https://www.googleapis.com/robot/v1/metadata/x509/golf-bot%40{pid}.iam.gserviceaccount.com"

    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def safe_int(val, default=0):
    try:
        if val is None or str(val).strip() == "":
            return default
        s = str(val).replace(",", "").replace("元", "").replace("NT$", "").replace("$", "").strip()
        return int(float(s))
    except:
        return default

def find_worksheet_fuzzy(sh, keywords):
    for w in sh.worksheets():
        for kw in keywords:
            if kw in w.title:
                return w
    return None

def get_cjk_font_path():
    candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKtc-Regular.otf"
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

def fetch_cloud_finance_data(sh, month_num):
    """直接從雲端試算表讀取『第17屆會費收支明細表』與『會員繳納會費表』的現有數據"""
    ws_first = sh.get_worksheet(0)
    first_vals = ws_first.get_all_values()
    mem_list = []
    for idx in range(2, len(first_vals)):
        rv = first_vals[idx]
        if len(rv) > 1 and rv[0].strip().isdigit() and rv[1].strip():
            mem_list.append((int(rv[0].strip()), rv[1].strip()))

    ws_fin = find_worksheet_fuzzy(sh, ["會費收支", "收支明細"])
    ws_dues = find_worksheet_fuzzy(sh, ["繳納會費", "會費表"])

    init_bal = 0
    prev_bal = 0
    dues_income = 0
    prize_cost = 0
    dining_cost = 0
    misc_cost = 0
    due_std = 15000
    dues_records = []
    dues_status_rows = []
    all_months_rows = []

    if ws_fin is not None:
        fvals = ws_fin.get_all_values()
        # 第5列 (index 4) H欄 (index 7) 為期初結轉餘額 (78,437)
        if len(fvals) > 4 and len(fvals[4]) > 7:
            init_bal = safe_int(fvals[4][7], 0)
        
        fin_row = 5 + month_num  # 1月為第6列 (index 5)
        if month_num == 1:
            prev_bal = init_bal
        else:
            prev_idx = fin_row - 2
            if 0 <= prev_idx < len(fvals) and len(fvals[prev_idx]) > 7:
                prev_bal = safe_int(fvals[prev_idx][7], 0)

        curr_idx = fin_row - 1
        if 0 <= curr_idx < len(fvals):
            rv = fvals[curr_idx]
            if len(rv) > 2:
                dues_income = safe_int(rv[2], 0)
            if len(rv) > 3:
                prize_cost = safe_int(rv[3], 0)
            if len(rv) > 4:
                dining_cost = safe_int(rv[4], 0)
            if len(rv) > 5:
                misc_cost = safe_int(rv[5], 0)

        for r_i in range(5, min(17, len(fvals))):
            rv = fvals[r_i]
            if len(rv) >= 8 and (rv[1].strip() != "" or safe_int(rv[2]) > 0 or safe_int(rv[3]) > 0 or safe_int(rv[4]) > 0):
                all_months_rows.append([
                    rv[0], rv[1],
                    f"{safe_int(rv[2]):,}", f"{safe_int(rv[3]):,}",
                    f"{safe_int(rv[4]):,}", f"{safe_int(rv[5]):,}",
                    f"{safe_int(rv[6]):+,}", f"{safe_int(rv[7]):,}"
                ])

    if ws_dues is not None:
        dvals = ws_dues.get_all_values()
        if len(dvals) > 1 and len(dvals[1]) > 2:
            due_std = safe_int(dvals[1][2], 15000) or 15000
        
        col_idx = 3 + month_num  # 1月在 E欄 (index 4)
        calc_month_dues = 0
        for r_i in range(4, len(dvals)):
            rv = dvals[r_i]
            if len(rv) > 1 and rv[0].strip().isdigit():
                no_i = int(rv[0].strip())
                nm = rv[1].strip()
                req_amt = safe_int(rv[2], due_std) if len(rv) > 2 else due_std
                curr_paid = safe_int(rv[col_idx], 0) if len(rv) > col_idx else 0
                prev_paid = sum(safe_int(rv[3 + m], 0) for m in range(1, 13) if m != month_num and len(rv) > (3 + m))
                tot_paid = prev_paid + curr_paid
                owe_amt = max(0, req_amt - tot_paid)
                status_txt = rv[17].strip() if len(rv) > 17 and rv[17].strip() else ("已繳清" if owe_amt <= 0 else ("部分繳納" if tot_paid > 0 else "未繳"))
                note_txt = rv[18].strip() if len(rv) > 18 else ""

                calc_month_dues += curr_paid
                dues_records.append({
                    "編號": no_i,
                    "會員姓名": nm,
                    "應繳會費": req_amt,
                    "他月已繳": prev_paid,
                    "本月繳納金額": curr_paid,
                    "備註": note_txt
                })
                dues_status_rows.append([no_i, nm, req_amt, tot_paid, owe_amt, status_txt, note_txt])

        if dues_income == 0 and calc_month_dues > 0:
            dues_income = calc_month_dues
    else:
        for no_i, nm in mem_list:
            dues_records.append({
                "編號": no_i,
                "會員姓名": nm,
                "應繳會費": due_std,
                "他月已繳": 0,
                "本月繳納金額": 0,
                "備註": ""
            })

    return {
        "has_fin_tab": ws_fin is not None,
        "has_dues_tab": ws_dues is not None,
        "init_bal": init_bal,
        "prev_bal": prev_bal,
        "dues_income": dues_income,
        "prize": prize_cost,
        "dining": dining_cost,
        "misc": misc_cost,
        "due_std": due_std,
        "dues_records": dues_records,
        "dues_status_rows": dues_status_rows,
        "all_months_rows": all_months_rows
    }

def generate_score_award_pdf(month_label, participants, members, winners_list, total_prize):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    font_path = get_cjk_font_path()
    if font_path:
        pdf.add_font("NotoSans", "", font_path)
        fname = "NotoSans"
    else:
        fname = "Helvetica"

    pdf.set_font(fname, size=15)
    pdf.set_fill_color(27, 67, 50)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 11, f"捷寶建築高爾夫球隊 第17屆【{month_label}】成績總計與頒獎名單", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)
    pdf.ln(3)

    pdf.set_text_color(27, 67, 50)
    pdf.set_font(fname, size=11)
    pdf.cell(0, 7, "一、 本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT")

    pdf.set_fill_color(216, 243, 220)
    pdf.set_text_color(0, 0, 0)
    pdf.set_font(fname, size=9)
    col_w1 = [45, 65, 35, 45]
    headers1 = ["獎項名稱", "獲獎會員", "獎金金額", "備註說明"]
    for w, h in zip(col_w1, headers1):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    active_winners = [(aw, wn, pr) for aw, wn, pr in winners_list if wn]
    if not active_winners:
        pdf.cell(sum(col_w1), 6.5, "尚無獲獎紀錄", border=1, align="C")
        pdf.ln()
    else:
        for aw, wn, pr in active_winners:
            note = "差點>=15順延" if "BB" in aw else ""
            pdf.cell(col_w1[0], 6, aw, border=1, align="C")
            pdf.cell(col_w1[1], 6, wn, border=1, align="C")
            pdf.cell(col_w1[2], 6, f"{pr:,} 元", border=1, align="R")
            pdf.cell(col_w1[3], 6, note, border=1, align="C")
            pdf.ln()

    pdf.set_fill_color(255, 243, 205)
    pdf.cell(col_w1[0] + col_w1[1], 7, "本月實支獎金總計", border=1, align="R", fill=True)
    pdf.cell(col_w1[2], 7, f"{total_prize:,} 元", border=1, align="R", fill=True)
    pdf.cell(col_w1[3], 7, "", border=1, fill=True)
    pdf.ln(6)

    pdf.set_text_color(27, 67, 50)
    pdf.set_font(fname, size=11)
    pdf.cell(0, 7, "二、 全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT")

    pdf.set_fill_color(216, 243, 220)
    pdf.set_text_color(0, 0, 0)
    pdf.set_font(fname, size=8.5)
    col_w3 = [14, 24, 18, 18, 18, 18, 22, 16, 21, 21]
    headers3 = ["名次", "會員姓名", "總桿", "原差點", "淨桿", "新差點", "差點異動", "博蒂", "累計博蒂", "連槓次數"]
    for w, h in zip(col_w3, headers3):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    p_dict = {p["name"]: p for p in participants}
    ordered_list = participants + [m for m in members if m["name"] not in p_dict]
    for item in ordered_list:
        if "rank" in item:
            diff = item["new_hcp"] - item["hcp"]
            diff_str = f"{diff:+d}" if diff != 0 else "-"
            b_str = str(item["birdie"]) if item["birdie"] > 0 else "-"
            tot_b = min(10, item["birdies_total"] + item["birdie"])
            ms = item.get("final_miss_streak", 0)
            row_cells = [
                str(item["rank"]), item["name"], str(item["gross"]), str(item["hcp"]),
                str(item["net"]), str(item["new_hcp"]), diff_str, b_str, str(tot_b), str(ms)
            ]
        else:
            row_cells = [
                "請假", item["name"], "-", str(item["hcp"]),
                "-", str(item["hcp"]), "-", "-", str(item["birdies_total"]), str(item["miss_streak"])
            ]
        for w, val in zip(col_w3, row_cells):
            pdf.cell(w, 5.8, val, border=1, align="C")
        pdf.ln()

    return bytes(pdf.output())

def generate_finance_pdf(month_label, fin_summary, all_months_rows=None, dues_status_rows=None):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    font_path = get_cjk_font_path()
    if font_path:
        pdf.add_font("NotoSans", "", font_path)
        fname = "NotoSans"
    else:
        fname = "Helvetica"

    pdf.set_font(fname, size=15)
    pdf.set_fill_color(27, 67, 50)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 11, f"捷寶建築高爾夫球隊 第17屆【{month_label}】財務收支結算報表", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)
    pdf.ln(4)

    pdf.set_text_color(27, 67, 50)
    pdf.set_font(fname, size=11)
    pdf.cell(0, 7, "一、 本次球敘各項花費與球隊結餘明細", new_x="LMARGIN", new_y="NEXT")

    pdf.set_fill_color(216, 243, 220)
    pdf.set_text_color(0, 0, 0)
    pdf.set_font(fname, size=9.5)
    col_w2 = [65, 45, 80]
    headers2 = ["收支項目", "金額 (新台幣)", "說明"]
    for w, h in zip(col_w2, headers2):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    fin_rows = [
        ("上期結轉餘額（含期初）", f"{fin_summary['prev_balance']:,} 元", "截至上個月之累計結餘"),
        ("收入：本月會費入帳", f"+ {fin_summary['dues_income']:,} 元", fin_summary["dues_note"]),
        ("支出(1)：球敘獎金", f"- {fin_summary['prize_cost']:,} 元", fin_summary["prize_note"]),
        ("支出(2)：球敘餐飲", f"- {fin_summary['dining_cost']:,} 元", "本次球敘晚宴與餐飲費用"),
        ("支出(3)：球敘雜支", f"- {fin_summary['misc_cost']:,} 元", "桿弟/旗幟/雜項支出"),
        ("本月各項花費合計", f"- {fin_summary['total_expense']:,} 元", "支出(1) + 支出(2) + 支出(3)"),
        ("本月收支淨額", f"{fin_summary['net_change']:+,} 元", "本月會費收入 - 本月花費合計"),
    ]
    for item, amt, desc in fin_rows:
        pdf.cell(col_w2[0], 6.5, item, border=1, align="L")
        pdf.cell(col_w2[1], 6.5, amt, border=1, align="R")
        pdf.cell(col_w2[2], 6.5, desc, border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(255, 243, 205)
    pdf.cell(col_w2[0], 7.5, "結算後最新球隊總餘額", border=1, align="L", fill=True)
    pdf.cell(col_w2[1], 7.5, f"{fin_summary['new_balance']:,} 元", border=1, align="R", fill=True)
    pdf.cell(col_w2[2], 7.5, "結轉下個月使用", border=1, align="L", fill=True)
    pdf.ln(7)

    if all_months_rows:
        pdf.set_text_color(27, 67, 50)
        pdf.set_font(fname, size=11)
        pdf.cell(0, 7, "二、 第17屆（116年度）累計收支總覽", new_x="LMARGIN", new_y="NEXT")
        pdf.set_fill_color(216, 243, 220)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font(fname, size=8.5)
        cw = [16, 32, 24, 24, 24, 24, 22, 24]
        hs = ["月份", "場次名稱", "會費收入", "獎金支出", "餐敘支出", "雜支支出", "當月淨額", "累計結餘"]
        for w, h in zip(cw, hs):
            pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
        pdf.ln()
        for r in all_months_rows:
            for w, val in zip(cw, r):
                pdf.cell(w, 5.8, str(val), border=1, align="C" if w <= 32 else "R")
            pdf.ln()
        pdf.ln(6)

    if dues_status_rows:
        pdf.add_page()
        pdf.set_text_color(27, 67, 50)
        pdf.set_font(fname, size=11)
        pdf.cell(0, 7, "三、 第17屆會員繳納會費明細總表", new_x="LMARGIN", new_y="NEXT")
        pdf.set_fill_color(216, 243, 220)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font(fname, size=8.5)
        dcw = [14, 24, 26, 26, 26, 26, 48]
        dhs = ["編號", "會員姓名", "應繳會費", "累計已繳", "尚欠金額", "繳費狀態", "優惠/備註"]
        for w, h in zip(dcw, dhs):
            pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
        pdf.ln()
        for r in dues_status_rows:
            pdf.cell(dcw[0], 5.8, str(r[0]), border=1, align="C")
            pdf.cell(dcw[1], 5.8, str(r[1]), border=1, align="C")
            pdf.cell(dcw[2], 5.8, f"{r[2]:,}", border=1, align="R")
            pdf.cell(dcw[3], 5.8, f"{r[3]:,}", border=1, align="R")
            pdf.cell(dcw[4], 5.8, f"{r[4]:,}", border=1, align="R")
            pdf.cell(dcw[5], 5.8, str(r[5]), border=1, align="C")
            pdf.cell(dcw[6], 5.8, str(r[6]) if len(r) > 6 else "", border=1, align="C")
            pdf.ln()

    return bytes(pdf.output())

# ==============================================================================
# 介面分頁設計：第一階段（球場現場算成績與獎金）、第二階段（自動抓取並回填財務與會費）
# ==============================================================================
tab1, tab2 = st.tabs(["🏆 第一階段：球場現場成績統計與頒獎", "💰 第二階段：晚上回填財務與會費收支"])

with tab1:
    st.subheader("1️⃣ 上傳本月比賽照片（免傳 Excel！）")
    score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

    f_img_col1, f_img_col2, f_img_col3 = st.columns(3)
    with f_img_col1:
        flag_near1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    with f_img_col2:
        flag_near2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    with f_img_col3:
        flag_near3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

    if st.button("🚀 自動抓取雲端差點並開始 AI 判讀", type="primary"):
        if not api_key:
            st.error("❌ 缺少 Gemini API Key，請先在 Secrets 或左側設定。")
        elif not has_gsheet:
            st.error("❌ 尚未在 Secrets 設定 Google 試算表憑證（gcp_service_account 與 SHEET_URL）。")
        else:
            with st.spinner("正在從 Google 試算表讀取最新會員差點，並分區進行 AI 照片判讀..."):
                step = "連線 Google 試算表"
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url)
                    step = "讀取試算表第一個分頁資料"
                    ws_prev = sh.get_worksheet(0)
                    all_vals = ws_prev.get_all_values()

                    members = []
                    for idx in range(2, len(all_vals)):
                        row_vals = all_vals[idx]
                        no_str = row_vals[0].strip() if len(row_vals) > 0 else ""
                        name = row_vals[1].strip() if len(row_vals) > 1 else ""
                        if no_str.isdigit() and name:
                            new_hcp_val = row_vals[7].strip() if len(row_vals) > 7 else ""
                            old_hcp_val = row_vals[4].strip() if len(row_vals) > 4 else "0"
                            current_hcp = safe_int(new_hcp_val if new_hcp_val != "" else old_hcp_val, 0)

                            members.append({
                                "row": idx + 1,
                                "no": no_str,
                                "name": name,
                                "target": safe_int(row_vals[2] if len(row_vals) > 2 else "", 999),
                                "hcp": current_hcp,
                                "birth": safe_int(row_vals[18] if len(row_vals) > 18 else "", 1970),
                                "won_gross": safe_int(row_vals[20] if len(row_vals) > 20 else "", 0),
                                "birdies_total": safe_int(row_vals[21] if len(row_vals) > 21 else "", 0),
                                "miss_streak": safe_int(row_vals[22] if len(row_vals) > 22 else "", 0),
                                "won_improve": safe_int(row_vals[23] if len(row_vals) > 23 else "", 0),
                            })

                    if not members:
                        st.error("❌ 在試算表第一個分頁中找不到任何會員資料，請確認第一個分頁是否為例賽計分表。")
                        st.stop()

                    step = "呼叫 Google Gemini AI 判讀照片"
                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊統計官。現有 22 位正式會員名單為：{member_names}。
                    我已將上傳的照片依類別加上標籤（【成績單照片】、【近洞獎旗幟】、【二近洞獎旗幟】、【三近洞獎旗幟】）。
                    請嚴格依照照片標籤分類判讀，並回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，從【成績單照片】讀取，每筆包含 name(務必與上述 22 位會員名單完全一致的繁體中文姓名，不在名單內則標記 is_guest:true), gross(18洞總桿整數), birdie(隻數), eagle(隻數), hole_in_one(隻數)。
                    2. near_pins: 物件，包含 near_1(從【近洞獎旗幟】讀取，最多4名), near_2(從【二近洞獎旗幟】讀取，最多2名), near_3(從【三近洞獎旗幟】讀取，最多2名)。
                       【旗幟判讀極重要規則】：
                       - 旗面上方舊的簽名會被橫線劃掉，**最下面（最底端）未被劃掉的簽名**才是最終獲獎者！
                       - 請忽略被劃掉的名字，只抓取最底端未被劃掉的獲獎者，並比對上述 22 位正式會員名單確保姓名用字正確；若字跡實在無法辨識請寫 "待確認:猜測名字"。
                    3. warnings: 陣列，列出缺半場(OUT/IN)或字跡潦草需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":83,"birdie":1,"eagle":0,"hole_in_one":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    """
                    contents = [prompt]
                    if score_imgs:
                        contents.append("以下為【成績單照片】：")
                        for img_file in score_imgs:
                            contents.append(resize_image_for_api(img_file))
                    if flag_near1_imgs:
                        contents.append("以下為【近洞獎旗幟】照片：")
                        for img_file in flag_near1_imgs:
                            contents.append(resize_image_for_api(img_file))
                    if flag_near2_imgs:
                        contents.append("以下為【二近洞獎旗幟】照片：")
                        for img_file in flag_near2_imgs:
                            contents.append(resize_image_for_api(img_file))
                    if flag_near3_imgs:
                        contents.append("以下為【三近洞獎旗幟】照片：")
                        for img_file in flag_near3_imgs:
                            contents.append(resize_image_for_api(img_file))

                    res = None
                    last_err = None
                    for model_name in ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-2.5-pro"]:
                        try:
                            res = client.models.generate_content(model=model_name, contents=contents)
                            break
                        except errors.ClientError as ce:
                            last_err = ce
                            if "429" in str(ce) or "RESOURCE_EXHAUSTED" in str(ce) or "404" in str(ce):
                                continue
                            else:
                                raise ce

                    if res is None:
                        raise last_err

                    step = "解析 AI 回傳資料"
                    raw_text = res.text.strip()
                    if raw_text.startswith("```json"):
                        raw_text = raw_text[7:]
                    elif raw_text.startswith("```"):
                        raw_text = raw_text[3:]
                    if raw_text.endswith("```"):
                        raw_text = raw_text[:-3]

                    st.session_state["ai_data"] = json.loads(raw_text.strip())
                    st.session_state["members"] = members
                    st.success(f"✅ 已從雲端讀取 {len(members)} 位會員最新差點，並完成分區 AI 照片判讀！")

                except Exception as e:
                    st.error(f"❌ 在【{step}】階段發生錯誤：{type(e).__name__} - {str(e)}")
                    with st.expander("點此查看詳細錯誤追蹤"):
                        st.code(traceback.format_exc())

    if "ai_data" in st.session_state:
        data = st.session_state["ai_data"]
        members = st.session_state["members"]

        if data.get("warnings"):
            for w in data["warnings"]:
                st.warning(f"⚠️ AI 提醒：{w}")

        st.subheader("2️⃣ 核對與微調 AI 辨識結果")
        edited_scores = st.data_editor(data["scores"], num_rows="dynamic", use_container_width=True)

        n_col1, n_col2, n_col3 = st.columns(3)
        with n_col1:
            near1_str = st.text_input("近洞獎（4名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_1", [])))
        with n_col2:
            near2_str = st.text_input("二近洞獎（2名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_2", [])))
        with n_col3:
            near3_str = st.text_input("三近洞獎（2名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單（寫入雲端）", type="primary"):
            with st.spinner("正在結算成績、計算獎金並寫入 Google 試算表..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url)
                    ws_prev = sh.get_worksheet(0)

                    if month_label in [w.title for w in sh.worksheets()]:
                        ws = sh.worksheet(month_label)
                    else:
                        ws = ws_prev.duplicate(insert_sheet_index=0, new_sheet_name=month_label)

                    score_map = {str(s.get("name", "")).strip(): s for s in edited_scores if not s.get("is_guest")}

                    participants = []
                    for m in members:
                        sc = score_map.get(m["name"])
                        if sc and sc.get("gross"):
                            gross = int(sc["gross"])
                            net = gross - m["hcp"]
                            participants.append({
                                **m,
                                "gross": gross,
                                "net": net,
                                "birdie": int(sc.get("birdie", 0) or 0),
                                "eagle": int(sc.get("eagle", 0) or 0),
                                "hio": int(sc.get("hole_in_one", 0) or 0)
                            })

                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    def calc_new_hcp(p):
                        h = p["hcp"]
                        rk = p["rank"]
                        net = p["net"]
                        deduct = 0
                        if h <= 9:
                            deduct += {1: 1, 2: 0, 3: 0}.get(rk, 0) + (max(0, 72 - net) * 0.25)
                        elif h <= 18:
                            deduct += {1: 2, 2: 1, 3: 0}.get(rk, 0) + (max(0, 72 - net) * (1 / 3))
                        elif h <= 27:
                            deduct += {1: 3, 2: 2, 3: 1}.get(rk, 0) + (max(0, 72 - net) * 0.5)
                        else:
                            deduct += {1: 4, 2: 3, 3: 2}.get(rk, 0) + (max(0, 72 - net) * 1.0)
                        deduct = min(10, round(deduct))
                        return max(0, h - deduct)

                    for p in participants:
                        p["new_hcp"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    if gross_champ:
                        winners_list.append(("總桿冠軍", gross_champ, 800))
                        won_names.add(gross_champ)

                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        w = next((p["name"] for p in participants if p["rank"] == rk), "")
                        winners_list.append((title, w, prize))
                        if w:
                            won_names.add(w)

                    w7 = next((p["name"] for p in participants if p["rank"] == 7), "")
                    winners_list.append(("幸運獎7", w7, 200))
                    if w7:
                        won_names.add(w7)

                    bb_winner = ""
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                break
                    winners_list.append(("BB獎", bb_winner, 500))
                    if bb_winner:
                        won_names.add(bb_winner)

                    def split_names(raw_s):
                        return [x.strip() for x in str(raw_s).replace("，", ",").replace("、", ",").split(",") if x.strip()]

                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200))
                        if w:
                            won_names.add(w)

                    birdie_winners = []
                    for p in participants:
                        avail = max(0, 10 - p["birdies_total"])
                        cnt = min(p["birdie"], avail)
                        for _ in range(cnt):
                            birdie_winners.append(p["name"])
                            won_names.add(p["name"])
                    for i in range(max(3, len(birdie_winners))):
                        w = birdie_winners[i] if i < len(birdie_winners) else ""
                        winners_list.append(("博蒂獎", w, 300))

                    for j_rk in [5, 10, 15, 20]:
                        if j_rk == 20 and len(participants) < 20:
                            continue
                        w = next((p["name"] for p in participants if p["rank"] == j_rk), "")
                        winners_list.append((f"跳獎{j_rk}", w, 200))
                        if w:
                            won_names.add(w)

                    energy_winners = []
                    for p in participants:
                        if p["name"] not in won_names and p["miss_streak"] >= 2:
                            energy_winners.append(p["name"])
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300))
                    else:
                        winners_list.append(("能量獎", "", 300))

                    imp_winners = [p["name"] for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for iw in imp_winners:
                            winners_list.append(("進步獎", iw, 1000))
                            won_names.add(iw)
                    else:
                        winners_list.append(("進步獎", "", 1000))

                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000))

                    updates = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表"]]}]
                    p_dict = {p["name"]: p for p in participants}
                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            won_g = 1 if m["name"] == gross_champ else m["won_gross"]
                            new_b = min(10, m["birdies_total"] + p["birdie"])
                            new_ms = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            p["final_miss_streak"] = new_ms
                            won_i = 1 if m["name"] in imp_winners else m["won_improve"]
                            updates.append({"range": f"D{r}:H{r}", "values": [[p["gross"], p["hcp"], p["net"], p["rank"], p["new_hcp"]]]})
                            updates.append({"range": f"K{r}", "values": [[p["birdie"] if p["birdie"] > 0 else ""]]})
                            updates.append({"range": f"U{r}:X{r}", "values": [[won_g, new_b, new_ms, won_i]]})
                        else:
                            updates.append({"range": f"D{r}:H{r}", "values": [["", m["hcp"], "", "", m["hcp"]]]})
                            updates.append({"range": f"K{r}", "values": [[""]]})

                    auto_prize_paid = sum(pr for _, w, pr in winners_list if w)

                    for idx, (aw_name, w_name, pr) in enumerate(winners_list):
                        r = 3 + idx
                        updates.append({"range": f"M{r}:Q{r}", "values": [[aw_name, w_name, "", pr, pr if w_name else ""]]})

                    ws.batch_update(updates, value_input_option="USER_ENTERED")

                    if next_tab_preview:
                        if next_tab_preview in [w.title for w in sh.worksheets()]:
                            ws_next = sh.worksheet(next_tab_preview)
                        else:
                            ws_next = ws.duplicate(insert_sheet_index=0, new_sheet_name=next_tab_preview)
                        
                        next_updates = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{next_tab_preview}例賽計分表"]]}]
                        for m in members:
                            r = m["row"]
                            p = p_dict.get(m["name"])
                            next_hcp = p["new_hcp"] if p else m["hcp"]
                            next_updates.append({"range": f"D{r}:H{r}", "values": [["", next_hcp, "", "", ""]]})
                            next_updates.append({"range": f"K{r}", "values": [[""]]})
                        for idx in range(len(winners_list)):
                            r = 3 + idx
                            next_updates.append({"range": f"N{r}", "values": [[""]]})
                            next_updates.append({"range": f"Q{r}", "values": [[""]]})
                        ws_next.batch_update(next_updates, value_input_option="USER_ENTERED")

                    st.session_state["last_auto_prize"] = auto_prize_paid
                    ws_fin = find_worksheet_fuzzy(sh, ["會費收支", "收支明細"])
                    if ws_fin is not None:
                        fin_row = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{fin_row}", "values": [[month_label]]},
                            {"range": f"D{fin_row}", "values": [[auto_prize_paid]]}
                        ], value_input_option="USER_ENTERED")

                    # 清除快取讓第二階段自動重新抓最新財務資料
                    st.session_state.pop("fin_loaded", None)

                    msg_extra = f"，並已自動預建下月分頁【{next_tab_preview}】！" if next_tab_preview else "！"
                    st.success(f"🎉 成績與獎金已結算並寫回雲端試算表（分頁：{month_label}）{msg_extra} 本月實支獎金總計：**{auto_prize_paid:,} 元**（晚上結帳後切換至上方『第二階段』分頁，系統會自動帶出雲端財務與獎金數據）。")

                    line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 頒獎公告】🏆\n"
                    for aw_name, w_name, pr in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr}元）\n"
                    line_msg += f"👉 本月實支獎金總計：{auto_prize_paid:,} 元\n"
                    line_msg += "\n📉【下月差點異動】\n"
                    for p in participants:
                        if p["new_hcp"] != p["hcp"]:
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}\n"
                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 差點 {p['hcp']} / 淨桿 {p['net']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組（現場頒獎與成績公告）：", value=line_msg, height=300)

                    score_pdf_bytes = generate_score_award_pdf(month_label, participants, members, winners_list, auto_prize_paid)
                    st.download_button(
                        "📥 下載《成績總計與頒獎名單》PDF（現場公告用）",
                        data=score_pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_成績與頒獎名單.pdf",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"❌ 寫入 Google 試算表時發生錯誤：{type(e).__name__} - {str(e)}")
                    with st.expander("點此查看詳細錯誤追蹤"):
                        st.code(traceback.format_exc())

# ==============================================================================
# 第二階段：自動抓取雲端試算表財務與會費資料，無需手動重新載入即可回填並下載 PDF！
# ==============================================================================
with tab2:
    st.subheader(f"💰 【{month_label}】晚宴結帳後財務與會費結算")

    # 自動讀取雲端資料庫（只要切換月份或首次打開頁面即自動抓取，不需額外按鈕）
    cache_key = f"fin_data_m{month_num}"
    if has_gsheet and (cache_key not in st.session_state or st.button("🔄 重新同步雲端最新數據", key="refresh_fin_btn")):
        with st.spinner("正在自動從雲端資料庫抓取期初餘額、會費入帳與白天結算獎金..."):
            try:
                gc = get_gspread_client()
                sh = gc.open_by_url(sheet_url)
                fetched = fetch_cloud_finance_data(sh, month_num)
                if st.session_state.get("last_auto_prize", 0) > 0 and fetched["prize"] == 0:
                    fetched["prize"] = st.session_state["last_auto_prize"]
                st.session_state[cache_key] = fetched
            except Exception as e:
                st.error(f"❌ 自動讀取雲端財務資料失敗：{str(e)}")

    fl = st.session_state.get(cache_key)
    if fl:
        if fl["has_fin_tab"] and fl["has_dues_tab"]:
            st.success(f"✅ 已自動抓取雲端資料庫數據：上期結轉餘額 **{fl['prev_bal']:,} 元**、本月會費入帳 **{fl['dues_income']:,} 元**、球敘獎金 **{fl['prize']:,} 元**")
        else:
            st.warning("⚠️ 雲端試算表尚未建立財務工作表，下方填寫完成後按儲存將自動為您建立。")

        st.markdown("#### 1. 帳戶餘額與會費標準（已自動抓取雲端資料）")
        b_col1, b_col2 = st.columns(2)
        with b_col1:
            bal_label = "第17屆 期初結轉餘額（第16屆移交金額）" if month_num == 1 else f"上期結轉餘額（截至 {month_num-1} 月底）"
            prev_balance_input = st.number_input(bal_label, value=int(fl["prev_bal"]), step=1000, key=f"prev_bal_{month_num}")
        with b_col2:
            due_std_input = st.number_input("一般會員年度會費標準（元）", min_value=0, value=int(fl["due_std"]), step=1000, key=f"due_std_{month_num}")

        st.markdown("#### 2. 本次球敘各項花費輸入（晚上回填餐敘與雜支）")
        e_col1, e_col2, e_col3 = st.columns(3)
        with e_col1:
            dining_cost = st.number_input("(1) 餐敘金額", min_value=0, value=int(fl["dining"]), step=100, key=f"dining_{month_num}")
        with e_col2:
            misc_cost = st.number_input("(2) 雜支金額", min_value=0, value=int(fl["misc"]), step=100, key=f"misc_{month_num}")
        with e_col3:
            prize_cost_input = st.number_input("(3) 獎金金額（已自動抓取）", min_value=0, value=int(fl["prize"]), step=100, key=f"prize_{month_num}")

        st.markdown("#### 3. 本月會員繳納會費明細（已自動從雲端『會員繳納會費表』帶出，可直接微調）")
        if fl["dues_records"]:
            edited_dues = st.data_editor(
                fl["dues_records"],
                column_config={
                    "編號": st.column_config.NumberColumn(disabled=True),
                    "會員姓名": st.column_config.TextColumn(disabled=True),
                    "應繳會費": st.column_config.NumberColumn(disabled=True),
                    "他月已繳": st.column_config.NumberColumn(disabled=True),
                    "本月繳納金額": st.column_config.NumberColumn(min_value=0, step=1000),
                    "備註": st.column_config.TextColumn(disabled=True)
                },
                hide_index=True,
                use_container_width=True,
                key=f"dues_editor_{month_num}"
            )
            manual_dues_total = sum(safe_int(r.get("本月繳納金額"), 0) for r in edited_dues)
        else:
            edited_dues = []
            manual_dues_total = st.number_input("本月實收會費總額（元）", min_value=0, value=int(fl["dues_income"]), step=1000)

        st.caption(f"💡 本月實收會費合計：**{manual_dues_total:,} 元**")

        if st.button("💾 寫回雲端資料庫並產出當期財務報表 PDF", type="primary"):
            with st.spinner("正在將最新數據寫回雲端資料庫並產出當期財務 PDF..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url)

                    ws_first = sh.get_worksheet(0)
                    first_vals = ws_first.get_all_values()
                    mem_list = []
                    for idx in range(2, len(first_vals)):
                        rv = first_vals[idx]
                        if len(rv) > 1 and rv[0].strip().isdigit() and rv[1].strip():
                            mem_list.append((int(rv[0].strip()), rv[1].strip()))

                    ws_fin = find_worksheet_fuzzy(sh, ["會費收支", "收支明細"])
                    if ws_fin is None:
                        ws_fin = sh.add_worksheet(title="第17屆會費收支明細表", rows=25, cols=10)
                        init_fin_rows = [
                            ["捷寶建築高爾夫球隊 第17屆（116年度）會費收支明細表"],
                            ["由網頁系統自動建立與維護"],
                            [],
                            ["月份", "球敘場次/名稱", "收入：會員會費", "支出(1)：球敘獎金", "支出(2)：球敘餐飲", "支出(3)：球敘雜支", "當月收支淨額", "累計結餘", "備註"],
                            ["期初", "期初結轉餘額（第16屆移交）", "", "", "", "", "", prev_balance_input, ""]
                        ]
                        dues_cols = ["E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P"]
                        for m in range(1, 13):
                            r = 5 + m
                            dc = dues_cols[m - 1]
                            init_fin_rows.append([
                                f"{m}月", "", f"=SUM('會員繳納會費表'!{dc}5:{dc}{4+len(mem_list)})",
                                0, 0, 0, f"=C{r}-SUM(D{r}:F{r})", f"=H{r-1}+G{r}", ""
                            ])
                        init_fin_rows.append(["合計", "第17屆全年度收支總計", "=SUM(C6:C17)", "=SUM(D6:D17)", "=SUM(E6:E17)", "=SUM(F6:F17)", "=SUM(G6:G17)", "=H17", ""])
                        ws_fin.update("A1", init_fin_rows, value_input_option="USER_ENTERED")

                    ws_dues = find_worksheet_fuzzy(sh, ["繳納會費", "會費表"])
                    if ws_dues is None:
                        ws_dues = sh.add_worksheet(title="會員繳納會費表", rows=35, cols=20)
                        init_dues_rows = [
                            ["捷寶建築高爾夫球隊 第17屆（116年度）會員繳納會費明細表"],
                            ["年度會費標準：", "", due_std_input],
                            [],
                            ["編號", "會員姓名", "應繳會費", "已繳合計", "1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "尚欠金額", "繳費狀態", "備註"]
                        ]
                        for idx, (no_i, nm) in enumerate(mem_list):
                            r = 5 + idx
                            init_dues_rows.append([
                                no_i, nm, "=$C$2", f"=SUM(E{r}:P{r})",
                                "", "", "", "", "", "", "", "", "", "", "", "",
                                f"=C{r}-D{r}", f'=IF(Q{r}<=0,"已繳清",IF(D{r}>0,"部分繳納","未繳"))', ""
                            ])
                        ws_dues.update("A1", init_dues_rows, value_input_option="USER_ENTERED")

                    # 寫回會費繳納金額（保留各會員原有優待應繳額 C 欄不動，只更新 C2 與當月實繳欄位）
                    dues_updates = [{"range": "C2", "values": [[due_std_input]]}]
                    col_letter = chr(ord("E") + month_num - 1)
                    if edited_dues:
                        for idx, row_obj in enumerate(edited_dues):
                            r = 5 + idx
                            val = safe_int(row_obj.get("本月繳納金額"), 0)
                            dues_updates.append({"range": f"{col_letter}{r}", "values": [[val if val > 0 else ""]]})
                    ws_dues.batch_update(dues_updates, value_input_option="USER_ENTERED")

                    # 寫回收支明細表（保留 C 欄自動加總公式，寫入 B 欄場次與 D:F 欄支出）
                    fin_row = 5 + month_num
                    fin_updates = [
                        {"range": f"B{fin_row}", "values": [[month_label]]},
                        {"range": f"D{fin_row}:F{fin_row}", "values": [[prize_cost_input, dining_cost, misc_cost]]}
                    ]
                    if month_num == 1:
                        fin_updates.append({"range": "H5", "values": [[prev_balance_input]]})
                    ws_fin.batch_update(fin_updates, value_input_option="USER_ENTERED")

                    # 寫回後重新抓取最新計算結果以產出精準 PDF
                    latest_fl = fetch_cloud_finance_data(sh, month_num)
                    st.session_state[cache_key] = latest_fl

                    total_expense = dining_cost + misc_cost + prize_cost_input
                    net_change = manual_dues_total - total_expense
                    new_balance = prev_balance_input + net_change

                    fin_summary = {
                        "prev_balance": prev_balance_input,
                        "dues_income": manual_dues_total,
                        "dues_note": "依雲端會員繳納會費表自動加總",
                        "prize_cost": prize_cost_input,
                        "prize_note": "依白天得獎名單結算總額",
                        "dining_cost": dining_cost,
                        "misc_cost": misc_cost,
                        "total_expense": total_expense,
                        "net_change": net_change,
                        "new_balance": new_balance,
                    }

                    st.success(f"✅ 已成功寫回雲端試算表，並生成【{month_label}】當期財務與會費報告！")

                    m1, m2, m3, m4, m5, m6 = st.columns(6)
                    m1.metric("上期結轉餘額", f"{prev_balance_input:,} 元")
                    m2.metric("本月會費入帳", f"+{manual_dues_total:,} 元")
                    m3.metric("(1) 餐敘金額", f"-{dining_cost:,} 元")
                    m4.metric("(2) 雜支金額", f"-{misc_cost:,} 元")
                    m5.metric("(3) 獎金金額", f"-{prize_cost_input:,} 元")
                    m6.metric("結算後最新餘額", f"{new_balance:,} 元", delta=f"{net_change:+,} 元")

                    fin_line_msg = f"💰【捷寶建築高爾夫球隊 {month_label} 財務收支結算公告】💰\n"
                    fin_line_msg += f"• 上期結轉餘額：{prev_balance_input:,} 元\n"
                    fin_line_msg += f"• 本月會費入帳：+{manual_dues_total:,} 元\n"
                    fin_line_msg += f"• (1) 餐敘金額：-{dining_cost:,} 元\n"
                    fin_line_msg += f"• (2) 雜支金額：-{misc_cost:,} 元\n"
                    fin_line_msg += f"• (3) 獎金金額：-{prize_cost_input:,} 元\n"
                    fin_line_msg += f"• 本月花費合計：-{total_expense:,} 元\n"
                    fin_line_msg += f"👉 結算後最新球隊總餘額：{new_balance:,} 元\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組（財務公開透明公告）：", value=fin_line_msg, height=220)

                    fin_pdf_bytes = generate_finance_pdf(
                        month_label,
                        fin_summary,
                        latest_fl["all_months_rows"],
                        latest_fl["dues_status_rows"]
                    )
                    st.download_button(
                        "📥 下載《當期財務收支與會員繳費明細》PDF",
                        data=fin_pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_財務收支報表.pdf",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"❌ 寫入財務收支時發生錯誤：{type(e).__name__} - {str(e)}")
                    with st.expander("點此查看詳細錯誤追蹤"):
                        st.code(traceback.format_exc())
