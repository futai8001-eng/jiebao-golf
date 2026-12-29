import streamlit as st
import openpyxl
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, re
from datetime import datetime

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

CHINESE_NUMS = {1:"一", 2:"二", 3:"三", 4:"四", 5:"五", 6:"六", 7:"七", 8:"八", 9:"九", 10:"十", 11:"十一", 12:"十二"}

# 讀取 Secrets
default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
default_sheet_url = st.secrets.get("SHEET_URL", "") if hasattr(st, "secrets") else ""
has_gcp_creds = hasattr(st, "secrets") and "gcp_service_account" in st.secrets

def get_gspread_client():
    creds_dict = dict(st.secrets["gcp_service_account"])
    if "private_key" in creds_dict:
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
    if creds_dict.get("token_uri", "").startswith("https://googleapis.com") or "/token" not in creds_dict.get("token_uri", ""):
        creds_dict["token_uri"] = "https://oauth2.googleapis.com/token"
    if creds_dict.get("auth_uri", "") == "https://accounts.google.com":
        creds_dict["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    if creds_dict.get("auth_provider_x509_cert_url", "") == "https://www.googleapis.com":
        creds_dict["auth_provider_x509_cert_url"] = "https://www.googleapis.com/oauth2/v1/certs"
    proj_id = creds_dict.get("project_id", "")
    if proj_id and ("https://" in creds_dict.get("client_email", "") or "gserviceaccount.com" not in creds_dict.get("client_email", "")):
        creds_dict["client_email"] = f"golf-bot@{proj_id}.iam.gserviceaccount.com"
    if proj_id and ("https://www.googleapis.com" == creds_dict.get("client_x509_cert_url", "") or not creds_dict.get("client_x509_cert_url")):
        creds_dict["client_x509_cert_url"] = f"https://www.googleapis.com/robot/v1/metadata/x509/golf-bot%40{proj_id}.iam.gserviceaccount.com"

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

def safe_int(val, default=0):
    if val is None or val == "":
        return default
    try:
        cleaned = re.sub(r"[^\d\-]", "", str(val))
        return int(cleaned) if cleaned else default
    except Exception:
        return default

def round_half_up(n):
    return int(n + 0.5)

with st.sidebar:
    st.header("⚙️ 雲端連線與賽程設定")
    if default_key:
        st.success("✅ AI 辨識金鑰已自動載入")
        api_key = default_key
    else:
        api_key = st.text_input("Google Gemini API Key", type="password")

    if has_gcp_creds and default_sheet_url:
        st.success("✅ Google 試算表已自動連線")
        sheet_url = default_sheet_url
        st.link_button("📊 開啟雲端總試算表", sheet_url, use_container_width=True)
    else:
        sheet_url = st.text_input("Google 試算表網址", value=default_sheet_url)

    st.divider()
    st.subheader("📅 本次例賽設定")
    month_num = st.number_input("本次月份數字（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興", placeholder="例如：再興、美麗華、揚昇")
    month_label = f"{CHINESE_NUMS.get(month_num, str(month_num))}月{course_name.strip()}"
    st.caption(f"📌 本次分頁名稱：**`{month_label}`**")

    st.divider()
    st.subheader("⏭️ 預約下個月賽程")
    next_course_name = st.text_input("下個月球場名稱（結算時自動預建分頁）", value="", placeholder="例如：美麗華、揚昇（留空則不預建）")
    next_month_num = 1 if month_num == 12 else month_num + 1
    next_month_label = f"{CHINESE_NUMS.get(next_month_num, str(next_month_num))}月{next_course_name.strip()}" if next_course_name.strip() else ""
    if next_month_label:
        st.caption(f"🆕 結算後將自動建立：**`{next_month_label}`**")

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def split_names(raw_str):
    if not raw_str:
        return []
    parts = re.split(r"[,，、\s]+", raw_str.strip())
    return [p.strip() for p in parts if p.strip()]

def generate_stage1_pdf(month_label, winners_list, total_prize_paid, participants, absent_members):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
    has_cjk = os.path.exists(font_path)
    if has_cjk:
        pdf.add_font("NotoSans", "", font_path)
        pdf.set_font("NotoSans", size=15)
    else:
        pdf.set_font("Helvetica", size=15)

    pdf.set_fill_color(26, 67, 78)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 12, f"捷寶建築高爾夫球隊 第17屆【{month_label}】成績總計與頒獎名單", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)

    pdf.set_text_color(60, 60, 60)
    if has_cjk:
        pdf.set_font("NotoSans", size=8.5)
    pdf.cell(0, 6, f"製表時間：{datetime.now().strftime('%Y-%m-%d %H:%M')} ｜ 參賽人數：{len(participants)} 人 ｜ 請假：{len(absent_members)} 人", new_x="LMARGIN", new_y="NEXT", align="R")
    pdf.ln(1)

    # 一、得獎名單明細表
    pdf.set_text_color(26, 67, 78)
    if has_cjk:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 7, "一、本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT")

    if has_cjk:
        pdf.set_font("NotoSans", size=8.5)
    pdf.set_fill_color(230, 238, 240)
    pdf.set_text_color(0, 0, 0)
    w_cols = [35, 35, 25, 95]
    headers_aw = ["獎項名稱", "獲獎會員", "獎金(元)", "獲獎依據 / 資格備註"]
    for w, h in zip(w_cols, headers_aw):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    for aw_name, w_name, pr, note in winners_list:
        pdf.cell(w_cols[0], 6, aw_name, border=1, align="C")
        pdf.cell(w_cols[1], 6, w_name if w_name else "（從缺）", border=1, align="C")
        pdf.cell(w_cols[2], 6, f"{pr:,}" if w_name else "0", border=1, align="R")
        pdf.cell(w_cols[3], 6, note, border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(245, 247, 248)
    pdf.cell(w_cols[0] + w_cols[1], 6.5, "本月實支獎金總計", border=1, align="C", fill=True)
    pdf.cell(w_cols[2], 6.5, f"{total_prize_paid:,}", border=1, align="R", fill=True)
    pdf.cell(w_cols[3], 6.5, "已自動寫入雲端資料庫（留待晚上財務結算）", border=1, align="L", fill=True)
    pdf.ln(6)

    # 二、全體會員成績總計與差點異動表
    pdf.set_text_color(26, 67, 78)
    if has_cjk:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 7, "二、全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT")

    if has_cjk:
        pdf.set_font("NotoSans", size=8)
    pdf.set_fill_color(230, 238, 240)
    pdf.set_text_color(0, 0, 0)
    sc_cols = [14, 24, 18, 18, 18, 18, 22, 18, 20, 20]
    sc_headers = ["名次", "會員姓名", "總桿", "原差點", "淨桿", "新差點", "差點異動", "本月博蒂", "累計博蒂", "連槓次數"]
    for w, h in zip(sc_cols, sc_headers):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    for p in participants:
        diff = p["new_hcp"] - p["hcp"]
        diff_str = f"{diff:+d}" if diff != 0 else "0"
        row_vals = [
            str(p["rank"]), p["name"], str(p["gross"]), str(p["hcp"]),
            str(p["net"]), str(p["new_hcp"]), diff_str,
            str(p["birdie"]), str(p["new_birdies_total"]), str(p["new_miss_streak"])
        ]
        for w, val in zip(sc_cols, row_vals):
            pdf.cell(w, 5.5, val, border=1, align="C")
        pdf.ln()

    for m in absent_members:
        row_vals = [
            "請假", m["name"], "-", str(m["hcp"]), "-", str(m["hcp"]),
            "0", "-", str(m["birdies_total"]), str(m["miss_streak"])
        ]
        for w, val in zip(sc_cols, row_vals):
            pdf.cell(w, 5.5, val, border=1, align="C")
        pdf.ln()

    return bytes(pdf.output())

def generate_stage2_pdf(month_label, prev_bal, dues_income, prize_cost, dining_cost, misc_cost, net_change, new_bal, all_months_rows):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
    has_cjk = os.path.exists(font_path)
    if has_cjk:
        pdf.add_font("NotoSans", "", font_path)
        pdf.set_font("NotoSans", size=15)
    else:
        pdf.set_font("Helvetica", size=15)

    pdf.set_fill_color(26, 67, 78)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 12, f"捷寶建築高爾夫球隊 第17屆【{month_label}】財務收支與結餘報表", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)

    pdf.set_text_color(60, 60, 60)
    if has_cjk:
        pdf.set_font("NotoSans", size=8.5)
    pdf.cell(0, 6, f"製表時間：{datetime.now().strftime('%Y-%m-%d %H:%M')}", new_x="LMARGIN", new_y="NEXT", align="R")
    pdf.ln(2)

    # 一、本期花費結餘明細表
    pdf.set_text_color(26, 67, 78)
    if has_cjk:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 7, "一、本期花費結餘明細", new_x="LMARGIN", new_y="NEXT")

    if has_cjk:
        pdf.set_font("NotoSans", size=9)
    pdf.set_fill_color(230, 238, 240)
    pdf.set_text_color(0, 0, 0)
    f_cols = [65, 40, 85]
    for w, h in zip(f_cols, ["收支項目", "金額 (新台幣/元)", "說明"]):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    total_exp = prize_cost + dining_cost + misc_cost
    fin_items = [
        ("上期結轉餘額（含期初）", f"{prev_bal:,}", "自動抓取雲端資料庫前期結餘"),
        ("本月收入：會員會費入帳", f"+ {dues_income:,}", "自動抓取雲端資料庫本月已繳會費總額"),
        ("支出 (1)：球敘獎金", f"- {prize_cost:,}", "本月例賽各獎項實發總額"),
        ("支出 (2)：球敘餐飲", f"- {dining_cost:,}", "晚宴餐敘費用"),
        ("支出 (3)：球敘雜支", f"- {misc_cost:,}", "其他行政與雜項支出"),
        ("本月支出合計", f"- {total_exp:,}", "支出 (1) + (2) + (3)"),
        ("本月收支淨額", f"{net_change:+,}", "本月會費收入 - 本月支出合計"),
    ]
    for item_name, amt_str, desc in fin_items:
        pdf.cell(f_cols[0], 6.5, item_name, border=1, align="L")
        pdf.cell(f_cols[1], 6.5, amt_str, border=1, align="R")
        pdf.cell(f_cols[2], 6.5, desc, border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(255, 243, 205)
    pdf.cell(f_cols[0], 7.5, "結算後最新球隊總餘額", border=1, align="L", fill=True)
    pdf.cell(f_cols[1], 7.5, f"{new_bal:,}", border=1, align="R", fill=True)
    pdf.cell(f_cols[2], 7.5, "上期結轉餘額 + 本月收支淨額（已同步寫回雲端）", border=1, align="L", fill=True)
    pdf.ln(8)

    # 二、第17屆（1～12月）累計收支總覽表
    pdf.set_text_color(26, 67, 78)
    if has_cjk:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 7, "二、第17屆（1～12月）累計收支總覽", new_x="LMARGIN", new_y="NEXT")

    if has_cjk:
        pdf.set_font("NotoSans", size=8)
    pdf.set_fill_color(230, 238, 240)
    pdf.set_text_color(0, 0, 0)
    m_cols = [16, 26, 24, 24, 24, 24, 24, 28]
    m_headers = ["月份", "場次名稱", "會員會費", "支出(1)獎金", "支出(2)餐飲", "支出(3)雜支", "當月淨額", "累計結餘"]
    for w, h in zip(m_cols, m_headers):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    for row in all_months_rows:
        for w, val in zip(m_cols, row):
            align = "C" if w in [16, 26] else "R"
            pdf.cell(w, 5.8, str(val), border=1, align=align)
        pdf.ln()

    return bytes(pdf.output())

# ==========================================
# 主畫面雙階段分頁
# ==========================================
tab1, tab2 = st.tabs(["🏆 第一階段：球場現場成績統計與頒獎", "💰 第二階段：晚上回填財務與結算餘額"])

# ------------------------------------------
# 第一階段：成績與獎金結算
# ------------------------------------------
with tab1:
    st.subheader("1️⃣ 上傳本月比賽照片（系統自動從雲端抓取最新差點與累計次數）")
    p_col1, p_col2 = st.columns(2)
    with p_col1:
        score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
        near1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名，可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    with p_col2:
        near2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名，可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
        near3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名，可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

    if st.button("🚀 自動抓取雲端資料並開始 AI 判讀", type="primary"):
        if not api_key or not sheet_url or not has_gcp_creds:
            st.error("請確認已在 Streamlit Secrets 設定 GEMINI_API_KEY、SHEET_URL 與 gcp_service_account 憑證！")
        else:
            with st.spinner("正在連線 Google 試算表讀取最新差點，並啟動 AI 判讀照片..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws = sh.get_worksheet(0)
                    all_values = ws.get_all_values()
                except Exception as e:
                    st.error(f"❌ 連線 Google 試算表失敗：{type(e).__name__} - {str(e)}")
                    st.stop()

                members = []
                for idx, row in enumerate(all_values[2:], start=3):
                    no_val = str(row[0]).strip() if len(row) > 0 else ""
                    name = str(row[1]).strip() if len(row) > 1 else ""
                    if no_val.isdigit() and name:
                        prev_new_hcp = safe_int(row[7], -1) if len(row) > 7 else -1
                        curr_hcp = prev_new_hcp if prev_new_hcp >= 0 else (safe_int(row[4], 0) if len(row) > 4 else 0)
                        members.append({
                            "row": idx,
                            "no": int(no_val),
                            "name": name,
                            "target": safe_int(row[2], 999) if len(row) > 2 else 999,
                            "hcp": curr_hcp,
                            "birth": safe_int(row[18], 1970) if len(row) > 18 else 1970,
                            "won_gross": safe_int(row[20], 0) if len(row) > 20 else 0,
                            "birdies_total": safe_int(row[21], 0) if len(row) > 21 else 0,
                            "miss_streak": safe_int(row[22], 0) if len(row) > 22 else 0,
                            "won_improve": safe_int(row[23], 0) if len(row) > 23 else 0,
                        })

                if not members:
                    st.error("❌ 試算表第一個分頁中未讀取到任何會員資料，請確認第一個分頁為計分表！")
                    st.stop()

                try:
                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊統計官。現有正式會員名單共 {len(member_names)} 位：{member_names}。
                    我會依分類傳入照片（分為【球場成績單】、【近洞獎旗幟】、【二近洞獎旗幟】、【三近洞獎旗幟】）。
                    請判讀所有照片，並嚴格回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，從【球場成績單】抓取每位球員，包含 name(務必精準比對上述正式會員名單；若不在名單內則列為來賓並標記 is_guest:true), gross(18洞總桿整數), birdie(隻數), eagle(隻數), hole_in_one(隻數)。
                    2. near_pins: 物件，包含 near_1(從【近洞獎旗幟】判讀，最多4名), near_2(從【二近洞獎旗幟】判讀，最多2名), near_3(從【三近洞獎旗幟】判讀，最多2名)。
                       重要規則：旗子上越下面寫名字的人得獎，上面的人會用橫線劃掉！請忽略所有被橫線劃掉的名字，只抓取每支旗子「最底端（最下面）未被劃掉的簽名」並比對正式會員名單；若字跡潦草無法確定請寫 "待確認:猜測名字"。
                    3. warnings: 陣列，列出缺半場(OUT/IN)或旗幟字跡潦草需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":83,"birdie":1,"eagle":0,"hole_in_one":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    """
                    contents = [prompt]
                    if score_imgs:
                        contents.append("【以下為球場成績單照片】")
                        for f in score_imgs:
                            contents.append(resize_image_for_api(f))
                    if near1_imgs:
                        contents.append("【以下為近洞獎旗幟照片（4名）】")
                        for f in near1_imgs:
                            contents.append(resize_image_for_api(f))
                    if near2_imgs:
                        contents.append("【以下為二近洞獎旗幟照片（2名）】")
                        for f in near2_imgs:
                            contents.append(resize_image_for_api(f))
                    if near3_imgs:
                        contents.append("【以下為三近洞獎旗幟照片（2名）】")
                        for f in near3_imgs:
                            contents.append(resize_image_for_api(f))

                    res = None
                    last_err = None
                    for model_name in ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-2.5-pro"]:
                        try:
                            res = client.models.generate_content(model=model_name, contents=contents)
                            break
                        except errors.ClientError as ce:
                            last_err = ce
                            if any(code in str(ce) for code in ["429", "RESOURCE_EXHAUSTED", "404", "NOT_FOUND"]):
                                continue
                            else:
                                raise ce

                    if res is None:
                        raise last_err

                    raw_text = res.text.strip()
                    if raw_text.startswith("```json"):
                        raw_text = raw_text[7:]
                    elif raw_text.startswith("```"):
                        raw_text = raw_text[3:]
                    if raw_text.endswith("```"):
                        raw_text = raw_text[:-3]

                    st.session_state["ai_data"] = json.loads(raw_text.strip())
                    st.session_state["members"] = members
                    st.success(f"✅ 已從雲端讀取 {len(members)} 位會員最新差點，並完成 AI 照片判讀！")

                except Exception as e:
                    st.error(f"❌ AI 照片判讀階段發生錯誤：{type(e).__name__} - {str(e)}")

    if "ai_data" in st.session_state:
        data = st.session_state["ai_data"]
        members = st.session_state["members"]

        if data.get("warnings"):
            for w in data["warnings"]:
                st.warning(f"⚠️ AI 提醒：{w}")

        st.subheader("2️⃣ 核對與微調 AI 辨識結果（可直接修改儲存格或手填人名）")
        edited_scores = st.data_editor(data.get("scores", []), num_rows="dynamic", use_container_width=True)

        n_col1, n_col2, n_col3 = st.columns(3)
        with n_col1:
            near1_str = st.text_input("🚩 近洞獎（4名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_1", [])))
        with n_col2:
            near2_str = st.text_input("🚩 二近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_2", [])))
        with n_col3:
            near3_str = st.text_input("🚩 三近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單", type="primary"):
            with st.spinner("正在結算成績、更新雲端資料庫並生成 PDF 報表..."):
                try:
                    score_map = {str(s.get("name", "")).strip(): s for s in edited_scores if not s.get("is_guest")}
                    participants = []
                    absent_members = []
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
                        else:
                            absent_members.append(m)

                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    # 章程差點調整規則（加桿採四捨五入，第四名以後不調整）
                    def calc_new_hcp(p):
                        h = p["hcp"]
                        rk = p["rank"]
                        net = p["net"]
                        # 1. 名次扣減（僅限前三名）
                        rank_deduct = 0
                        if rk in [1, 2, 3]:
                            if h <= 9:
                                rank_deduct = {1: 1, 2: 0, 3: 0}[rk]
                            elif h <= 18:
                                rank_deduct = {1: 2, 2: 1, 3: 0}[rk]
                            elif h <= 27:
                                rank_deduct = {1: 3, 2: 2, 3: 1}[rk]
                            else:
                                rank_deduct = {1: 4, 2: 3, 3: 2}[rk]

                        # 2. 淨桿低於 72 桿加桿（四捨五入），與名次扣減合併計算（第四名以後不調整）
                        # 註：第四名以後不調整差點（註3）
                        if rk > 3:
                            return h

                        under_72 = max(0, 72 - net)
                        if h <= 9:
                            ratio = 0.25
                        elif h <= 18:
                            ratio = 1 / 3
                        elif h <= 27:
                            ratio = 0.5
                        else:
                            ratio = 1.0
                        under_add = round_half_up(under_72 * ratio)

                        # 若同時得冠亞軍且低於標準桿，兩者調整相加（上限10桿）
                        # 依補充說明：低於72桿者要再加桿(+1/4桿等，四捨五入)，與名次扣減合併
                        net_adjust = under_add - rank_deduct
                        if net_adjust < -10:
                            net_adjust = -10
                        elif net_adjust > 10:
                            net_adjust = 10
                        return max(0, h + net_adjust)

                    for p in participants:
                        p["new_hcp"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    gross_note = f"總桿 {eligible_gross[0]['gross']} 桿（年度限領一次）" if gross_champ else "年度無符合資格者"
                    winners_list.append(("總桿冠軍", gross_champ, 800, gross_note))
                    if gross_champ:
                        won_names.add(gross_champ)

                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        cand = next((p for p in participants if p["rank"] == rk), None)
                        w = cand["name"] if cand else ""
                        note = f"淨桿 {cand['net']} 桿（總桿 {cand['gross']} - 差點 {cand['hcp']}）" if cand else "人數不足"
                        winners_list.append((title, w, prize, note))
                        if w:
                            won_names.add(w)

                    cand7 = next((p for p in participants if p["rank"] == 7), None)
                    w7 = cand7["name"] if cand7 else ""
                    winners_list.append(("幸運獎7", w7, 200, f"淨桿第 7 名（淨桿 {cand7['net']} 桿）" if cand7 else "人數不足"))
                    if w7:
                        won_names.add(w7)

                    bb_cand = None
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_cand = cand
                                break
                    bb_winner = bb_cand["name"] if bb_cand else ""
                    winners_list.append(("BB獎", bb_winner, 500, f"淨桿第 {bb_cand['rank']} 名（差點 {bb_cand['hcp']} >= 15）" if bb_cand else "無符合資格者"))
                    if bb_winner:
                        won_names.add(bb_winner)

                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200, f"近洞第 {i+1} 洞（旗幟最底端簽名）" if w else "未填寫"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200, f"二近洞第 {i+1} 洞（旗幟最底端簽名）" if w else "未填寫"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200, f"三近洞第 {i+1} 洞（旗幟最底端簽名）" if w else "未填寫"))
                        if w:
                            won_names.add(w)

                    birdie_winners = []
                    for p in participants:
                        avail = max(0, 10 - p["birdies_total"])
                        cnt = min(p["birdie"], avail)
                        for _ in range(cnt):
                            birdie_winners.append((p["name"], p["birdies_total"] + cnt))
                            won_names.add(p["name"])
                    for i in range(max(3, len(birdie_winners))):
                        if i < len(birdie_winners):
                            w, tot_b = birdie_winners[i]
                            winners_list.append(("博蒂獎", w, 300, f"整屆累計第 {tot_b} 隻（上限10隻）"))
                        else:
                            winners_list.append(("博蒂獎", "", 300, "本月無更多博蒂"))

                    for j_rk in [5, 10, 15]:
                        cand_j = next((p for p in participants if p["rank"] == j_rk), None)
                        w = cand_j["name"] if cand_j else ""
                        winners_list.append((f"跳獎{j_rk}", w, 200, f"淨桿第 {j_rk} 名（淨桿 {cand_j['net']} 桿）" if cand_j else "參賽人數不足"))
                        if w:
                            won_names.add(w)

                    energy_winners = [p["name"] for p in participants if p["name"] not in won_names and p["miss_streak"] >= 2]
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300, "連續三次參賽未得正式獎項慰問金"))
                    else:
                        winners_list.append(("能量獎", "", 300, "本月無人達連槓三次條件"))

                    imp_cands = [p for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    imp_winners = [p["name"] for p in imp_cands]
                    if imp_cands:
                        for ic in imp_cands:
                            winners_list.append(("進步獎", ic["name"], 1000, f"總桿 {ic['gross']} <= 目標 {ic['target']}（年度限領一次）"))
                            won_names.add(ic["name"])
                    else:
                        winners_list.append(("進步獎", "", 1000, "本月無人達標或已領過"))

                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000, "單洞低於標準桿 2 桿"))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000, "本月無人擊出老鷹"))

                    # 寫回 Google 試算表
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws = sh.get_worksheet(0)
                    ws.update_title(month_label)
                    ws.update_acell("A1", f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表")

                    p_dict = {p["name"]: p for p in participants}
                    cell_updates = []
                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            p["new_birdies_total"] = min(10, m["birdies_total"] + p["birdie"])
                            p["new_miss_streak"] = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            new_won_gross = 1 if m["name"] == gross_champ else m["won_gross"]
                            new_won_imp = 1 if m["name"] in imp_winners else m["won_improve"]

                            cell_updates.append({"range": f"D{r}", "values": [[p["gross"]]]})
                            cell_updates.append({"range": f"E{r}", "values": [[p["hcp"]]]})
                            cell_updates.append({"range": f"H{r}", "values": [[p["new_hcp"]]]})
                            cell_updates.append({"range": f"K{r}", "values": [[p["birdie"] if p["birdie"] > 0 else ""]]})
                            cell_updates.append({"range": f"U{r}", "values": [[new_won_gross]]})
                            cell_updates.append({"range": f"V{r}", "values": [[p["new_birdies_total"]]]})
                            cell_updates.append({"range": f"W{r}", "values": [[p["new_miss_streak"]]]})
                            cell_updates.append({"range": f"X{r}", "values": [[new_won_imp]]})
                        else:
                            cell_updates.append({"range": f"D{r}", "values": [[""]]})
                            cell_updates.append({"range": f"E{r}", "values": [[m["hcp"]]]})
                            cell_updates.append({"range": f"H{r}", "values": [[m["hcp"]]]})
                            cell_updates.append({"range": f"K{r}", "values": [[""]]})

                    total_prize_paid = sum(pr for _, w, pr, _ in winners_list if w)
                    for idx, (aw_name, w_name, pr, _) in enumerate(winners_list):
                        r = 3 + idx
                        cell_updates.append({"range": f"M{r}:Q{r}", "values": [[aw_name, w_name, "", pr, pr if w_name else ""]]})

                    ws.batch_update(cell_updates)

                    # 同步將本月實支獎金總額暫存至《第17屆會費收支明細表》對應月份
                    if "第17屆會費收支明細表" in [s.title for s in sh.worksheets()]:
                        ws_fin = sh.worksheet("第17屆會費收支明細表")
                        fin_row = 5 + month_num
                        ws_fin.update(f"B{fin_row}:D{fin_row}", [[month_label, f"=SUM('會員繳納會費表'!{chr(68+month_num)}5:{chr(68+month_num)}26)", total_prize_paid]], value_input_option="USER_ENTERED")

                    # 若有輸入下個月球場名稱，自動預建下個月分頁並帶入新差點
                    if next_month_label:
                        existing_titles = [s.title for s in sh.worksheets()]
                        if next_month_label in existing_titles:
                            sh.del_worksheet(sh.worksheet(next_month_label))
                        ws_next = ws.duplicate(insert_sheet_index=0, new_sheet_name=next_month_label)
                        ws_next.update_acell("A1", f"捷寶建築高爾夫球隊第17屆{next_month_label}例賽計分表")
                        next_updates = []
                        for m in members:
                            r = m["row"]
                            p = p_dict.get(m["name"])
                            next_hcp = p["new_hcp"] if p else m["hcp"]
                            next_updates.append({"range": f"D{r}:E{r}", "values": [["", next_hcp]]})
                            next_updates.append({"range": f"H{r}", "values": [[""]]})
                            next_updates.append({"range": f"K{r}", "values": [[""]]})
                        for idx in range(len(winners_list)):
                            r = 3 + idx
                            next_updates.append({"range": f"N{r}", "values": [[""]]})
                            next_updates.append({"range": f"Q{r}", "values": [[""]]})
                        ws_next.batch_update(next_updates)

                    st.session_state["stage1_prize"] = total_prize_paid

                    # 畫面呈現
                    st.success(f"🎉 第一階段結算完成！本月實支獎金總計：{total_prize_paid:,} 元（已寫入雲端資料庫）")
                    if next_month_label:
                        st.info(f"🆕 已為您在雲端自動建立下個月分頁 **`{next_month_label}`**，並帶入所有會員最新差點！")

                    pdf_s1 = generate_stage1_pdf(month_label, winners_list, total_prize_paid, participants, absent_members)
                    st.download_button(
                        label=f"📥 下載《{month_label} 成績總計與頒獎名單》PDF 報表",
                        data=pdf_s1,
                        file_name=f"捷寶球隊_{month_label}_成績與頒獎名單.pdf",
                        mime="application/pdf",
                        type="primary"
                    )

                    line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 頒獎公告】🏆\n"
                    for aw_name, w_name, pr, _ in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr:,}元）\n"
                    line_msg += f"💰 本月實支獎金小計：{total_prize_paid:,} 元\n"
                    line_msg += "\n📉【下月差點異動（僅限前三名依章程調整）】\n"
                    has_hcp_change = False
                    for p in participants:
                        if p["new_hcp"] != p["hcp"]:
                            has_hcp_change = True
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}\n"
                    if not has_hcp_change:
                        line_msg += "• 本月無差點異動\n"
                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 差點 {p['hcp']} / 淨桿 {p['net']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=280)

                except Exception as e:
                    st.error(f"❌ 結算或寫入雲端時發生錯誤：{type(e).__name__} - {str(e)}")

# ------------------------------------------
# 第二階段：晚上回填財務與結算餘額
# ------------------------------------------
with tab2:
    st.subheader("💰 晚上回填餐敘與雜支，自動抓取雲端餘額與會費並產出財務報告")
    st.caption("💡 系統開啟本分頁時會自動從雲端資料庫讀取【期初／上期餘額】與【本月已繳會費總額】，您只需填寫三項支出即可。")

    # 自動讀取雲端最新財務與會費資料
    auto_prev_bal = 0
    auto_dues_income = 0
    auto_prize_cost = st.session_state.get("stage1_prize", 0)
    load_ok = False

    if has_gcp_creds and sheet_url:
        try:
            gc = get_gspread_client()
            sh = gc.open_by_url(sheet_url.strip())
            sheet_titles = [s.title for s in sh.worksheets()]

            if "第17屆會費收支明細表" in sheet_titles:
                ws_fin = sh.worksheet("第17屆會費收支明細表")
                fin_vals = ws_fin.get_all_values()
                target_row_idx = 4 + month_num  # 0-based index: row 5 is index 4 (期初), row 6 is index 5 (1月)
                if len(fin_vals) >= target_row_idx:
                    prev_row = fin_vals[target_row_idx - 1]
                    auto_prev_bal = safe_int(prev_row[7], 0) if len(prev_row) > 7 else 0
                if len(fin_vals) > target_row_idx:
                    curr_row = fin_vals[target_row_idx]
                    saved_prize = safe_int(curr_row[3], 0) if len(curr_row) > 3 else 0
                    if auto_prize_cost == 0 and saved_prize > 0:
                        auto_prize_cost = saved_prize
                load_ok = True

            if "會員繳納會費表" in sheet_titles:
                ws_dues = sh.worksheet("會員繳納會費表")
                dues_vals = ws_dues.get_all_values()
                col_idx = 3 + month_num  # E欄=index 4 (1月)
                dues_sum = 0
                for r_vals in dues_vals[4:26]:
                    if len(r_vals) > col_idx:
                        dues_sum += safe_int(r_vals[col_idx], 0)
                auto_dues_income = dues_sum

        except Exception as e:
            st.warning(f"⚠️ 自動讀取雲端財務資料失敗：{type(e).__name__} - {str(e)}")

    if load_ok:
        st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額 **{auto_prev_bal:,} 元** ｜ 本月會費收入 **{auto_dues_income:,} 元**")
    else:
        st.warning("⚠️ 雲端試算表尚未偵測到《第17屆會費收支明細表》分頁，請確認已將財務工作表匯入同一份試算表中。")

    e_col1, e_col2, e_col3 = st.columns(3)
    with e_col1:
        prize_cost_input = st.number_input("支出 (1)：球敘獎金（自動帶入白天得獎金額）", min_value=0, value=int(auto_prize_cost), step=100)
    with e_col2:
        dining_cost_input = st.number_input("支出 (2)：球敘餐飲金額", min_value=0, value=0, step=100)
    with e_col3:
        misc_cost_input = st.number_input("支出 (3)：球敘雜支金額", min_value=0, value=0, step=100)

    if st.button("💾 儲存財務收支至雲端並產出《花費結餘與累計收支》PDF", type="primary"):
        if not has_gcp_creds or not sheet_url:
            st.error("請確認已在 Streamlit Secrets 設定 SHEET_URL 與憑證！")
        else:
            with st.spinner("正在寫回雲端《第17屆會費收支明細表》並生成財務報表 PDF..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws_fin = sh.worksheet("第17屆會費收支明細表")

                    fin_row = 5 + month_num
                    col_letter = chr(68 + month_num)  # 1月->E, 2月->F...
                    net_change = auto_dues_income - (prize_cost_input + dining_cost_input + misc_cost_input)
                    new_bal = auto_prev_bal + net_change

                    ws_fin.update(
                        f"B{fin_row}:H{fin_row}",
                        [[
                            month_label,
                            f"=SUM('會員繳納會費表'!{col_letter}5:{col_letter}26)",
                            prize_cost_input,
                            dining_cost_input,
                            misc_cost_input,
                            f"=C{fin_row}-SUM(D{fin_row}:F{fin_row})",
                            f"=H{fin_row-1}+G{fin_row}"
                        ]],
                        value_input_option="USER_ENTERED"
                    )

                    # 重新讀取完整 1~12 月累計收支總覽
                    updated_fin = ws_fin.get_all_values()
                    all_months_rows = []
                    for r_vals in updated_fin[5:17]:
                        m_name = r_vals[0] if len(r_vals) > 0 else ""
                        c_name = r_vals[1] if len(r_vals) > 1 else ""
                        inc_v = f"{safe_int(r_vals[2], 0):,}" if (len(r_vals) > 2 and r_vals[2] != "") else "0"
                        p_v = f"{safe_int(r_vals[3], 0):,}" if (len(r_vals) > 3 and r_vals[3] != "") else "0"
                        d_v = f"{safe_int(r_vals[4], 0):,}" if (len(r_vals) > 4 and r_vals[4] != "") else "0"
                        ms_v = f"{safe_int(r_vals[5], 0):,}" if (len(r_vals) > 5 and r_vals[5] != "") else "0"
                        net_v = f"{safe_int(r_vals[6], 0):+,}" if (len(r_vals) > 6 and r_vals[6] != "") else "0"
                        bal_v = f"{safe_int(r_vals[7], 0):,}" if (len(r_vals) > 7 and r_vals[7] != "") else "0"
                        all_months_rows.append([m_name, c_name, inc_v, p_v, d_v, ms_v, net_v, bal_v])

                    st.success("🎉 財務收支已同步寫回雲端《第17屆會費收支明細表》！")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("上期結轉餘額", f"{auto_prev_bal:,} 元")
                    m2.metric("本月會費收入", f"+{auto_dues_income:,} 元")
                    m3.metric("本月總支出", f"-{prize_cost_input + dining_cost_input + misc_cost_input:,} 元")
                    m4.metric("結算後最新餘額", f"{new_bal:,} 元", delta=f"{net_change:+,} 元")

                    pdf_s2 = generate_stage2_pdf(
                        month_label, auto_prev_bal, auto_dues_income,
                        prize_cost_input, dining_cost_input, misc_cost_input,
                        net_change, new_bal, all_months_rows
                    )
                    st.download_button(
                        label=f"📥 下載《{month_label} 財務收支與累計結餘》PDF 報表",
                        data=pdf_s2,
                        file_name=f"捷寶球隊_{month_label}_財務收支報表.pdf",
                        mime="application/pdf",
                        type="primary"
                    )

                    fin_line = (
                        f"💰【捷寶建築高爾夫球隊 {month_label} 財務收支公告】💰\n"
                        f"• 上期結轉餘額：{auto_prev_bal:,} 元\n"
                        f"• 本月會費收入：+{auto_dues_income:,} 元\n"
                        f"• 支出(1) 球敘獎金：-{prize_cost_input:,} 元\n"
                        f"• 支出(2) 球敘餐飲：-{dining_cost_input:,} 元\n"
                        f"• 支出(3) 球敘雜支：-{misc_cost_input:,} 元\n"
                        f"• 本月收支淨額：{net_change:+,} 元\n"
                        f"📌 結算後球隊最新餘額：{new_bal:,} 元"
                    )
                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=fin_line, height=220)

                except Exception as e:
                    st.error(f"❌ 寫入財務資料時發生錯誤：{type(e).__name__} - {str(e)}")
