import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, re

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

CHINESE_MONTHS = {
    1: "一月", 2: "二月", 3: "三月", 4: "四月", 5: "五月", 6: "六月",
    7: "七月", 8: "八月", 9: "九月", 10: "十月", 11: "十一月", 12: "十二月"
}

def get_gspread_client():
    creds_dict = dict(st.secrets["gcp_service_account"])
    # 自動修補可能被簡化的憑證欄位
    if "token_uri" not in creds_dict or "oauth2.googleapis.com/token" not in str(creds_dict.get("token_uri", "")):
        creds_dict["token_uri"] = "https://oauth2.googleapis.com/token"
    if "auth_uri" not in creds_dict or "accounts.google.com" not in str(creds_dict.get("auth_uri", "")):
        creds_dict["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    if "auth_provider_x509_cert_url" not in creds_dict:
        creds_dict["auth_provider_x509_cert_url"] = "https://www.googleapis.com/oauth2/v1/certs"
    proj_id = creds_dict.get("project_id", "even-equinox-519108-c2")
    ce = str(creds_dict.get("client_email", ""))
    if "https://" in ce or "@" not in ce:
        creds_dict["client_email"] = f"golf-bot@{proj_id}.iam.gserviceaccount.com"
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

def parse_num(val):
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        return int(round(val))
    s = re.sub(r"[^\d.-]", "", str(val))
    try:
        return int(round(float(s))) if s else 0
    except Exception:
        return 0

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def split_names(raw_str):
    if not raw_str:
        return []
    parts = re.split(r"[,，、\s\n]+", str(raw_str).strip())
    return [p.strip() for p in parts if p.strip()]

def col_letter(n):
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string

def get_pdf_font(pdf):
    font_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKtc-Regular.otf",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"
    ]
    for fp in font_candidates:
        if os.path.exists(fp):
            pdf.add_font("NotoSans", "", fp)
            return "NotoSans"
    return "Helvetica"

def build_stage1_pdf(month_label, winners_list, total_prize_paid, participants, all_members_summary):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    fname = get_pdf_font(pdf)

    # 標題
    pdf.set_font(fname, size=15)
    pdf.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆【{month_label}】例賽成績與頒獎公告", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(2)

    # 一、本次球敘得獎名單與獎金明細表
    pdf.set_font(fname, size=11)
    pdf.set_fill_color(30, 58, 95)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 8, "  一、本次球敘得獎名單與獎金明細表", new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.set_text_color(0, 0, 0)

    pdf.set_font(fname, size=9)
    pdf.set_fill_color(230, 236, 245)
    w_cols = [38, 38, 28, 86]
    headers1 = ["獎項名稱", "獲獎會員", "獎金(元)", "資格與得獎備註"]
    for h, w in zip(headers1, w_cols):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for aw_name, w_name, pr, note in winners_list:
        display_winner = w_name if w_name else "從缺 / 未領"
        display_prize = f"{pr:,}" if w_name else "0"
        pdf.cell(w_cols[0], 6.5, aw_name, border=1, align="C")
        pdf.cell(w_cols[1], 6.5, display_winner, border=1, align="C")
        pdf.cell(w_cols[2], 6.5, display_prize, border=1, align="R")
        pdf.cell(w_cols[3], 6.5, f" {note}", border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(245, 245, 220)
    pdf.cell(w_cols[0] + w_cols[1], 7, "本月實支球敘獎金總計", border=1, align="C", fill=True)
    pdf.cell(w_cols[2], 7, f"{total_prize_paid:,}", border=1, align="R", fill=True)
    pdf.cell(w_cols[3], 7, " 已同步暫存至雲端財務表", border=1, align="L", fill=True)
    pdf.ln(8)

    # 二、全體會員成績總計與下月差點異動表（含進步獎領取及總桿冠軍領取欄位）
    pdf.set_font(fname, size=11)
    pdf.set_fill_color(30, 58, 95)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 8, "  二、全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.set_text_color(0, 0, 0)

    pdf.set_font(fname, size=8)
    pdf.set_fill_color(230, 236, 245)
    # 總寬度 = 190mm (13+21+14+15+15+15+15+14+16+16+18+18 = 190)
    s_cols = [13, 21, 14, 15, 15, 15, 15, 14, 16, 16, 18, 18]
    headers2 = [
        "名次", "會員姓名", "總桿", "原差點", "淨桿", "新差點",
        "異動", "博蒂", "累計博蒂", "連槓次數", "總桿冠軍", "進步獎"
    ]
    for h, w in zip(headers2, s_cols):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for row in all_members_summary:
        rk_str = str(row["rank"]) if row["attended"] else "請假"
        gross_str = str(row["gross"]) if row["attended"] else "-"
        net_str = str(row["net"]) if row["attended"] else "-"
        diff = row["new_hcp"] - row["hcp"]
        diff_str = f"{diff:+d}" if (row["attended"] and diff != 0) else ("0" if row["attended"] else "-")
        bd_str = str(row["birdie"]) if (row["attended"] and row["birdie"] > 0) else ("0" if row["attended"] else "-")
        gross_won_str = "已領" if row["won_gross_new"] >= 1 else "未領"
        imp_won_str = "已領" if row["won_improve_new"] >= 1 else "未領"

        vals = [
            rk_str,
            row["name"],
            gross_str,
            str(row["hcp"]),
            net_str,
            str(row["new_hcp"]),
            diff_str,
            bd_str,
            f"{row['birdies_total_new']}/10",
            str(row["miss_streak_new"]),
            gross_won_str,
            imp_won_str
        ]
        for idx, (v, w) in enumerate(zip(vals, s_cols)):
            align = "C"
            if idx == 10 and v == "已領":
                pdf.set_text_color(180, 30, 30)
            elif idx == 11 and v == "已領":
                pdf.set_text_color(20, 110, 50)
            else:
                pdf.set_text_color(0, 0, 0)
            pdf.cell(w, 6.2, v, border=1, align=align)
        pdf.set_text_color(0, 0, 0)
        pdf.ln()

    return bytes(pdf.output())

def build_stage2_pdf(month_label, month_num, prev_bal, dues_income, prize_cost, dining_cost, misc_cost, net_change, ending_bal, fin_rows):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    fname = get_pdf_font(pdf)

    pdf.set_font(fname, size=15)
    pdf.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆【{month_label}】財務收支與結餘報表", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(2)

    # 一、本期花費結餘明細
    pdf.set_font(fname, size=11)
    pdf.set_fill_color(30, 58, 95)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 8, "  一、本期花費與球隊結餘明細", new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.set_text_color(0, 0, 0)

    pdf.set_font(fname, size=9.5)
    pdf.set_fill_color(230, 236, 245)
    c_w = [70, 45, 75]
    for h, w in zip(["財務項目", "金額 (新台幣/元)", "說明"], c_w):
        pdf.cell(w, 7.5, h, border=1, align="C", fill=True)
    pdf.ln()

    summary_items = [
        ("上期結轉餘額（含期初餘額）", f"{prev_bal:,}", "承接前一月份累計結餘"),
        ("（＋）本月實收會員會費", f"+{dues_income:,}", "自動加總雲端《會員繳納會費表》本月實收"),
        ("（－）支出(1)：每月球敘獎金", f"-{prize_cost:,}", "本月例賽實支獎金總額"),
        ("（－）支出(2)：球敘餐飲", f"-{dining_cost:,}", "晚宴餐敘與飲料費用"),
        ("（－）支出(3)：球敘雜支", f"-{misc_cost:,}", "旗幟、球券及雜項支出"),
        ("本月收支淨額", f"{net_change:+,}", "本月會費收入減除上述三項支出"),
    ]
    for label, amt, desc in summary_items:
        pdf.cell(c_w[0], 7, f" {label}", border=1, align="L")
        pdf.cell(c_w[1], 7, f"{amt} ", border=1, align="R")
        pdf.cell(c_w[2], 7, f" {desc}", border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(245, 245, 220)
    pdf.set_font(fname, size=10.5)
    pdf.cell(c_w[0], 8, " 結算後最新球隊總餘額", border=1, align="L", fill=True)
    pdf.cell(c_w[1], 8, f"{ending_bal:,} ", border=1, align="R", fill=True)
    pdf.cell(c_w[2], 8, " 已同步寫回雲端《第17屆會費收支明細表》", border=1, align="L", fill=True)
    pdf.ln(10)

    # 二、第17屆（1～12月）累計收支總覽
    pdf.set_font(fname, size=11)
    pdf.set_fill_color(30, 58, 95)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 8, "  二、第17屆（116年度）分月份累計收支總覽", new_x="LMARGIN", new_y="NEXT", fill=True)
    pdf.set_text_color(0, 0, 0)

    pdf.set_font(fname, size=8.5)
    pdf.set_fill_color(230, 236, 245)
    t_w = [18, 30, 24, 24, 24, 22, 24, 24]
    t_headers = ["月份", "球場/摘要", "會費收入", "支出(1)獎金", "支出(2)餐飲", "支出(3)雜支", "當月淨額", "累計結餘"]
    for h, w in zip(t_headers, t_w):
        pdf.cell(w, 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for r_data in fin_rows:
        for idx, (val, w) in enumerate(zip(r_data, t_w)):
            align = "C" if idx <= 1 else "R"
            pdf.cell(w, 6.5, str(val), border=1, align=align)
        pdf.ln()

    return bytes(pdf.output())

# 側邊欄設定
with st.sidebar:
    st.header("⚙️ 雲端連線與賽程設定")
    has_key = "GEMINI_API_KEY" in st.secrets and bool(st.secrets["GEMINI_API_KEY"])
    has_sheet = "SHEET_URL" in st.secrets and bool(st.secrets["SHEET_URL"]) and "gcp_service_account" in st.secrets

    if has_key:
        st.success("✅ AI 辨識金鑰已自動載入")
    else:
        st.error("❌ 尚未設定 GEMINI_API_KEY")

    if has_sheet:
        st.success("✅ Google 試算表已自動連線")
        st.link_button("📊 開啟雲端總試算表", st.secrets["SHEET_URL"])
    else:
        st.error("❌ 尚未設定 SHEET_URL 或憑證")

    st.divider()
    st.subheader("📅 本次例賽設定")
    month_num = st.number_input("本次月份數字（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興")
    current_tab_name = f"{CHINESE_MONTHS[month_num]}{course_name.strip()}"
    st.info(f"📌 本次工作表名稱：**{current_tab_name}**")

    st.divider()
    st.subheader("⏭️ 預約下個月賽程（選填）")
    next_month_num = 1 if month_num == 12 else month_num + 1
    next_course = st.text_input(f"下個月（{CHINESE_MONTHS[next_month_num]}）球場名稱", placeholder="例如：老爺關西（填入即自動預建下月分頁）")
    if next_course.strip():
        st.caption(f"將自動預建下月分頁：**{CHINESE_MONTHS[next_month_num]}{next_course.strip()}**")

tab1, tab2 = st.tabs([
    "🏆 第一階段：球場現場成績統計與頒獎",
    "💰 第二階段：晚上回填財務與結算餘額"
])

# ==========================================
# 第一階段：球場現場成績統計與頒獎
# ==========================================
with tab1:
    st.subheader("1️⃣ 上傳比賽照片（系統自動從雲端抓取上月最新差點）")
    c1, c2 = st.columns(2)
    with c1:
        score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
        near1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    with c2:
        near2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
        near3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

    if st.button("🚀 自動抓取雲端資料並開始 AI 判讀", type="primary"):
        if not (has_key and has_sheet):
            st.error("請先確認左側邊欄的 API Key 與 Google 試算表皆已連線！")
        elif not (score_imgs or near1_imgs or near2_imgs or near3_imgs):
            st.warning("請至少上傳一張成績單或旗幟照片！")
        else:
            with st.spinner("正在連線雲端讀取最新差點，並由 AI 判讀所有照片..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(st.secrets["SHEET_URL"])
                    ws_curr = sh.worksheets()[0]
                    all_vals = ws_curr.get_all_values()

                    members = []
                    for r_idx in range(2, len(all_vals)):
                        row = all_vals[r_idx]
                        if len(row) < 2:
                            continue
                        no_str = str(row[0]).strip()
                        name_str = str(row[1]).strip()
                        if no_str.isdigit() and name_str:
                            # 優先抓 H 欄(index 7)最新差點，若空則抓 E 欄(index 4)原差點
                            hcp_h = parse_num(row[7]) if len(row) > 7 and str(row[7]).strip() != "" else None
                            hcp_e = parse_num(row[4]) if len(row) > 4 else 0
                            active_hcp = hcp_h if hcp_h is not None else hcp_e

                            members.append({
                                "row_num": r_idx + 1,
                                "no": int(no_str),
                                "name": name_str,
                                "target": parse_num(row[2]) if len(row) > 2 else 999,
                                "hcp": active_hcp,
                                "birth": parse_num(row[18]) if len(row) > 18 and str(row[18]).strip() != "" else 1970,
                                "won_gross": parse_num(row[20]) if len(row) > 20 else 0,
                                "birdies_total": parse_num(row[21]) if len(row) > 21 else 0,
                                "miss_streak": parse_num(row[22]) if len(row) > 22 else 0,
                                "won_improve": parse_num(row[23]) if len(row) > 23 else 0,
                            })

                    client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"].strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊統計官。現有正式會員名單（共{len(members)}位）為：{member_names}。
                    我會依序傳入帶有分類標籤的照片（成績單、近洞旗幟、二近洞旗幟、三近洞旗幟）。
                    請嚴格回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，包含所有出現在成績單上的人員：
                       - name: 若為正式會員請精準對應名單中的本名；若不在正式名單內（如標註來賓），填入其姓名並設 is_guest: true。
                       - gross: 18洞總桿整數。
                       - birdie: 博蒂(低於標準桿1桿或畫紅圈)隻數整數。
                       - eagle: 老鷹(低於標準桿2桿)隻數整數。
                       - is_guest: 布林值（true/false）。
                    2. near_pins: 物件，包含 near_1(最多4名), near_2(最多2名), near_3(最多2名)。
                       - 判讀規則：每支旗子上由上往下有多個簽名，上方舊簽名會被橫線劃掉，請忽略被劃掉的名字，只抓取每支旗子「最底端（最下面）未被劃掉的簽名」作為獲獎者，並對應正式會員名單。
                    3. warnings: 陣列，列出缺半場、字跡潦草或需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":72,"birdie":0,"eagle":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    """
                    contents = [prompt]
                    for img_f in score_imgs:
                        contents.append("【以下為球場成績單照片】")
                        contents.append(resize_image_for_api(img_f))
                    for img_f in near1_imgs:
                        contents.append("【以下為近洞獎旗幟照片】")
                        contents.append(resize_image_for_api(img_f))
                    for img_f in near2_imgs:
                        contents.append("【以下為二近洞獎旗幟照片】")
                        contents.append(resize_image_for_api(img_f))
                    for img_f in near3_imgs:
                        contents.append("【以下為三近洞獎旗幟照片】")
                        contents.append(resize_image_for_api(img_f))

                    res = None
                    last_err = None
                    for m_name in ["gemini-2.5-flash", "gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-2.5-pro"]:
                        try:
                            res = client.models.generate_content(model=m_name, contents=contents)
                            break
                        except errors.ClientError as ce:
                            last_err = ce
                            if any(k in str(ce) for k in ["429", "RESOURCE_EXHAUSTED", "404", "NOT_FOUND"]):
                                continue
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
                    st.success(f"✅ 已從雲端讀取 {len(members)} 位會員最新差點，並完成 AI 照片判讀！請在下方核對數據。")

                except Exception as e:
                    st.error(f"❌ 讀取或辨識發生錯誤：{repr(e)}")

    if "ai_data" in st.session_state:
        data = st.session_state["ai_data"]
        members = st.session_state["members"]

        if data.get("warnings"):
            for w in data["warnings"]:
                st.warning(f"⚠️ AI 提醒：{w}")

        st.subheader("2️⃣ 核對與微調 AI 辨識結果")
        edited_scores = st.data_editor(data.get("scores", []), num_rows="dynamic", use_container_width=True)

        f1, f2, f3 = st.columns(3)
        with f1:
            near1_str = st.text_input("近洞獎（4名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_1", [])))
        with f2:
            near2_str = st.text_input("二近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_2", [])))
        with f3:
            near3_str = st.text_input("三近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單", type="primary"):
            with st.spinner("正在套用捷寶章程公式計算並批次寫回雲端試算表..."):
                try:
                    score_map = {}
                    for s in edited_scores:
                        nm = str(s.get("name", "")).strip()
                        if nm and not s.get("is_guest"):
                            score_map[nm] = s

                    participants = []
                    for m in members:
                        sc = score_map.get(m["name"])
                        if sc and parse_num(sc.get("gross")) > 0:
                            gross = parse_num(sc["gross"])
                            net = gross - m["hcp"]
                            participants.append({
                                **m,
                                "gross": gross,
                                "net": net,
                                "birdie": parse_num(sc.get("birdie")),
                                "eagle": parse_num(sc.get("eagle")),
                            })

                    # 排序：淨桿低 -> 原差點少 -> 出生年早(年長)
                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    # 章程差點調整：僅限前三名；低於72桿比例採標準四捨五入
                    def calc_new_hcp(p):
                        rk = p["rank"]
                        if rk > 3:
                            return p["hcp"]
                        h = p["hcp"]
                        net = p["net"]
                        under_72 = max(0, 72 - net)
                        if h <= 9:
                            base_ded = {1: 1, 2: 0, 3: 0}[rk]
                            ratio = 0.25
                        elif h <= 18:
                            base_ded = {1: 2, 2: 1, 3: 0}[rk]
                            ratio = 1.0 / 3.0
                        elif h <= 27:
                            base_ded = {1: 3, 2: 2, 3: 1}[rk]
                            ratio = 0.5
                        else:
                            base_ded = {1: 4, 2: 3, 3: 2}[rk]
                            ratio = 1.0
                        # 標準四捨五入（避免 Python round 偶數捨入偏差）
                        extra_ded = int(under_72 * ratio + 0.5)
                        total_ded = min(10, base_ded + extra_ded)
                        return max(0, h - total_ded)

                    for p in participants:
                        p["new_hcp"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    # 1. 總桿冠軍（本屆尚未領過者，同桿比差點少、年長）
                    elig_gross = [p for p in participants if p["won_gross"] == 0]
                    elig_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = elig_gross[0]["name"] if elig_gross else ""
                    winners_list.append(("總桿冠軍", gross_champ, 800, f"總桿 {elig_gross[0]['gross']} 桿（本屆限領1次）" if gross_champ else "無符合資格者"))
                    if gross_champ:
                        won_names.add(gross_champ)

                    # 2. 淨桿前三名
                    for rk, title, pr in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        cand = next((p for p in participants if p["rank"] == rk), None)
                        w = cand["name"] if cand else ""
                        note = f"淨桿 {cand['net']} 桿（總桿{cand['gross']}-差點{cand['hcp']}）" if cand else ""
                        winners_list.append((title, w, pr, note))
                        if w:
                            won_names.add(w)

                    # 3. 幸運獎7
                    cand7 = next((p for p in participants if p["rank"] == 7), None)
                    w7 = cand7["name"] if cand7 else ""
                    winners_list.append(("幸運獎7", w7, 200, "淨桿排名第 7 名" if w7 else ""))
                    if w7:
                        won_names.add(w7)

                    # 4. BB獎（倒數第二，差點>=15）
                    bb_winner = ""
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                break
                    winners_list.append(("BB獎", bb_winner, 500, "倒數第二名且差點>=15" if bb_winner else "無符合資格者"))
                    if bb_winner:
                        won_names.add(bb_winner)

                    # 5. 近洞、二近洞、三近洞（皆不受差點限制）
                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200, f"短洞第 {i+1} 洞最底端未劃掉簽名"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200, f"二近洞第 {i+1} 洞最底端未劃掉簽名"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200, f"三近洞第 {i+1} 洞最底端未劃掉簽名"))
                        if w:
                            won_names.add(w)

                    # 6. 博蒂獎（每人年度累計上限10隻）
                    birdie_winners = []
                    for p in participants:
                        avail = max(0, 10 - p["birdies_total"])
                        cnt = min(p["birdie"], avail)
                        for _ in range(cnt):
                            birdie_winners.append(p["name"])
                            won_names.add(p["name"])
                    for i in range(max(3, len(birdie_winners))):
                        w = birdie_winners[i] if i < len(birdie_winners) else ""
                        winners_list.append(("博蒂獎", w, 300, "年度累計上限10隻"))

                    # 7. 跳獎 5, 10, 15（不含20）
                    for j_rk in [5, 10, 15]:
                        cand_j = next((p for p in participants if p["rank"] == j_rk), None)
                        w = cand_j["name"] if cand_j else ""
                        winners_list.append((f"跳獎{j_rk}", w, 200, f"淨桿排名第 {j_rk} 名" if w else ""))
                        if w:
                            won_names.add(w)

                    # 8. 能量獎（前兩次未得獎且本次出席未得其他獎）
                    energy_winners = [p["name"] for p in participants if p["name"] not in won_names and p["miss_streak"] >= 2]
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300, "連續三次參賽均未獲其他獎項"))
                    else:
                        winners_list.append(("能量獎", "", 300, "本期無符合連槓三次者"))

                    # 9. 進步獎（總桿 <= 進步目標，本屆限領1次）
                    imp_winners = [p["name"] for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for iw in imp_winners:
                            winners_list.append(("進步獎", iw, 1000, "總桿達進步目標（本屆限領1次）"))
                            won_names.add(iw)
                    else:
                        winners_list.append(("進步獎", "", 1000, "本期無突破目標且未領過者"))

                    # 10. 老鷹獎
                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000, "低於標準桿2桿"))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000, ""))

                    total_prize_paid = sum(pr for _, w, pr, _ in winners_list if w)

                    # 整理全體會員總結資料（含總桿冠軍領取與進步獎領取狀態）
                    p_dict = {p["name"]: p for p in participants}
                    all_members_summary = []
                    for m in members:
                        p = p_dict.get(m["name"])
                        if p:
                            won_gross_new = 1 if (m["won_gross"] >= 1 or m["name"] == gross_champ) else 0
                            won_improve_new = 1 if (m["won_improve"] >= 1 or m["name"] in imp_winners) else 0
                            birdies_total_new = min(10, m["birdies_total"] + p["birdie"])
                            miss_streak_new = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            all_members_summary.append({
                                "row_num": m["row_num"],
                                "no": m["no"],
                                "name": m["name"],
                                "attended": True,
                                "rank": p["rank"],
                                "gross": p["gross"],
                                "hcp": m["hcp"],
                                "net": p["net"],
                                "new_hcp": p["new_hcp"],
                                "birdie": p["birdie"],
                                "birdies_total_new": birdies_total_new,
                                "miss_streak_new": miss_streak_new,
                                "won_gross_new": won_gross_new,
                                "won_improve_new": won_improve_new,
                            })
                        else:
                            all_members_summary.append({
                                "row_num": m["row_num"],
                                "no": m["no"],
                                "name": m["name"],
                                "attended": False,
                                "rank": 999,
                                "gross": None,
                                "hcp": m["hcp"],
                                "net": None,
                                "new_hcp": m["hcp"],
                                "birdie": 0,
                                "birdies_total_new": m["birdies_total"],
                                "miss_streak_new": m["miss_streak"],
                                "won_gross_new": 1 if m["won_gross"] >= 1 else 0,
                                "won_improve_new": 1 if m["won_improve"] >= 1 else 0,
                            })

                    # 排序 PDF 顯示：出席者按名次排前，請假者按編號排後
                    all_members_summary_sorted = sorted(all_members_summary, key=lambda x: (0 if x["attended"] else 1, x["rank"], x["no"]))

                    # 批次寫回 Google 試算表（僅 1 次 API 請求，徹底避免 429 限制）
                    gc = get_gspread_client()
                    sh = gc.open_by_url(st.secrets["SHEET_URL"])
                    ws_curr = sh.worksheets()[0]
                    ws_curr.update_title(current_tab_name)

                    batch_data = [
                        {"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{current_tab_name}例賽計分表"]]}
                    ]
                    for row in all_members_summary:
                        r = row["row_num"]
                        batch_data.append({"range": f"D{r}:E{r}", "values": [[row["gross"] if row["attended"] else "", row["hcp"]]]})
                        batch_data.append({"range": f"H{r}", "values": [[row["new_hcp"]]]})
                        batch_data.append({"range": f"K{r}", "values": [[row["birdie"] if (row["attended"] and row["birdie"] > 0) else ""]]})
                        batch_data.append({"range": f"U{r}:X{r}", "values": [[
                            row["won_gross_new"],
                            row["birdies_total_new"],
                            row["miss_streak_new"],
                            row["won_improve_new"]
                        ]]})

                    # 清空右側舊獎項列 (M3:Q28) 並寫入新獎項
                    award_rows = []
                    for idx in range(26):
                        if idx < len(winners_list):
                            aw_name, w_name, pr, _ = winners_list[idx]
                            award_rows.append([aw_name, w_name, "", pr, pr if w_name else ""])
                        else:
                            award_rows.append(["", "", "", "", ""])
                    batch_data.append({"range": "M3:Q28", "values": award_rows})
                    ws_curr.batch_update(batch_data, value_input_option="USER_ENTERED")

                    # 若有填寫下個月球場名稱，自動預建下個月分頁並帶入最新差點
                    if next_course.strip():
                        next_tab_name = f"{CHINESE_MONTHS[next_month_num]}{next_course.strip()}"
                        existing_titles = [w.title for w in sh.worksheets()]
                        if next_tab_name not in existing_titles:
                            ws_next = ws_curr.duplicate(insert_sheet_index=0, new_sheet_name=next_tab_name)
                            next_batch = [
                                {"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{next_tab_name}例賽計分表"]]}
                            ]
                            for row in all_members_summary:
                                r = row["row_num"]
                                next_batch.append({"range": f"D{r}:E{r}", "values": [["", row["new_hcp"]]]})
                                next_batch.append({"range": f"H{r}", "values": [[row["new_hcp"]]]})
                                next_batch.append({"range": f"K{r}", "values": [[""]]})
                            # 清空獎項得主欄 (N3:N28) 與實支欄 (Q3:Q28)
                            next_batch.append({"range": "N3:N28", "values": [[""] for _ in range(26)]})
                            next_batch.append({"range": "Q3:Q28", "values": [[""] for _ in range(26)]})
                            ws_next.batch_update(next_batch, value_input_option="USER_ENTERED")

                    # 同步暫存獎金金額到 session 與雲端財務表
                    st.session_state["stage1_prize_total"] = total_prize_paid
                    if "第17屆會費收支明細表" in [w.title for w in sh.worksheets()]:
                        ws_fin = sh.worksheet("第17屆會費收支明細表")
                        fin_row = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{fin_row}", "values": [[current_tab_name]]},
                            {"range": f"D{fin_row}", "values": [[total_prize_paid]]}
                        ], value_input_option="USER_ENTERED")

                    # 生成正式表格版 PDF
                    pdf_bytes = build_stage1_pdf(current_tab_name, winners_list, total_prize_paid, participants, all_members_summary_sorted)
                    st.session_state["stage1_pdf"] = pdf_bytes

                    # 生成 LINE 公告文字
                    line_msg = f"🏆【捷寶建築高爾夫球隊 {current_tab_name} 頒獎公告】🏆\n"
                    for aw_name, w_name, pr, _ in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr}元）\n"
                    line_msg += f"\n💰 本月實支球敘獎金合計：{total_prize_paid:,} 元\n"
                    line_msg += "\n📉【下月差點異動（僅前三名依章程調整）】\n"
                    any_hcp_change = False
                    for p in participants:
                        if p["new_hcp"] != p["hcp"]:
                            line_msg += f"• {p['name']}（第{p['rank']}名）：{p['hcp']} ➔ {p['new_hcp']}\n"
                            any_hcp_change = True
                    if not any_hcp_change:
                        line_msg += "• 本月無差點異動\n"
                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 差點 {p['hcp']} / 淨桿 {p['net']}\n"

                    st.session_state["stage1_line"] = line_msg
                    st.success(f"🎉 {current_tab_name} 結算完成並已自動寫回雲端！本月實支獎金合計：{total_prize_paid:,} 元")
                    if next_course.strip():
                        st.info(f"⏭️ 已自動為您預建下個月分頁【{CHINESE_MONTHS[next_month_num]}{next_course.strip()}】並帶入最新差點！")

                except Exception as e:
                    st.error(f"❌ 寫入雲端或計算時發生錯誤：{repr(e)}")

    if "stage1_pdf" in st.session_state:
        st.download_button(
            label=f"📥 下載《{current_tab_name} 成績總計與頒獎名單》正式 PDF 報表",
            data=st.session_state["stage1_pdf"],
            file_name=f"捷寶球隊_{current_tab_name}_成績與頒獎公告.pdf",
            mime="application/pdf"
        )
        st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=st.session_state.get("stage1_line", ""), height=280)

# ==========================================
# 第二階段：晚上回填財務與結算餘額
# ==========================================
with tab2:
    st.subheader(f"💰 {current_tab_name} 財務收支與結餘結算")
    if not has_sheet:
        st.error("請先確認 Google 試算表已連線！")
    else:
        try:
            gc = get_gspread_client()
            sh = gc.open_by_url(st.secrets["SHEET_URL"])
            sheet_titles = [w.title for w in sh.worksheets()]

            if "第17屆會費收支明細表" not in sheet_titles or "會員繳納會費表" not in sheet_titles:
                st.warning("⚠️ 雲端試算表尚未偵測到《第17屆會費收支明細表》或《會員繳納會費表》分頁，請確認已將兩個財務工作表匯入同一份試算表中。")
            else:
                ws_fin = sh.worksheet("第17屆會費收支明細表")
                ws_dues = sh.worksheet("會員繳納會費表")

                fin_vals = ws_fin.get_all_values()
                dues_vals = ws_dues.get_all_values()

                # 讀取上期結轉餘額（第5列為期初結轉餘額 H5，第5+month_num列為當月）
                prev_row_idx = 4 + (month_num - 1)  # 1月讀 index 4 (Excel第5列期初餘額)
                prev_bal = parse_num(fin_vals[prev_row_idx][7]) if len(fin_vals) > prev_row_idx and len(fin_vals[prev_row_idx]) > 7 else 0

                # 從《會員繳納會費表》自動加總對應月份實收會費（1月在E欄 index 4）
                dues_col_idx = 3 + month_num
                dues_income = 0
                for r_i in range(4, min(26, len(dues_vals))):
                    if len(dues_vals[r_i]) > dues_col_idx:
                        dues_income += parse_num(dues_vals[r_i][dues_col_idx])

                # 讀取雲端已存或白天結算的獎金
                curr_fin_row_idx = 4 + month_num
                cloud_prize = parse_num(fin_vals[curr_fin_row_idx][3]) if len(fin_vals) > curr_fin_row_idx and len(fin_vals[curr_fin_row_idx]) > 3 else 0
                default_prize = st.session_state.get("stage1_prize_total", cloud_prize)

                st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額 **{prev_bal:,} 元** ｜ 本月會費收入 **{dues_income:,} 元**")

                e1, e2, e3 = st.columns(3)
                with e1:
                    prize_cost = st.number_input("支出(1)：球敘獎金（元）", min_value=0, value=int(default_prize), step=100)
                with e2:
                    dining_cost = st.number_input("支出(2)：球敘餐飲（元）", min_value=0, value=0, step=100)
                with e3:
                    misc_cost = st.number_input("支出(3)：球敘雜支（元）", min_value=0, value=0, step=100)

                if st.button("💾 儲存財務支出並產出《本期花費結餘與累計收支》PDF", type="primary"):
                    with st.spinner("正在寫回雲端財務明細表並生成 PDF 報表..."):
                        net_change = dues_income - (prize_cost + dining_cost + misc_cost)
                        ending_bal = prev_bal + net_change

                        excel_row = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{excel_row}:H{excel_row}", "values": [[
                                current_tab_name,
                                dues_income,
                                prize_cost,
                                dining_cost,
                                misc_cost,
                                net_change,
                                ending_bal
                            ]]}
                        ], value_input_option="USER_ENTERED")

                        # 重新讀取最新 1~12 月收支表製作總覽
                        updated_fin = ws_fin.get_all_values()
                        fin_rows_for_pdf = []
                        # 期初列
                        fin_rows_for_pdf.append([
                            "期初", "第16屆結轉", "-", "-", "-", "-", "-",
                            f"{parse_num(updated_fin[4][7]):,}" if len(updated_fin) > 4 and len(updated_fin[4]) > 7 else "0"
                        ])
                        for m_i in range(1, 13):
                            r_idx = 4 + m_i
                            if len(updated_fin) > r_idx:
                                r = updated_fin[r_idx]
                                m_lbl = f"{m_i}月"
                                c_lbl = r[1] if len(r) > 1 and r[1] else "-"
                                inc_v = f"{parse_num(r[2]):,}" if len(r) > 2 and str(r[2]).strip() != "" else "0"
                                p_v = f"{parse_num(r[3]):,}" if len(r) > 3 and str(r[3]).strip() != "" else "0"
                                d_v = f"{parse_num(r[4]):,}" if len(r) > 4 and str(r[4]).strip() != "" else "0"
                                m_v = f"{parse_num(r[5]):,}" if len(r) > 5 and str(r[5]).strip() != "" else "0"
                                net_v = f"{parse_num(r[6]):+,}" if len(r) > 6 and str(r[6]).strip() != "" else "0"
                                bal_v = f"{parse_num(r[7]):,}" if len(r) > 7 and str(r[7]).strip() != "" else "-"
                                fin_rows_for_pdf.append([m_lbl, c_lbl, inc_v, p_v, d_v, m_v, net_v, bal_v])

                        pdf2_bytes = build_stage2_pdf(
                            current_tab_name, month_num, prev_bal, dues_income,
                            prize_cost, dining_cost, misc_cost, net_change, ending_bal, fin_rows_for_pdf
                        )
                        st.session_state["stage2_pdf"] = pdf2_bytes

                        fin_line = (
                            f"💰【捷寶建築高爾夫球隊 {current_tab_name} 財務收支快報】💰\n"
                            f"• 上期結轉餘額：{prev_bal:,} 元\n"
                            f"• 本月會費收入：+{dues_income:,} 元\n"
                            f"• 支出(1) 球敘獎金：-{prize_cost:,} 元\n"
                            f"• 支出(2) 球敘餐飲：-{dining_cost:,} 元\n"
                            f"• 支出(3) 球敘雜支：-{misc_cost:,} 元\n"
                            f"• 本月收支淨額：{net_change:+,} 元\n"
                            f"📌 結算後最新球隊總餘額：{ending_bal:,} 元"
                        )
                        st.session_state["stage2_line"] = fin_line
                        st.success(f"🎉 財務結算完成！結算後最新球隊總餘額：**{ending_bal:,} 元**")

        except Exception as e:
            st.error(f"❌ 自動讀取或寫入雲端財務資料失敗：{repr(e)}")

    if "stage2_pdf" in st.session_state:
        st.download_button(
            label=f"📥 下載《{current_tab_name} 本期花費結餘與累計收支》PDF 報表",
            data=st.session_state["stage2_pdf"],
            file_name=f"捷寶球隊_{current_tab_name}_財務收支報表.pdf",
            mime="application/pdf"
        )
        st.text_area("📋 點擊右上角複製財務快報貼到 LINE 群組：", value=st.session_state.get("stage2_line", ""), height=200)
