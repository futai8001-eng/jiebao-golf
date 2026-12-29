import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, re, time

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

CN_MONTHS = ["", "一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"]

def parse_num(val):
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        return int(round(val))
    s = re.sub(r"[^\d.-]", "", str(val))
    try:
        return int(round(float(s))) if s else 0
    except:
        return 0

def split_names(text):
    if not text:
        return []
    return [x.strip() for x in re.split(r"[,，、;；\s]+", str(text)) if x.strip()]

def round_half_up(n):
    return int(n + 0.5) if n >= 0 else -int(-n + 0.5)

def get_gcp_credentials():
    raw_creds = dict(st.secrets["gcp_service_account"])
    raw_creds["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    raw_creds["token_uri"] = "https://oauth2.googleapis.com/token"
    raw_creds["auth_provider_x509_cert_url"] = "https://www.googleapis.com/oauth2/v1/certs"
    proj_id = raw_creds.get("project_id", "even-equinox-519108-c2")
    raw_creds["client_email"] = f"golf-bot@{proj_id}.iam.gserviceaccount.com"
    raw_creds["client_x509_cert_url"] = f"https://www.googleapis.com/robot/v1/metadata/x509/golf-bot%40{proj_id}.iam.gserviceaccount.com"
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    return Credentials.from_service_account_info(raw_creds, scopes=scopes)

def connect_sheet():
    creds = get_gcp_credentials()
    gc = gspread.authorize(creds)
    sheet_url = st.secrets["SHEET_URL"].strip()
    return gc.open_by_url(sheet_url)

# 側邊欄設定
with st.sidebar:
    st.header("⚙️ 雲端連線與賽程設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    if default_key:
        st.success("✅ AI 辨識金鑰已自動載入")
        api_key = default_key
    else:
        api_key = st.text_input("Google Gemini API Key", type="password")

    if hasattr(st, "secrets") and "SHEET_URL" in st.secrets:
        st.success("✅ Google 試算表已自動連線")
    else:
        st.error("❌ 尚未設定 SHEET_URL")

    st.divider()
    st.subheader("📅 本次球敘設定")
    month_num = st.number_input("本次月份（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興")
    month_label = f"{CN_MONTHS[month_num]}{course_name.strip()}"
    st.info(f"📌 本次分頁名稱：**{month_label}**")

    st.divider()
    st.subheader("⏭️ 預約下個月賽程（選填）")
    next_month_num = 1 if month_num == 12 else month_num + 1
    next_course = st.text_input(f"下個月（{CN_MONTHS[next_month_num]}）球場名稱", placeholder="例如：美麗華")
    next_tab_label = f"{CN_MONTHS[next_month_num]}{next_course.strip()}" if next_course.strip() else ""
    if next_tab_label:
        st.caption(f"✨ 結算後將自動預建分頁：**{next_tab_label}** 並帶入最新差點")

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def build_score_pdf(month_label, winners_list, participants, absent_members, total_prize_paid):
    pdf = FPDF()
    pdf.add_page()
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
    has_font = os.path.exists(font_path)
    if has_font:
        pdf.add_font("NotoSans", "", font_path)
        pdf.set_font("NotoSans", size=15)
    else:
        pdf.set_font("Helvetica", size=15)

    pdf.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆 {month_label} 成績總計與頒獎名單", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(2)

    if has_font:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 8, "一、本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT")

    if has_font:
        pdf.set_font("NotoSans", size=9)
    col_w = [38, 42, 30, 80]
    headers = ["獎項名稱", "獲獎會員", "獎金(元)", "獲獎依據 / 備註"]
    pdf.set_fill_color(230, 238, 248)
    for i, h in enumerate(headers):
        pdf.cell(col_w[i], 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for aw_name, w_name, pr, note in winners_list:
        pdf.cell(col_w[0], 6.5, aw_name, border=1, align="C")
        pdf.cell(col_w[1], 6.5, w_name if w_name else "從缺", border=1, align="C")
        pdf.cell(col_w[2], 6.5, f"{pr:,}" if w_name else "-", border=1, align="R")
        pdf.cell(col_w[3], 6.5, note, border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(245, 245, 245)
    pdf.cell(col_w[0] + col_w[1], 7, "本月實支獎金總計", border=1, align="C", fill=True)
    pdf.cell(col_w[2], 7, f"{total_prize_paid:,}", border=1, align="R", fill=True)
    pdf.cell(col_w[3], 7, "已同步寫入雲端資料庫", border=1, align="L", fill=True)
    pdf.ln(10)

    if has_font:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 8, "二、全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT")

    if has_font:
        pdf.set_font("NotoSans", size=8.5)
    s_w = [14, 24, 18, 18, 18, 18, 26, 16, 18, 20]
    s_headers = ["名次", "姓名", "總桿", "原差點", "淨桿", "新差點", "差點調整", "博蒂", "累計博蒂", "連槓次數"]
    pdf.set_fill_color(230, 238, 248)
    for i, h in enumerate(s_headers):
        pdf.cell(s_w[i], 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for p in participants:
        diff = p["new_hcp"] - p["hcp"]
        diff_str = f"{diff:+d}" if diff != 0 else "0"
        row_vals = [
            str(p["rank"]), p["name"], str(p["gross"]), str(p["hcp"]),
            str(p["net"]), str(p["new_hcp"]), diff_str,
            str(p["birdie"]), str(p["new_birdie_total"]), str(p["new_miss_streak"])
        ]
        for i, val in enumerate(row_vals):
            pdf.cell(s_w[i], 6, val, border=1, align="C")
        pdf.ln()

    for m in absent_members:
        row_vals = [
            "請假", m["name"], "-", str(m["hcp"]),
            "-", str(m["hcp"]), "0",
            "-", str(m["birdies_total"]), str(m["miss_streak"])
        ]
        for i, val in enumerate(row_vals):
            pdf.cell(s_w[i], 6, val, border=1, align="C")
        pdf.ln()

    return bytes(pdf.output())

def build_finance_pdf(month_label, month_num, prev_bal, dues_income, prize_cost, dining_cost, misc_cost, net_change, new_bal, fin_rows):
    pdf = FPDF()
    pdf.add_page()
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
    has_font = os.path.exists(font_path)
    if has_font:
        pdf.add_font("NotoSans", "", font_path)
        pdf.set_font("NotoSans", size=15)
    else:
        pdf.set_font("Helvetica", size=15)

    pdf.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆 {month_label} 財務收支與結餘報表", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(3)

    if has_font:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 8, "一、本期花費與球隊會費結餘明細", new_x="LMARGIN", new_y="NEXT")

    if has_font:
        pdf.set_font("NotoSans", size=9.5)
    f_w = [60, 45, 85]
    f_headers = ["財務項目", "金額(元)", "說明"]
    pdf.set_fill_color(230, 238, 248)
    for i, h in enumerate(f_headers):
        pdf.cell(f_w[i], 7.5, h, border=1, align="C", fill=True)
    pdf.ln()

    fin_items = [
        ("上期結轉餘額（含期初）", f"{prev_bal:,}", "承接上月累計結餘"),
        ("本月實收會員會費", f"+{dues_income:,}", "自動加總雲端《會員繳納會費表》本月入帳"),
        ("支出(1)：每月球敘獎金", f"-{prize_cost:,}", "第一階段球敘現場實際頒發獎金"),
        ("支出(2)：球敘餐飲", f"-{dining_cost:,}", "晚宴餐敘費用"),
        ("支出(3)：球敘雜支", f"-{misc_cost:,}", "球敘雜項支出"),
        ("本月收支淨額", f"{net_change:+,}", "本月會費收入減去三項支出"),
        ("結算後最新球隊總餘額", f"{new_bal:,}", "滾動結轉至下月期初餘額")
    ]
    for idx, (item, amt, desc) in enumerate(fin_items):
        fill = idx in (0, 6)
        if fill:
            pdf.set_fill_color(245, 247, 250)
        pdf.cell(f_w[0], 7, item, border=1, align="L", fill=fill)
        pdf.cell(f_w[1], 7, amt, border=1, align="R", fill=fill)
        pdf.cell(f_w[2], 7, desc, border=1, align="L", fill=fill)
        pdf.ln()

    pdf.ln(8)
    if has_font:
        pdf.set_font("NotoSans", size=11)
    pdf.cell(0, 8, "二、第17屆（1～12月）累計收支總覽表", new_x="LMARGIN", new_y="NEXT")

    if has_font:
        pdf.set_font("NotoSans", size=8)
    y_w = [16, 28, 24, 24, 24, 22, 24, 28]
    y_headers = ["月份", "球場/摘要", "會費收入", "獎金支出", "餐飲支出", "雜支支出", "當月淨額", "累計結餘"]
    pdf.set_fill_color(230, 238, 248)
    for i, h in enumerate(y_headers):
        pdf.cell(y_w[i], 7, h, border=1, align="C", fill=True)
    pdf.ln()

    for r_data in fin_rows:
        for i, val in enumerate(r_data):
            align = "C" if i <= 1 else "R"
            pdf.cell(y_w[i], 6, str(val), border=1, align=align)
        pdf.ln()

    return bytes(pdf.output())

# 兩階段分頁設計
tab1, tab2 = st.tabs([
    "🏆 第一階段：球場現場成績統計與頒獎",
    "💰 第二階段：晚上回填財務支出與結算餘額"
])

# ==========================================
# TAB 1：球場現場成績統計與頒獎
# ==========================================
with tab1:
    st.subheader("1️⃣ 上傳比賽照片（成績單與近洞旗幟分開上傳）")
    c_sc, c_n1, c_n2, c_n3 = st.columns(4)
    with c_sc:
        score_imgs = st.file_uploader("📋 球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="up_sc")
    with c_n1:
        near1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="up_n1")
    with c_n2:
        near2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="up_n2")
    with c_n3:
        near3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="up_n3")

    if st.button("🚀 自動抓取雲端會員資料並開始 AI 判讀", type="primary"):
        if not api_key:
            st.error("請先在左側設定或輸入 Gemini API Key！")
        else:
            with st.spinner("正在連線雲端讀取會員最新差點，並讓 AI 判讀照片..."):
                step_info = "連線 Google 試算表"
                try:
                    sh = connect_sheet()
                    ws_prev = sh.get_worksheet(0)
                    all_vals = ws_prev.get_all_values()

                    step_info = "解析會員名單與最新差點"
                    members = []
                    for r_idx in range(2, len(all_vals)):
                        row = all_vals[r_idx]
                        if len(row) < 5:
                            continue
                        no_str = str(row[0]).strip()
                        name = str(row[1]).strip()
                        if no_str.isdigit() and name:
                            hcp_orig = parse_num(row[4])
                            hcp_new_prev = parse_num(row[7]) if len(row) > 7 and str(row[7]).strip() != "" else None
                            active_hcp = hcp_new_prev if hcp_new_prev is not None else hcp_orig
                            members.append({
                                "row": r_idx + 1,
                                "no": int(no_str),
                                "name": name,
                                "target": parse_num(row[2]) or 999,
                                "hcp": active_hcp,
                                "birth": parse_num(row[18]) if len(row) > 18 and parse_num(row[18]) > 1900 else 1970,
                                "won_gross": parse_num(row[20]) if len(row) > 20 else 0,
                                "birdies_total": parse_num(row[21]) if len(row) > 21 else 0,
                                "miss_streak": parse_num(row[22]) if len(row) > 22 else 0,
                                "won_improve": parse_num(row[23]) if len(row) > 23 else 0,
                            })

                    step_info = "呼叫 Gemini AI 判讀照片"
                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊統計官。現有 {len(members)} 位正式會員名單為：{member_names}。
                    我會依序提供四個類別的照片（各有文字標籤標示類別）：
                    1. 【球場成績單照片】：抓出每位球員的 name（若筆畫微差請自動對齊最接近的正式會員本名；不在名單內則標記 is_guest:true）、gross（18洞總桿整數）、birdie（隻數）、eagle（隻數）、hole_in_one（隻數）。
                    2. 【近洞獎旗幟照片】（應有4名）、【二近洞獎旗幟照片】（應有2名）、【三近洞獎旗幟照片】（應有2名）：
                       重要規則：旗面上方舊簽名會被橫線劃掉，請完全忽略被劃掉的名字，只抓取每支旗面「最下面（最底端）未被劃掉」的簽名作為得獎者（近洞/二近洞/三近洞皆不受差點限制）。若字跡潦草請寫 "待確認:猜測名字"。
                    請嚴格回傳純 JSON 格式（不要有 markdown 標記）：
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
                            if any(k in str(ce) for k in ["429", "RESOURCE_EXHAUSTED", "404", "NOT_FOUND"]):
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
                    st.session_state["prev_tab_name"] = ws_prev.title
                    st.success(f"✅ 已從雲端《{ws_prev.title}》讀取 {len(members)} 位會員最新差點，並完成 AI 照片判讀！")

                except Exception as e:
                    err_detail = repr(e)
                    st.error(f"❌ 在【{step_info}】階段發生錯誤：{err_detail}")

    if "ai_data" in st.session_state:
        data = st.session_state["ai_data"]
        members = st.session_state["members"]

        if data.get("warnings"):
            for w in data["warnings"]:
                st.warning(f"⚠️ AI 提醒：{w}")

        st.subheader("2️⃣ 核對與微調 AI 辨識結果")
        edited_scores = st.data_editor(data.get("scores", []), num_rows="dynamic", use_container_width=True)

        n_col1, n_col2, n_col3 = st.columns(3)
        with n_col1:
            near1_str = st.text_input("近洞獎（4名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_1", [])))
        with n_col2:
            near2_str = st.text_input("二近洞獎（2名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_2", [])))
        with n_col3:
            near3_str = st.text_input("三近洞獎（2名，不受差點限制）", value=",".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單", type="primary"):
            with st.spinner("正在計算排名、新差點與獎項，並批次寫回 Google 試算表..."):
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

                    # 章程差點調整：僅限前三名；總扣減 = 名次扣減 + 四捨五入後的低於72桿比例加扣；新差點 = 原差點 - 總扣減
                    def calc_new_hcp(p):
                        rk = p["rank"]
                        if rk > 3:
                            return p["hcp"], "未調整(第4名以後)"
                        h = p["hcp"]
                        net = p["net"]
                        under_par = max(0, 72 - net)
                        if h <= 9:
                            rank_ded = {1: 1, 2: 0, 3: 0}.get(rk, 0)
                            par_ded = round_half_up(under_par * 0.25)
                        elif h <= 18:
                            rank_ded = {1: 2, 2: 1, 3: 0}.get(rk, 0)
                            par_ded = round_half_up(under_par * (1 / 3))
                        elif h <= 27:
                            rank_ded = {1: 3, 2: 2, 3: 1}.get(rk, 0)
                            par_ded = round_half_up(under_par * 0.5)
                        else:
                            rank_ded = {1: 4, 2: 3, 3: 2}.get(rk, 0)
                            par_ded = round_half_up(under_par * 1.0)
                        total_ded = min(10, rank_ded + par_ded)
                        reason = f"第{rk}名(-{rank_ded})" + (f"+低標準(-{par_ded})" if par_ded > 0 else "")
                        return max(0, h - total_ded), reason

                    for p in participants:
                        p["new_hcp"], p["hcp_reason"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    if gross_champ:
                        winners_list.append(("總桿冠軍", gross_champ, 800, f"總桿 {eligible_gross[0]['gross']} 桿（年度限領一次）"))
                        won_names.add(gross_champ)

                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        wp = next((p for p in participants if p["rank"] == rk), None)
                        w = wp["name"] if wp else ""
                        note = f"淨桿 {wp['net']} 桿（原差點 {wp['hcp']}）" if wp else "-"
                        winners_list.append((title, w, prize, note))
                        if w:
                            won_names.add(w)

                    w7_p = next((p for p in participants if p["rank"] == 7), None)
                    w7 = w7_p["name"] if w7_p else ""
                    winners_list.append(("幸運獎7", w7, 200, f"淨桿第 7 名（{w7_p['net']} 桿）" if w7_p else "人數不足"))
                    if w7:
                        won_names.add(w7)

                    bb_winner = ""
                    bb_note = "無符合差點>=15者"
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                bb_note = f"倒數第2名（原差點 {cand['hcp']} >= 15）"
                                break
                    winners_list.append(("BB獎", bb_winner, 500, bb_note))
                    if bb_winner:
                        won_names.add(bb_winner)

                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200, f"近洞獎第 {i+1} 洞"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200, f"二近洞第 {i+1} 洞"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200, f"三近洞第 {i+1} 洞"))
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
                        winners_list.append(("博蒂獎", w, 300, "整屆累計上限 10 隻"))

                    for j_rk in [5, 10, 15]:
                        jp = next((p for p in participants if p["rank"] == j_rk), None)
                        w = jp["name"] if jp else ""
                        winners_list.append((f"跳獎{j_rk}", w, 200, f"淨桿第 {j_rk} 名" if jp else "人數不足從缺"))
                        if w:
                            won_names.add(w)

                    energy_winners = [p["name"] for p in participants if p["name"] not in won_names and p["miss_streak"] >= 2]
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300, "前兩次未得獎，本次獲頒並歸零"))
                    else:
                        winners_list.append(("能量獎", "", 300, "本月無人達連槓兩次門檻"))

                    imp_winners = [p["name"] for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for iw in imp_winners:
                            winners_list.append(("進步獎", iw, 1000, "突破進步目標桿數（年度限領一次）"))
                            won_names.add(iw)
                    else:
                        winners_list.append(("進步獎", "", 1000, "本月無人突破目標"))

                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000, "單洞低於標準桿 2 桿"))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000, "本月無人打出老鷹"))

                    total_prize_paid = sum(pr for _, w, pr, _ in winners_list if w)
                    st.session_state["latest_prize_total"] = total_prize_paid

                    # 批次寫入 Google 試算表（大幅減少 API 寫入請求次數，完全避免 429 Quota exceeded）
                    sh = connect_sheet()
                    ws = sh.get_worksheet(0)

                    # 使用 batch_update 合併所有儲存格修改成單次 API 請求！
                    batch_data = [
                        {"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表"]]}
                    ]

                    p_dict = {p["name"]: p for p in participants}
                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            new_b_tot = min(10, m["birdies_total"] + p["birdie"])
                            new_streak = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            p["new_birdie_total"] = new_b_tot
                            p["new_miss_streak"] = new_streak

                            batch_data.append({"range": f"D{r}", "values": [[p["gross"]]]})
                            batch_data.append({"range": f"H{r}", "values": [[p["new_hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[p["birdie"] if p["birdie"] > 0 else ""]]})
                            batch_data.append({"range": f"U{r}:X{r}", "values": [[
                                1 if m["name"] == gross_champ else m["won_gross"],
                                new_b_tot,
                                new_streak,
                                1 if m["name"] in imp_winners else m["won_improve"]
                            ]]})
                        else:
                            batch_data.append({"range": f"D{r}", "values": [[""]]})
                            batch_data.append({"range": f"H{r}", "values": [[m["hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[""]]})

                    # 獎項明細表也用區塊一次寫入
                    award_rows = []
                    for aw_name, w_name, pr, _ in winners_list:
                        award_rows.append([aw_name, w_name, "", pr, pr if w_name else ""])
                    end_aw_row = 3 + len(award_rows) - 1
                    batch_data.append({"range": f"M3:Q{end_aw_row}", "values": award_rows})

                    # 執行單次批次寫入（只耗用 1 次 Write request！）
                    ws.batch_update(batch_data, value_input_option="USER_ENTERED")
                    if ws.title != month_label:
                        ws.update_title(month_label)

                    # 若有填寫下個月球場名稱，複製預建下個月分頁並帶入最新差點
                    if next_tab_label:
                        existing_titles = [s.title for s in sh.worksheets()]
                        if next_tab_label in existing_titles:
                            sh.del_worksheet(sh.worksheet(next_tab_label))
                        ws_next = ws.duplicate(insert_sheet_index=0, new_sheet_name=next_tab_label)
                        next_batch = [
                            {"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{next_tab_label}例賽計分表"]]}
                        ]
                        for m in members:
                            r = m["row"]
                            p = p_dict.get(m["name"])
                            next_hcp = p["new_hcp"] if p else m["hcp"]
                            next_batch.append({"range": f"D{r}:E{r}", "values": [["", next_hcp]]})
                            next_batch.append({"range": f"H{r}", "values": [[""]]})
                            next_batch.append({"range": f"K{r}", "values": [[""]]})
                        clear_awards = [["", "", "", "", ""] for _ in range(len(award_rows))]
                        next_batch.append({"range": f"N3:Q{end_aw_row}", "values": [["", "", "", ""] for _ in range(len(award_rows))]})
                        ws_next.batch_update(next_batch, value_input_option="USER_ENTERED")

                    # 同步將白天獎金總額暫存至《第17屆會費收支明細表》
                    if "第17屆會費收支明細表" in [s.title for s in sh.worksheets()]:
                        ws_fin = sh.worksheet("第17屆會費收支明細表")
                        fin_row = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{fin_row}", "values": [[month_label]]},
                            {"range": f"D{fin_row}", "values": [[total_prize_paid]]}
                        ], value_input_option="USER_ENTERED")

                    st.success(f"🎉 第一階段結算完成！本月實支獎金總計：{total_prize_paid:,} 元（已批次寫回雲端{f'，並預建下月分頁《{next_tab_label}》' if next_tab_label else ''}）")

                    line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 成績與頒獎公告】🏆\n"
                    for aw_name, w_name, pr, _ in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr:,}元）\n"
                    line_msg += f"💰 本月實支獎金小計：{total_prize_paid:,} 元\n"

                    line_msg += "\n📉【下月差點異動】\n"
                    moved = [p for p in participants if p["new_hcp"] != p["hcp"]]
                    if moved:
                        for p in moved:
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}（{p['hcp_reason']}）\n"
                    else:
                        line_msg += "• 本月無人調整差點\n"

                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 差點 {p['hcp']} / 淨桿 {p['net']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=280)

                    score_pdf_bytes = build_score_pdf(month_label, winners_list, participants, absent_members, total_prize_paid)
                    st.download_button(
                        label="📥 下載《成績總計與頒獎名單》PDF 報表",
                        data=score_pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_成績總計與頒獎名單.pdf",
                        mime="application/pdf"
                    )

                except Exception as e:
                    st.error(f"❌ 結算寫入雲端時發生錯誤：{repr(e)}")

# ==========================================
# TAB 2：晚上回填財務支出與結算餘額
# ==========================================
with tab2:
    st.subheader(f"💰 {month_label} 財務支出回填與結餘結算")
    st.caption("晚宴結帳後，只需在下方輸入「獎金、餐飲、雜支」三項支出，系統會自動抓取雲端期初餘額與會費收入並產出財務 PDF 報表。")

    try:
        sh_fin = connect_sheet()
        sheet_names = [s.title for s in sh_fin.worksheets()]

        if "第17屆會費收支明細表" not in sheet_names:
            st.warning("⚠️ 雲端試算表尚未偵測到《第17屆會費收支明細表》分頁，請確認已將財務工作表匯入同一份試算表中。")
        else:
            ws_fin = sh_fin.worksheet("第17屆會費收支明細表")
            fin_vals = ws_fin.get_all_values()

            prev_bal = 0
            for r_idx in range(4, 4 + month_num):
                if r_idx < len(fin_vals) and len(fin_vals[r_idx]) >= 8:
                    v = parse_num(fin_vals[r_idx][7])
                    if v != 0 or r_idx == 4:
                        prev_bal = v

            dues_income = 0
            if "會員繳納會費表" in sheet_names:
                ws_dues = sh_fin.worksheet("會員繳納會費表")
                dues_vals = ws_dues.get_all_values()
                col_idx = 3 + month_num
                for r_idx in range(4, len(dues_vals)):
                    row = dues_vals[r_idx]
                    if len(row) > 1 and str(row[0]).strip().isdigit():
                        if len(row) > col_idx:
                            dues_income += parse_num(row[col_idx])

            fin_row_idx = 4 + month_num
            saved_prize = parse_num(fin_vals[fin_row_idx][3]) if fin_row_idx < len(fin_vals) and len(fin_vals[fin_row_idx]) > 3 else 0
            saved_dining = parse_num(fin_vals[fin_row_idx][4]) if fin_row_idx < len(fin_vals) and len(fin_vals[fin_row_idx]) > 4 else 0
            saved_misc = parse_num(fin_vals[fin_row_idx][5]) if fin_row_idx < len(fin_vals) and len(fin_vals[fin_row_idx]) > 5 else 0
            default_prize = st.session_state.get("latest_prize_total", saved_prize)

            st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額 **{prev_bal:,} 元** ｜ 本月會費收入 **{dues_income:,} 元**")

            f1, f2, f3 = st.columns(3)
            with f1:
                prize_input = st.number_input("支出(1)：球敘獎金金額", min_value=0, value=int(default_prize), step=100)
            with f2:
                dining_input = st.number_input("支出(2)：球敘餐飲金額", min_value=0, value=int(saved_dining), step=100)
            with f3:
                misc_input = st.number_input("支出(3)：球敘雜支金額", min_value=0, value=int(saved_misc), step=100)

            if st.button("💾 儲存本月財務支出並產出《財務收支與結餘》PDF", type="primary"):
                with st.spinner("正在計算最新結餘並寫回雲端《第17屆會費收支明細表》..."):
                    target_row = 5 + month_num
                    ws_fin.batch_update([
                        {"range": f"B{target_row}:F{target_row}", "values": [[month_label, dues_income, prize_input, dining_input, misc_input]]}
                    ], value_input_option="USER_ENTERED")

                    time.sleep(0.8)
                    updated_fin_vals = ws_fin.get_all_values()
                    fin_rows_for_pdf = []
                    running_bal = parse_num(updated_fin_vals[4][7]) if len(updated_fin_vals) > 4 and len(updated_fin_vals[4]) >= 8 else prev_bal
                    fin_rows_for_pdf.append(["期初", "第16屆結轉", "-", "-", "-", "-", "-", f"{running_bal:,}"])

                    for m_i in range(1, 13):
                        r_i = 4 + m_i
                        if r_i < len(updated_fin_vals):
                            r_arr = updated_fin_vals[r_i]
                            m_str = r_arr[0] if len(r_arr) > 0 else f"{m_i}月"
                            desc_str = r_arr[1] if len(r_arr) > 1 else ""
                            inc_v = parse_num(r_arr[2]) if len(r_arr) > 2 else 0
                            p_v = parse_num(r_arr[3]) if len(r_arr) > 3 else 0
                            d_v = parse_num(r_arr[4]) if len(r_arr) > 4 else 0
                            m_v = parse_num(r_arr[5]) if len(r_arr) > 5 else 0
                            net_v = inc_v - (p_v + d_v + m_v)
                            if desc_str or inc_v > 0 or p_v > 0 or d_v > 0 or m_v > 0:
                                running_bal += net_v
                                fin_rows_for_pdf.append([
                                    m_str, desc_str, f"{inc_v:,}", f"{p_v:,}", f"{d_v:,}", f"{m_v:,}",
                                    f"{net_v:+,}", f"{running_bal:,}"
                                ])
                            else:
                                fin_rows_for_pdf.append([m_str, "-", "-", "-", "-", "-", "-", "-"])

                    net_change = dues_income - (prize_input + dining_input + misc_input)
                    new_bal = prev_bal + net_change

                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("上期結轉餘額", f"{prev_bal:,} 元")
                    m2.metric("本月會費收入", f"+{dues_income:,} 元")
                    m3.metric("本月三項總支出", f"-{(prize_input + dining_input + misc_input):,} 元")
                    m4.metric("最新球隊總餘額", f"{new_bal:,} 元", delta=f"{net_change:+,} 元")

                    fin_line_msg = (
                        f"💰【捷寶建築高爾夫球隊 {month_label} 財務收支快報】💰\n"
                        f"• 上期結轉餘額：{prev_bal:,} 元\n"
                        f"• 本月會費收入：+{dues_income:,} 元\n"
                        f"• 支出(1) 球敘獎金：-{prize_input:,} 元\n"
                        f"• 支出(2) 球敘餐飲：-{dining_input:,} 元\n"
                        f"• 支出(3) 球敘雜支：-{misc_input:,} 元\n"
                        f"• 本月收支淨額：{net_change:+,} 元\n"
                        f"🏦 結算後最新球隊總餘額：{new_bal:,} 元"
                    )
                    st.text_area("📋 點擊右上角複製，可直接貼到群組公布財務：", value=fin_line_msg, height=200)

                    fin_pdf_bytes = build_finance_pdf(
                        month_label, month_num, prev_bal, dues_income,
                        prize_input, dining_input, misc_input, net_change, new_bal, fin_rows_for_pdf
                    )
                    st.download_button(
                        label="📥 下載《本期花費結餘與1~12月累計收支》PDF 報表",
                        data=fin_pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_財務收支與結餘報表.pdf",
                        mime="application/pdf"
                    )

    except Exception as e:
        st.error(f"❌ 讀取或寫入雲端財務資料失敗：{repr(e)}")
