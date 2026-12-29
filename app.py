import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, time, re

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

CN_MONTHS = ["", "一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"]

def parse_num(val):
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        return int(round(val))
    s = re.sub(r"[^\d\-]", "", str(val))
    try:
        return int(s) if s and s != "-" else 0
    except:
        return 0

def get_gspread_client():
    creds_dict = dict(st.secrets["gcp_service_account"])
    # 自動修復因複製貼上導致的網址格式偏差
    if "token_uri" not in creds_dict or "oauth2.googleapis.com/token" not in str(creds_dict["token_uri"]):
        creds_dict["token_uri"] = "https://oauth2.googleapis.com/token"
    if "auth_uri" not in creds_dict or "accounts.google.com" not in str(creds_dict["auth_uri"]):
        creds_dict["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    if "client_email" in creds_dict and "https://" in str(creds_dict["client_email"]):
        pid = creds_dict.get("project_id", "even-equinox-519108-c2")
        creds_dict["client_email"] = f"golf-bot@{pid}.iam.gserviceaccount.com"
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

# 側邊欄設定
with st.sidebar:
    st.header("⚙️ 系統與賽程設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("Google Gemini API Key", value=default_key, type="password")
    if api_key:
        st.success("✅ AI 辨識金鑰已自動載入")

    sheet_url = st.secrets.get("SHEET_URL", "") if hasattr(st, "secrets") else ""
    if sheet_url:
        st.success("✅ Google 試算表已自動連線")
    else:
        sheet_url = st.text_input("貼上 Google 試算表網址")

    st.divider()
    st.subheader("📅 本次球敘設定")
    month_num = st.number_input("本次月份（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興")
    month_label = f"{CN_MONTHS[month_num]}{course_name.strip()}"
    st.info(f"📌 本次工作表名稱：**{month_label}**")

    st.subheader("⏭️ 預約下個月賽程（選填）")
    next_course = st.text_input("下個月球場名稱（自動預建分頁並帶入新差點）", placeholder="例如：美麗華")
    next_m = 1 if month_num == 12 else month_num + 1
    next_label = f"{CN_MONTHS[next_m]}{next_course.strip()}" if next_course.strip() else ""
    if next_label:
        st.caption(f"將自動在試算表最前方預建：**{next_label}**")

def resize_image_for_api(uploaded_file, max_size=1400):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def find_font_path():
    candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKtc-Regular.otf",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

def build_score_pdf(month_label, winners_list, participants, all_members_summary, total_prize_paid):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    fp = find_font_path()
    if fp:
        pdf.add_font("CJK", "", fp)
        pdf.set_font("CJK", size=14)
    else:
        pdf.set_font("Helvetica", size=14)

    pdf.set_fill_color(24, 58, 92)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 11, f"捷寶建築高爾夫球隊 第17屆【{month_label}】成績總計與頒獎公告", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)
    pdf.ln(3)

    # 一、得獎名單
    pdf.set_text_color(24, 58, 92)
    if fp: pdf.set_font("CJK", size=11)
    pdf.cell(0, 7, "一、本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT")

    if fp: pdf.set_font("CJK", size=9)
    pdf.set_fill_color(230, 238, 246)
    pdf.set_text_color(0, 0, 0)
    w_cols = [35, 38, 27, 90]
    headers = ["獎項名稱", "獲獎會員", "單項獎金", "獲獎資格與規則備註"]
    for h, w in zip(headers, w_cols):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    notes_map = {
        "總桿冠軍": "本屆限領一次，同桿比差點少、再比出生年早",
        "淨桿冠軍": "總桿減原差點最低者（依章程調整差點）",
        "淨桿亞軍": "淨桿排名第 2 名（依章程調整差點）",
        "淨桿季軍": "淨桿排名第 3 名（依章程調整差點）",
        "幸運獎7": "淨桿排名第 7 名",
        "BB獎": "淨桿倒數第 2 名（須原差點 >= 15，否則往前順延）",
        "近洞獎": "旗面最底端未被劃掉簽名者（共 4 名）",
        "二近洞獎": "旗面最底端未被劃掉簽名者（共 2 名）",
        "三近洞獎": "旗面最底端未被劃掉簽名者（共 2 名）",
        "博蒂獎": "每隻 300 元（本屆累計上限 10 隻）",
        "跳獎5": "淨桿排名第 5 名",
        "跳獎10": "淨桿排名第 10 名",
        "跳獎15": "淨桿排名第 15 名",
        "能量獎": "連續三次出席未得任何獎項（跨屆累計）",
        "進步獎": "突破個人目標桿數（本屆限領一次）",
        "老鷹獎": "打出 Eagle 每隻 2,000 元",
    }

    for aw_name, w_name, pr in winners_list:
        display_w = w_name if w_name else "（從缺）"
        display_pr = f"{pr:,} 元" if w_name else "-"
        note = notes_map.get(aw_name, "")
        pdf.cell(w_cols[0], 6, aw_name, border=1, align="C")
        pdf.cell(w_cols[1], 6, display_w, border=1, align="C")
        pdf.cell(w_cols[2], 6, display_pr, border=1, align="R")
        pdf.cell(w_cols[3], 6, f" {note}", border=1, align="L")
        pdf.ln()

    pdf.set_fill_color(245, 245, 245)
    pdf.cell(w_cols[0] + w_cols[1], 6.5, "本月實支獎金總計", border=1, align="C", fill=True)
    pdf.cell(w_cols[2], 6.5, f"{total_prize_paid:,} 元", border=1, align="R", fill=True)
    pdf.cell(w_cols[3], 6.5, " 自動連動寫入第17屆會費收支明細表", border=1, align="L", fill=True)
    pdf.ln(6)

    # 二、全體會員成績總計與下月差點異動表
    pdf.set_text_color(24, 58, 92)
    if fp: pdf.set_font("CJK", size=11)
    pdf.cell(0, 7, "二、全體會員成績總計與下月差點異動表（含年度限領追蹤）", new_x="LMARGIN", new_y="NEXT")

    if fp: pdf.set_font("CJK", size=8)
    pdf.set_fill_color(230, 238, 246)
    pdf.set_text_color(0, 0, 0)
    s_cols = [13, 21, 14, 14, 15, 15, 16, 14, 16, 16, 18, 18]
    s_headers = ["名次", "會員姓名", "總桿", "原差點", "淨桿", "新差點", "差點異動", "本月鳥", "累計鳥", "連槓數", "總桿冠軍", "進步獎"]
    for h, w in zip(s_headers, s_cols):
        pdf.cell(w, 6, h, border=1, align="C", fill=True)
    pdf.ln()

    for row in all_members_summary:
        rk_str = str(row["rank"]) if row["rank"] else "請假"
        g_str = str(row["gross"]) if row["gross"] else "-"
        net_str = str(row["net"]) if row["net"] is not None else "-"
        diff = row["new_hcp"] - row["hcp"]
        diff_str = f"{diff:+d}" if diff != 0 else "0"
        b_str = str(row["birdie"]) if row["birdie"] > 0 else "-"
        gc_str = "已領" if row["won_gross"] >= 1 else "未領"
        imp_str = "已領" if row["won_improve"] >= 1 else "未領"

        vals = [
            rk_str, row["name"], g_str, str(row["hcp"]), net_str,
            str(row["new_hcp"]), diff_str, b_str, str(row["birdies_total"]),
            str(row["miss_streak"]), gc_str, imp_str
        ]
        for val, w in zip(vals, s_cols):
            pdf.cell(w, 5.5, val, border=1, align="C")
        pdf.ln()

    return bytes(pdf.output())

def build_finance_pdf(month_label, month_num, prev_bal, dues_in, prize_out, dining_out, misc_out, fin_rows):
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    fp = find_font_path()
    if fp:
        pdf.add_font("CJK", "", fp)
        pdf.set_font("CJK", size=14)
    else:
        pdf.set_font("Helvetica", size=14)

    pdf.set_fill_color(24, 58, 92)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 11, f"捷寶建築高爾夫球隊 第17屆【{month_label}】財務收支與結餘報告", new_x="LMARGIN", new_y="NEXT", align="C", fill=True)
    pdf.ln(4)

    # 一、本期花費結餘明細
    pdf.set_text_color(24, 58, 92)
    if fp: pdf.set_font("CJK", size=11)
    pdf.cell(0, 7, "一、本期花費與會費結餘明細", new_x="LMARGIN", new_y="NEXT")

    if fp: pdf.set_font("CJK", size=10)
    pdf.set_text_color(0, 0, 0)
    net_flow = dues_in - (prize_out + dining_out + misc_out)
    new_bal = prev_bal + net_flow

    prev_desc = "上期結轉餘額（含第16屆期初結轉）" if month_num == 1 else f"上期結轉餘額（{CN_MONTHS[month_num - 1]}累計結餘）"
    items = [
        (prev_desc, f"{prev_bal:,} 元"),
        ("收入：本月實收會員會費", f"+ {dues_in:,} 元"),
        ("支出(1)：每月球敘獎金", f"- {prize_out:,} 元"),
        ("支出(2)：球敘餐飲", f"- {dining_out:,} 元"),
        ("支出(3)：球敘雜支", f"- {misc_out:,} 元"),
        ("本月收支淨額", f"{net_flow:+,} 元"),
        ("結算後最新球隊總餘額", f"{new_bal:,} 元"),
    ]
    for idx, (k, v) in enumerate(items):
        fill = idx in (5, 6)
        pdf.set_fill_color(235, 243, 250) if idx == 6 else pdf.set_fill_color(245, 245, 245)
        pdf.cell(125, 7.5, f"  {k}", border=1, align="L", fill=fill)
        pdf.cell(65, 7.5, f"{v}  ", border=1, align="R", fill=fill)
        pdf.ln()
    pdf.ln(6)

    # 二、第17屆（1~12月）累計收支總覽
    pdf.set_text_color(24, 58, 92)
    if fp: pdf.set_font("CJK", size=11)
    pdf.cell(0, 7, "二、第17屆（1～12月）累計收支總覽", new_x="LMARGIN", new_y="NEXT")

    if fp: pdf.set_font("CJK", size=8.5)
    pdf.set_fill_color(230, 238, 246)
    pdf.set_text_color(0, 0, 0)
    f_cols = [18, 34, 23, 23, 23, 23, 23, 23]
    f_headers = ["月份", "球場/摘要", "會費收入", "支出(1)獎金", "支出(2)餐飲", "支出(3)雜支", "當月淨額", "累計結餘"]
    for h, w in zip(f_headers, f_cols):
        pdf.cell(w, 6.5, h, border=1, align="C", fill=True)
    pdf.ln()

    for r_data in fin_rows:
        for idx, (val, w) in enumerate(zip(r_data, f_cols)):
            al = "C" if idx <= 1 else "R"
            pdf.cell(w, 6, str(val), border=1, align=al)
        pdf.ln()

    return bytes(pdf.output())

# 主畫面兩階段分頁
tab1, tab2 = st.tabs(["🏆 第一階段：球場現場成績統計與頒獎", "💰 第二階段：晚上回填財務與結算餘額"])

# ==========================================
# 第一階段：球場現場成績統計與頒獎
# ==========================================
with tab1:
    st.subheader("1️⃣ 分區上傳本月比賽照片")
    c1, c2 = st.columns(2)
    with c1:
        score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="score_u")
        flag1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="f1_u")
    with c2:
        flag2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="f2_u")
        flag3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="f3_u")

    if st.button("🚀 自動抓取雲端資料並開始 AI 判讀", type="primary"):
        if not api_key or not sheet_url:
            st.error("請確認左側邊欄已載入 Gemini API Key 與 Google 試算表網址！")
        else:
            step_msg = "連線 Google 試算表"
            with st.spinner("正在讀取雲端最新差點並透過 AI 判讀照片，請稍候約 10~15 秒..."):
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws_prev = sh.get_worksheet(0)
                    all_vals = ws_prev.get_all_values()

                    step_msg = "解析會員名單與差點"
                    members = []
                    for r_idx in range(2, len(all_vals)):
                        row = all_vals[r_idx]
                        if len(row) < 5:
                            continue
                        no_str = str(row[0]).strip()
                        name = str(row[1]).strip()
                        if no_str.isdigit() and name:
                            hcp_old = parse_num(row[4])
                            hcp_new_prev = parse_num(row[7]) if len(row) > 7 and str(row[7]).strip() != "" else None
                            current_hcp = hcp_new_prev if hcp_new_prev is not None else hcp_old
                            members.append({
                                "row": r_idx + 1,
                                "no": int(no_str),
                                "name": name,
                                "target": parse_num(row[2]) if parse_num(row[2]) > 0 else 999,
                                "hcp": current_hcp,
                                "birth": parse_num(row[18]) if len(row) > 18 and parse_num(row[18]) > 0 else 1970,
                                "won_gross": parse_num(row[20]) if len(row) > 20 else 0,
                                "birdies_total": parse_num(row[21]) if len(row) > 21 else 0,
                                "miss_streak": parse_num(row[22]) if len(row) > 22 else 0,
                                "won_improve": parse_num(row[23]) if len(row) > 23 else 0,
                            })

                    step_msg = "AI 影像辨識"
                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊統計官。現有正式會員名單（共{len(members)}位）為：{member_names}。
                    我會分區提供照片標籤，請嚴格比對正式會員名單並回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，每筆包含 name(比對正式會員名單，若不在名單內則標記 is_guest:true), gross(18洞總桿整數), birdie(隻數), eagle(隻數)。
                    2. near_pins: 物件，包含 near_1(近洞獎，最多4名), near_2(二近洞獎，最多2名), near_3(三近洞獎，最多2名)。
                       重要規則：旗面上方被橫線劃掉的舊簽名一律忽略，只取每支旗子「最下面（最底端）未被劃掉」的簽名者；近洞、二近洞、三近洞皆不受差點限制。
                    3. warnings: 陣列，列出缺半場(OUT/IN)或字跡潦草需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":82,"birdie":1,"eagle":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    """
                    contents = [prompt]
                    if score_imgs:
                        contents.append("【以下為球場成績單照片】")
                        for f in score_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag1_imgs:
                        contents.append("【以下為近洞獎旗幟照片（4名）】")
                        for f in flag1_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag2_imgs:
                        contents.append("【以下為二近洞獎旗幟照片（2名）】")
                        for f in flag2_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag3_imgs:
                        contents.append("【以下為三近洞獎旗幟照片（2名）】")
                        for f in flag3_imgs:
                            contents.append(resize_image_for_api(f))

                    res = None
                    last_err = None
                    models_to_try = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-3.5-flash-lite", "gemini-2.5-pro"]
                    for m_name in models_to_try:
                        for attempt in range(2):
                            try:
                                res = client.models.generate_content(model=m_name, contents=contents)
                                break
                            except Exception as api_e:
                                last_err = api_e
                                err_s = str(api_e)
                                if any(code in err_s for code in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED", "404"]):
                                    if attempt == 0 and ("503" in err_s or "UNAVAILABLE" in err_s):
                                        time.sleep(2.5)
                                        continue
                                    break
                                else:
                                    raise api_e
                        if res is not None:
                            break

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
                    st.error(f"❌ 在【{step_msg}】階段發生錯誤：{type(e).__name__} - {str(e)}")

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
            near1_str = st.text_input("🚩 近洞獎（4名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_1", [])))
        with n_col2:
            near2_str = st.text_input("🚩 二近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_2", [])))
        with n_col3:
            near3_str = st.text_input("🚩 三近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單", type="primary"):
            with st.spinner("正在依章程計算並批次寫回 Google 試算表..."):
                try:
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
                            })

                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    # 章程差點調整：僅限前三名，新差點 = 原差點 - (名次扣減 + 四捨五入後的低於72桿加扣)，上限扣10桿
                    def calc_new_hcp(p):
                        rk = p["rank"]
                        if rk > 3:
                            return p["hcp"]
                        h = p["hcp"]
                        net = p["net"]
                        under_par = max(0, 72 - net)
                        if h <= 9:
                            base_deduct = {1: 1, 2: 0, 3: 0}[rk]
                            bonus_deduct = int(under_par * 0.25 + 0.5)
                        elif h <= 18:
                            base_deduct = {1: 2, 2: 1, 3: 0}[rk]
                            bonus_deduct = int(under_par * (1.0 / 3.0) + 0.5)
                        elif h <= 27:
                            base_deduct = {1: 3, 2: 2, 3: 1}[rk]
                            bonus_deduct = int(under_par * 0.5 + 0.5)
                        else:
                            base_deduct = {1: 4, 2: 3, 3: 2}[rk]
                            bonus_deduct = int(under_par * 1.0 + 0.5)
                        total_deduct = min(10, base_deduct + bonus_deduct)
                        return max(0, h - total_deduct)

                    for p in participants:
                        p["new_hcp"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    # 總桿冠軍
                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    if gross_champ:
                        winners_list.append(("總桿冠軍", gross_champ, 800))
                        won_names.add(gross_champ)

                    # 淨桿前三
                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        w = next((p["name"] for p in participants if p["rank"] == rk), "")
                        winners_list.append((title, w, prize))
                        if w: won_names.add(w)

                    # 幸運獎7
                    w7 = next((p["name"] for p in participants if p["rank"] == 7), "")
                    winners_list.append(("幸運獎7", w7, 200))
                    if w7: won_names.add(w7)

                    # BB獎（倒數第二，原差點 >= 15）
                    bb_winner = ""
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                break
                    winners_list.append(("BB獎", bb_winner, 500))
                    if bb_winner: won_names.add(bb_winner)

                    # 近洞 / 二近洞 / 三近洞（不受差點限制）
                    def split_names(s):
                        return [x.strip() for x in re.split(r"[,，、;；]+", s) if x.strip()]

                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200))
                        if w: won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200))
                        if w: won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200))
                        if w: won_names.add(w)

                    # 博蒂獎（年度上限10隻）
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

                    # 跳獎 5, 10, 15（不含跳20）
                    for j_rk in [5, 10, 15]:
                        w = next((p["name"] for p in participants if p["rank"] == j_rk), "")
                        winners_list.append((f"跳獎{j_rk}", w, 200))
                        if w: won_names.add(w)

                    # 能量獎（連續三次出席未得任何獎項）
                    energy_winners = []
                    for p in participants:
                        if p["name"] not in won_names and p["miss_streak"] >= 2:
                            energy_winners.append(p["name"])
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300))
                    else:
                        winners_list.append(("能量獎", "", 300))

                    # 進步獎（本屆限領一次）
                    imp_winners = [p["name"] for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for iw in imp_winners:
                            winners_list.append(("進步獎", iw, 1000))
                            won_names.add(iw)
                    else:
                        winners_list.append(("進步獎", "", 1000))

                    # 老鷹獎
                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000))

                    total_prize_paid = sum(pr for _, w, pr in winners_list if w)
                    st.session_state["last_prize_total"] = total_prize_paid

                    # 寫回 Google 試算表（批次寫入，避免 429 限制）
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws = sh.get_worksheet(0)
                    if ws.title != month_label:
                        ws.update_title(month_label)

                    batch_data = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表"]]}]
                    p_dict = {p["name"]: p for p in participants}
                    all_members_summary = []

                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            new_wg = 1 if (m["won_gross"] >= 1 or m["name"] == gross_champ) else 0
                            new_bt = min(10, m["birdies_total"] + p["birdie"])
                            new_ms = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            new_wi = 1 if (m["won_improve"] >= 1 or m["name"] in imp_winners) else 0

                            batch_data.append({"range": f"D{r}:E{r}", "values": [[p["gross"], p["hcp"]]]})
                            batch_data.append({"range": f"H{r}", "values": [[p["new_hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[p["birdie"] if p["birdie"] > 0 else ""]]})
                            batch_data.append({"range": f"U{r}:X{r}", "values": [[new_wg, new_bt, new_ms, new_wi]]})

                            all_members_summary.append({
                                "rank": p["rank"], "name": m["name"], "gross": p["gross"], "hcp": p["hcp"],
                                "net": p["net"], "new_hcp": p["new_hcp"], "birdie": p["birdie"],
                                "birdies_total": new_bt, "miss_streak": new_ms,
                                "won_gross": new_wg, "won_improve": new_wi
                            })
                        else:
                            batch_data.append({"range": f"D{r}:E{r}", "values": [["", m["hcp"]]]})
                            batch_data.append({"range": f"H{r}", "values": [[m["hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[""]]})
                            all_members_summary.append({
                                "rank": None, "name": m["name"], "gross": None, "hcp": m["hcp"],
                                "net": None, "new_hcp": m["hcp"], "birdie": 0,
                                "birdies_total": m["birdies_total"], "miss_streak": m["miss_streak"],
                                "won_gross": m["won_gross"], "won_improve": m["won_improve"]
                            })

                    for idx, (aw_name, w_name, pr) in enumerate(winners_list):
                        r = 3 + idx
                        batch_data.append({"range": f"M{r}:N{r}", "values": [[aw_name, w_name]]})
                        batch_data.append({"range": f"P{r}:Q{r}", "values": [[pr, pr if w_name else ""]]})

                    ws.batch_update(batch_data, value_input_option="USER_ENTERED")

                    # 若有預約下個月球場，自動在最前方複製預建下個月分頁
                    if next_label:
                        ws_next = ws.duplicate(insert_sheet_index=0, new_sheet_name=next_label)
                        next_batch = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{next_label}例賽計分表"]]}]
                        for m_sum in all_members_summary:
                            mr = next(m["row"] for m in members if m["name"] == m_sum["name"])
                            next_batch.append({"range": f"D{mr}:E{mr}", "values": [["", m_sum["new_hcp"]]]})
                            next_batch.append({"range": f"H{mr}", "values": [[""]]})
                            next_batch.append({"range": f"K{mr}", "values": [[""]]})
                        for r_clear in range(3, 35):
                            next_batch.append({"range": f"N{r_clear}", "values": [[""]]})
                            next_batch.append({"range": f"Q{r_clear}", "values": [[""]]})
                        ws_next.batch_update(next_batch, value_input_option="USER_ENTERED")

                    # 同步將白天獎金暫存寫入《第17屆會費收支明細表》
                    if "第17屆會費收支明細表" in [s.title for s in sh.worksheets()]:
                        ws_fin = sh.worksheet("第17屆會費收支明細表")
                        fin_r = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{fin_r}", "values": [[month_label]]},
                            {"range": f"D{fin_r}", "values": [[total_prize_paid]]}
                        ], value_input_option="USER_ENTERED")

                    st.success(f"🎉 成績結算完成並已自動寫入雲端！本月實支獎金總計：{total_prize_paid:,} 元")

                    # 生成 LINE 公告
                    line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 成績與頒獎公告】🏆\n"
                    for aw_name, w_name, pr in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr:,}元）\n"
                    line_msg += f"💰 本月實支獎金總計：{total_prize_paid:,} 元\n\n📉【下月差點異動】\n"
                    changed = [p for p in participants if p["new_hcp"] != p["hcp"]]
                    if changed:
                        for p in changed:
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}\n"
                    else:
                        line_msg += "• 本月無差點異動\n"
                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 原差點 {p['hcp']} / 淨桿 {p['net']} / 新差點 {p['new_hcp']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=260)

                    # 生成正式表格版成績與頒獎 PDF
                    all_members_summary.sort(key=lambda x: (x["rank"] if x["rank"] is not None else 999, x["name"]))
                    pdf_bytes = build_score_pdf(month_label, winners_list, participants, all_members_summary, total_prize_paid)
                    st.download_button(
                        "📥 下載《成績總計與頒獎公告》PDF",
                        data=pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_成績與頒獎公告.pdf",
                        mime="application/pdf"
                    )
                except Exception as e:
                    st.error(f"❌ 寫入雲端或生成報表時發生錯誤：{type(e).__name__} - {str(e)}")

# ==========================================
# 第二階段：晚上回填財務與結算餘額
# ==========================================
with tab2:
    st.subheader(f"💰 【{month_label}】晚上財務結算與餘額報告")
    if not sheet_url:
        st.warning("請先確認左側邊欄已連線 Google 試算表網址。")
    else:
        try:
            gc = get_gspread_client()
            sh = gc.open_by_url(sheet_url.strip())
            ws_names = [s.title for s in sh.worksheets()]

            if "第17屆會費收支明細表" not in ws_names:
                st.warning("⚠️ 雲端試算表尚未偵測到《第17屆會費收支明細表》分頁，請確認已將財務工作表匯入同一份試算表中。")
            else:
                ws_fin = sh.worksheet("第17屆會費收支明細表")
                fin_vals = ws_fin.get_all_values()

                # 1. 動態從前幾列逐月滾動計算「上期結轉餘額」（2月就會自動抓1月累計結餘）
                init_bal = parse_num(fin_vals[4][7]) if len(fin_vals) > 4 and len(fin_vals[4]) > 7 else 0
                running_bal = init_bal

                # 先讀取各月已登記的會員會費（優先從會員繳納會費表加總，若無則讀收支表 C 欄）
                dues_by_month = {}
                if "會員繳納會費表" in ws_names:
                    ws_dues = sh.worksheet("會員繳納會費表")
                    dues_vals = ws_dues.get_all_values()
                    for m_idx in range(1, 13):
                        col_idx = 3 + m_idx  # E欄=4(1月), F欄=5(2月)...
                        m_sum = 0
                        for r_i in range(4, len(dues_vals)):
                            r_row = dues_vals[r_i]
                            if len(r_row) > 1 and str(r_row[0]).strip().isdigit() and len(r_row) > col_idx:
                                m_sum += parse_num(r_row[col_idx])
                        dues_by_month[m_idx] = m_sum
                else:
                    for m_idx in range(1, 13):
                        r_i = 4 + m_idx
                        dues_by_month[m_idx] = parse_num(fin_vals[r_i][2]) if len(fin_vals) > r_i and len(fin_vals[r_i]) > 2 else 0

                # 逐月滾動累計到「上一個月」（1月時上期餘額=期初結轉；2月時上期餘額=1月累計結餘）
                for prev_m in range(1, month_num):
                    r_i = 4 + prev_m
                    p_inc = dues_by_month.get(prev_m, 0)
                    p_out1 = parse_num(fin_vals[r_i][3]) if len(fin_vals) > r_i and len(fin_vals[r_i]) > 3 else 0
                    p_out2 = parse_num(fin_vals[r_i][4]) if len(fin_vals) > r_i and len(fin_vals[r_i]) > 4 else 0
                    p_out3 = parse_num(fin_vals[r_i][5]) if len(fin_vals) > r_i and len(fin_vals[r_i]) > 5 else 0
                    running_bal += (p_inc - (p_out1 + p_out2 + p_out3))

                prev_bal = running_bal
                cur_dues_in = dues_by_month.get(month_num, 0)

                # 讀取本月已暫存的獎金、餐飲、雜支
                cur_r = 4 + month_num
                saved_prize = parse_num(fin_vals[cur_r][3]) if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 3 else 0
                saved_dining = parse_num(fin_vals[cur_r][4]) if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 4 else 0
                saved_misc = parse_num(fin_vals[cur_r][5]) if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 5 else 0
                default_prize = st.session_state.get("last_prize_total", saved_prize) if st.session_state.get("last_prize_total", 0) > 0 else saved_prize

                prev_label_str = "第16屆期初結轉" if month_num == 1 else f"{CN_MONTHS[month_num - 1]}累計結餘"
                st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額（{prev_label_str}） **{prev_bal:,} 元** ｜ 本月會費收入 **{cur_dues_in:,} 元**")

                f1, f2, f3 = st.columns(3)
                with f1:
                    prize_out = st.number_input("支出(1)：球敘獎金金額", min_value=0, value=default_prize, step=100)
                with f2:
                    dining_out = st.number_input("支出(2)：球敘餐飲金額", min_value=0, value=saved_dining, step=100)
                with f3:
                    misc_out = st.number_input("支出(3)：球敘雜支金額", min_value=0, value=saved_misc, step=100)

                net_flow = cur_dues_in - (prize_out + dining_out + misc_out)
                new_bal = prev_bal + net_flow

                m1, m2, m3, m4 = st.columns(4)
                m1.metric(f"上期結轉（{prev_label_str}）", f"{prev_bal:,} 元")
                m2.metric("本月會費收入", f"+ {cur_dues_in:,} 元")
                m3.metric("本月三項總支出", f"- {prize_out + dining_out + misc_out:,} 元")
                m4.metric("結算後最新球隊總餘額", f"{new_bal:,} 元", delta=f"{net_flow:+,} 元")

                if st.button("💾 儲存財務收支並產出《財務收支與結餘報告》PDF", type="primary"):
                    with st.spinner("正在寫回雲端《第17屆會費收支明細表》並生成 PDF..."):
                        fin_row_num = 5 + month_num
                        ws_fin.batch_update([
                            {"range": f"B{fin_row_num}", "values": [[month_label]]},
                            {"range": f"D{fin_row_num}:F{fin_row_num}", "values": [[prize_out, dining_out, misc_out]]}
                        ], value_input_option="USER_ENTERED")

                        # 組合 1~12 月完整收支總覽列供 PDF 顯示
                        fin_rows_pdf = [["期初", "第16屆結轉", "-", "-", "-", "-", "-", f"{init_bal:,}"]]
                        roll_b = init_bal
                        for m_i in range(1, 13):
                            r_idx = 4 + m_i
                            m_str = f"{m_i}月"
                            if m_i == month_num:
                                summary_txt = month_label
                                inc_v = cur_dues_in
                                o1, o2, o3 = prize_out, dining_out, misc_out
                            else:
                                summary_txt = fin_vals[r_idx][1] if len(fin_vals) > r_idx and len(fin_vals[r_idx]) > 1 else ""
                                inc_v = dues_by_month.get(m_i, 0)
                                o1 = parse_num(fin_vals[r_idx][3]) if len(fin_vals) > r_idx and len(fin_vals[r_idx]) > 3 else 0
                                o2 = parse_num(fin_vals[r_idx][4]) if len(fin_vals) > r_idx and len(fin_vals[r_idx]) > 4 else 0
                                o3 = parse_num(fin_vals[r_idx][5]) if len(fin_vals) > r_idx and len(fin_vals[r_idx]) > 5 else 0

                            if m_i <= month_num or summary_txt or inc_v > 0 or (o1 + o2 + o3) > 0:
                                nf = inc_v - (o1 + o2 + o3)
                                roll_b += nf
                                fin_rows_pdf.append([
                                    m_str, summary_txt, f"{inc_v:,}", f"{o1:,}", f"{o2:,}", f"{o3:,}",
                                    f"{nf:+,}", f"{roll_b:,}"
                                ])
                            else:
                                fin_rows_pdf.append([m_str, "", "-", "-", "-", "-", "-", "-"])

                        fin_pdf_bytes = build_finance_pdf(
                            month_label, month_num, prev_bal, cur_dues_in, prize_out, dining_out, misc_out, fin_rows_pdf
                        )

                        st.success(f"🎉 【{month_label}】財務結算完成並已寫回雲端！最新球隊總餘額：{new_bal:,} 元")

                        fin_line = (
                            f"💰【捷寶建築高爾夫球隊 {month_label} 財務收支公告】💰\n"
                            f"• 上期結轉餘額（{prev_label_str}）：{prev_bal:,} 元\n"
                            f"• 本月會費收入：+{cur_dues_in:,} 元\n"
                            f"• 支出(1) 球敘獎金：-{prize_out:,} 元\n"
                            f"• 支出(2) 球敘餐飲：-{dining_out:,} 元\n"
                            f"• 支出(3) 球敘雜支：-{misc_out:,} 元\n"
                            f"• 本月收支淨額：{net_flow:+,} 元\n"
                            f"👉 結算後最新球隊總餘額：{new_bal:,} 元"
                        )
                        st.text_area("📋 點擊右上角複製財務公告（可貼至球隊 LINE 群組）：", value=fin_line, height=210)
                        st.download_button(
                            "📥 下載《財務收支與結餘報告》PDF",
                            data=fin_pdf_bytes,
                            file_name=f"捷寶球隊_{month_label}_財務收支報告.pdf",
                            mime="application/pdf"
                        )
        except Exception as e:
            st.error(f"❌ 自動讀取雲端財務資料失敗：{type(e).__name__} - {str(e)}")
