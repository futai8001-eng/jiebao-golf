import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, re, math
from decimal import Decimal, ROUND_HALF_UP

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

# --- 輔助函式 ---
def round_half_up(val):
    return int(Decimal(str(val)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))

def num_to_zh_month(m):
    zh_map = {
        1: "一月", 2: "二月", 3: "三月", 4: "四月", 5: "五月", 6: "六月",
        7: "七月", 8: "八月", 9: "九月", 10: "十月", 11: "十一月", 12: "十二月"
    }
    return zh_map.get(int(m), f"{m}月")

def safe_int(val, default=0):
    if val is None:
        return default
    s = str(val).replace(",", "").replace("$", "").replace("元", "").strip()
    if not s:
        return default
    try:
        return int(float(s))
    except:
        return default

def get_gspread_client():
    if "gcp_service_account" not in st.secrets:
        raise ValueError("Streamlit Secrets 中找不到 [gcp_service_account] 設定。")
    creds_dict = dict(st.secrets["gcp_service_account"])
    # 自動修正可能被網址簡化影響的欄位
    proj_id = creds_dict.get("project_id", "even-equinox-519108-c2")
    if "https://" in str(creds_dict.get("client_email", "")) or not str(creds_dict.get("client_email", "")).endswith(".iam.gserviceaccount.com"):
        creds_dict["client_email"] = f"golf-bot@{proj_id}.iam.gserviceaccount.com"
    creds_dict["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    creds_dict["token_uri"] = "https://oauth2.googleapis.com/token"
    creds_dict["auth_provider_x509_cert_url"] = "https://www.googleapis.com/oauth2/v1/certs"
    creds_dict["client_x509_cert_url"] = f"https://www.googleapis.com/robot/v1/metadata/x509/golf-bot%40{proj_id}.iam.gserviceaccount.com"

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    return gspread.authorize(creds)

def open_spreadsheet():
    gc = get_gspread_client()
    sheet_url = st.secrets.get("SHEET_URL", "").strip()
    if not sheet_url or "docs.google.com/spreadsheets" not in sheet_url:
        raise ValueError("Streamlit Secrets 中的 SHEET_URL 無效，請確認已填入完整 Google 試算表網址。")
    return gc.open_by_url(sheet_url)

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def split_names(raw_str):
    if not raw_str:
        return []
    parts = re.split(r"[,，、;；\s]+", str(raw_str).strip())
    return [p.strip() for p in parts if p.strip() and not p.startswith("待確認")]

def setup_pdf_font(pdf):
    font_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansTC-Regular.otf",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
    ]
    for fp in font_candidates:
        if os.path.exists(fp):
            pdf.add_font("CJK", "", fp)
            pdf.set_font("CJK", size=10)
            return True
    pdf.set_font("Helvetica", size=10)
    return False

# --- 側邊欄設定 ---
with st.sidebar:
    st.header("⚙️ 賽程與雲端連線設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("Google Gemini API Key", value=default_key, type="password")
    if default_key:
        st.success("✅ AI 辨識金鑰已自動載入")
    if hasattr(st, "secrets") and "SHEET_URL" in st.secrets and "gcp_service_account" in st.secrets:
        st.success("✅ Google 試算表設定已載入")

    st.divider()
    st.subheader("📅 本次例賽設定")
    month_num = st.number_input("本次月份數字（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興")
    current_sheet_name = f"{num_to_zh_month(month_num)}{course_name.strip()}"
    st.info(f"📌 本次結算分頁名稱：**{current_sheet_name}**")

    st.subheader("⏭️ 預約下個月賽程（選填）")
    next_course_name = st.text_input("下個月球場名稱（例如：美麗華）", value="")
    if next_course_name.strip():
        next_m = 1 if month_num == 12 else month_num + 1
        next_sheet_name = f"{num_to_zh_month(next_m)}{next_course_name.strip()}"
        st.caption(f"結算後將自動預建下月分頁：**{next_sheet_name}**（自動帶入最新差點）")
    else:
        next_sheet_name = ""

# --- 兩階段獨立作業分頁 ---
tab1, tab2 = st.tabs([
    "🏆 第一階段：球場現場成績統計與頒獎",
    "💰 第二階段：晚上回填財務與結算餘額"
])

# ==========================================
# 第一階段：球場現場成績統計與頒獎
# ==========================================
with tab1:
    st.subheader("1️⃣ 上傳本次比賽照片（分區上傳更精準）")
    c1, c2 = st.columns(2)
    with c1:
        score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="score_imgs")
        near1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="near1_imgs")
    with c2:
        near2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="near2_imgs")
        near3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="near3_imgs")

    if st.button("🚀 自動抓取雲端資料並開始 AI 判讀", type="primary"):
        if not api_key:
            st.error("❌ 請先確認左側已填入 Google Gemini API Key！")
        else:
            with st.spinner("正在連線 Google 試算表並使用 AI 判讀照片，請稍候約 10~15 秒..."):
                try:
                    sh = open_spreadsheet()
                    ws_curr = sh.worksheets()[0]
                    all_rows = ws_curr.get_all_values()

                    members = []
                    for idx in range(2, len(all_rows)):
                        row = all_rows[idx]
                        if len(row) < 5:
                            continue
                        no_str = str(row[0]).strip()
                        name_str = str(row[1]).strip()
                        if no_str.isdigit() and name_str:
                            orig_hcp = safe_int(row[4], 0)
                            # 若有上一場已算出的新差點(H欄)，優先帶入
                            prev_new_hcp = safe_int(row[7], -1) if len(row) > 7 and str(row[7]).strip() != "" else -1
                            active_hcp = prev_new_hcp if prev_new_hcp >= 0 else orig_hcp
                            members.append({
                                "row": idx + 1,
                                "no": int(no_str),
                                "name": name_str,
                                "target": safe_int(row[2], 999),
                                "hcp": active_hcp,
                                "birth": safe_int(row[18], 1970) if len(row) > 18 else 1970,
                                "won_gross": safe_int(row[20], 0) if len(row) > 20 else 0,
                                "birdies_total": safe_int(row[21], 0) if len(row) > 21 else 0,
                                "miss_streak": safe_int(row[22], 0) if len(row) > 22 else 0,
                                "won_improve": safe_int(row[23], 0) if len(row) > 23 else 0,
                            })

                    if not members:
                        raise ValueError("無法從試算表第一個分頁讀取到會員名單，請確認工作表順序與格式。")

                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f"""
                    你是捷寶建築高爾夫球隊數據統計官。本隊正式會員名單共 {len(member_names)} 位：{member_names}。
                    我將依標籤傳送【球場成績單】、【近洞獎旗幟】、【二近洞獎旗幟】、【三近洞獎旗幟】照片。
                    請嚴格回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，每筆包含 name(若名字與正式會員名單有微幅同音/筆畫誤差請自動校正為正式會員名單中的本名；不在名單內者標記 is_guest:true), gross(18洞總桿整數), birdie(隻數), eagle(隻數), hole_in_one(隻數)。
                    2. near_pins: 物件，包含 near_1(最多4名), near_2(最多2名), near_3(最多2名)。
                       重要旗幟判讀規則：旗面由上往下簽名，上面舊名字會被橫線劃掉，請「完全忽略被劃掉的舊簽名」，只抓取「最下面（最底端）未被劃掉的簽名」作為得獎者（不受差點限制）。若字跡過於潦草無法辨識請寫 "待確認:猜測名字"。
                    3. warnings: 陣列，列出缺半場(OUT/IN)或旗面簽名潦草需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":83,"birdie":1,"eagle":0,"hole_in_one":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    """
                    contents = [prompt]
                    for label, file_list in [
                        ("【標籤：球場成績單照片】", score_imgs),
                        ("【標籤：近洞獎旗幟照片(4名)】", near1_imgs),
                        ("【標籤：二近洞獎旗幟照片(2名)】", near2_imgs),
                        ("【標籤：三近洞獎旗幟照片(2名)】", near3_imgs),
                    ]:
                        if file_list:
                            contents.append(label)
                            for f in file_list:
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
                    st.error(f"❌ 讀取或辨識發生錯誤：{type(e).__name__} - {str(e)}")

    # --- 核對與結算區 ---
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
            with st.spinner("正在計算排名、新差點、獎金並同步寫回 Google 試算表..."):
                try:
                    score_map = {}
                    for s in edited_scores:
                        if not s.get("is_guest"):
                            nm = str(s.get("name", "")).strip()
                            if nm:
                                score_map[nm] = s

                    participants = []
                    for m in members:
                        sc = score_map.get(m["name"])
                        if sc and safe_int(sc.get("gross"), 0) > 0:
                            gross = safe_int(sc.get("gross"), 0)
                            net = gross - m["hcp"]
                            participants.append({
                                **m,
                                "gross": gross,
                                "net": net,
                                "birdie": safe_int(sc.get("birdie"), 0),
                                "eagle": safe_int(sc.get("eagle"), 0),
                                "hio": safe_int(sc.get("hole_in_one"), 0),
                            })

                    # 排序：淨桿低 -> 差點少 -> 出生年早（年長者優先）
                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    # --- 章程差點調整公式 ---
                    # 1. 僅限淨桿前三名調整；第四名以後不調整
                    # 2. 扣減差點 = 名次扣減 + (若淨桿 < 72 桿，低於72桿數 * 區間比例，採四捨五入)
                    # 3. 新差點 = 原差點 - 扣減差點 (單次扣減上限 10 桿，最低至 0)
                    def calc_new_hcp(p):
                        h = p["hcp"]
                        rk = p["rank"]
                        net = p["net"]
                        if rk not in (1, 2, 3):
                            return h, ""

                        under_par = max(0, 72 - net)
                        if h <= 9:
                            rank_deduct = {1: 1, 2: 0, 3: 0}[rk]
                            bonus_deduct = round_half_up(under_par * 0.25) if under_par > 0 else 0
                        elif h <= 18:
                            rank_deduct = {1: 2, 2: 1, 3: 0}[rk]
                            bonus_deduct = round_half_up(under_par / 3.0) if under_par > 0 else 0
                        elif h <= 27:
                            rank_deduct = {1: 3, 2: 2, 3: 1}[rk]
                            bonus_deduct = round_half_up(under_par * 0.5) if under_par > 0 else 0
                        else:
                            rank_deduct = {1: 4, 2: 3, 3: 2}[rk]
                            bonus_deduct = round_half_up(under_par * 1.0) if under_par > 0 else 0

                        total_deduct = min(10, rank_deduct + bonus_deduct)
                        new_h = max(0, h - total_deduct)
                        reason = f"第{rk}名(-{rank_deduct})"
                        if bonus_deduct > 0:
                            reason += f"+低於72桿(-{bonus_deduct})"
                        return new_h, reason

                    for p in participants:
                        nh, rsn = calc_new_hcp(p)
                        p["new_hcp"] = nh
                        p["hcp_reason"] = rsn

                    # --- 獎項判定 ---
                    winners_list = []  # (獎項名稱, 得主, 獎金, 備註)
                    won_names = set()

                    # 1. 總桿冠軍（800元，限本屆未領過者）
                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    gross_note = f"總桿 {eligible_gross[0]['gross']} 桿" if gross_champ else "從缺"
                    winners_list.append(("總桿冠軍", gross_champ, 800, gross_note))
                    if gross_champ:
                        won_names.add(gross_champ)

                    # 2. 淨桿冠、亞、季軍
                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        wp = next((p for p in participants if p["rank"] == rk), None)
                        w = wp["name"] if wp else ""
                        note = f"淨桿 {wp['net']} 桿" if wp else "從缺"
                        winners_list.append((title, w, prize, note))
                        if w:
                            won_names.add(w)

                    # 3. 幸運獎7
                    wp7 = next((p for p in participants if p["rank"] == 7), None)
                    w7 = wp7["name"] if wp7 else ""
                    winners_list.append(("幸運獎7", w7, 200, "淨桿第7名" if w7 else "人數不足"))
                    if w7:
                        won_names.add(w7)

                    # 4. BB獎（淨桿倒數第二名，自動排除差點<15往前順延）
                    bb_winner = ""
                    bb_note = "從缺"
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                bb_note = f"倒數第2順位(差點{cand['hcp']})"
                                break
                    winners_list.append(("BB獎", bb_winner, 500, bb_note))
                    if bb_winner:
                        won_names.add(bb_winner)

                    # 5. 近洞(4)、二近洞(2)、三近洞(2) - 皆不受差點限制
                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200, f"近洞第{i+1}洞" if w else "從缺"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200, f"二近第{i+1}洞" if w else "從缺"))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200, f"三近第{i+1}洞" if w else "從缺"))
                        if w:
                            won_names.add(w)

                    # 6. 博蒂獎（300元/隻，整屆累計上限10隻）
                    birdie_winners = []
                    for p in participants:
                        avail = max(0, 10 - p["birdies_total"])
                        cnt = min(p["birdie"], avail)
                        for _ in range(cnt):
                            birdie_winners.append(p["name"])
                            won_names.add(p["name"])
                    for i in range(max(3, len(birdie_winners))):
                        w = birdie_winners[i] if i < len(birdie_winners) else ""
                        winners_list.append(("博蒂獎", w, 300, "單洞低於標準1桿" if w else "從缺"))

                    # 7. 跳獎（僅第5、10、15名，無跳20獎）
                    for j_rk in [5, 10, 15]:
                        jp = next((p for p in participants if p["rank"] == j_rk), None)
                        w = jp["name"] if jp else ""
                        winners_list.append((f"跳獎{j_rk}", w, 200, f"淨桿第{j_rk}名" if w else "人數不足"))
                        if w:
                            won_names.add(w)

                    # 8. 能量獎（300元，前兩次未得獎且本次參賽未獲上述任一獎項）
                    energy_winners = []
                    for p in participants:
                        if p["name"] not in won_names and p["miss_streak"] >= 2:
                            energy_winners.append(p["name"])
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300, "連槓三次慰問獎"))
                    else:
                        winners_list.append(("能量獎", "", 300, "本次無人符合"))

                    # 9. 進步獎（1000元，總桿 <= 進步目標，整屆限領一次）
                    imp_winners = [p for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for ip in imp_winners:
                            winners_list.append(("進步獎", ip["name"], 1000, f"總桿{ip['gross']}<=目標{ip['target']}"))
                            won_names.add(ip["name"])
                    else:
                        winners_list.append(("進步獎", "", 1000, "本次無人突破"))

                    # 10. 老鷹獎（2000元/隻）
                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000, "單洞低於標準2桿"))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000, "本次無人擊出"))

                    total_prize_paid = sum(pr for _, w, pr, _ in winners_list if w)

                    # --- 寫回 Google 試算表 ---
                    sh = open_spreadsheet()
                    ws_curr = sh.worksheets()[0]
                    ws_curr.update_title(current_sheet_name)
                    ws_curr.update_acell("A1", f"捷寶建築高爾夫球隊第17屆{current_sheet_name}例賽計分表")

                    p_dict = {p["name"]: p for p in participants}
                    updated_members_state = []
                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            new_wg = 1 if m["name"] == gross_champ else m["won_gross"]
                            new_bt = min(10, m["birdies_total"] + p["birdie"])
                            new_ms = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            new_wi = 1 if any(ip["name"] == m["name"] for ip in imp_winners) else m["won_improve"]

                            ws_curr.update(f"D{r}:H{r}", [[p["gross"], m["hcp"], p["net"], p["rank"], p["new_hcp"]]])
                            ws_curr.update_acell(f"K{r}", p["birdie"] if p["birdie"] > 0 else "")
                            ws_curr.update(f"U{r}:X{r}", [[new_wg, new_bt, new_ms, new_wi]])
                            updated_members_state.append({
                                **p, "new_wg": new_wg, "new_bt": new_bt, "new_ms": new_ms, "new_wi": new_wi, "attended": True
                            })
                        else:
                            ws_curr.update(f"D{r}:H{r}", [["", m["hcp"], "", "", m["hcp"]]])
                            ws_curr.update_acell(f"K{r}", "")
                            updated_members_state.append({
                                **m, "gross": "-", "net": "-", "rank": 999, "new_hcp": m["hcp"], "hcp_reason": "",
                                "birdie": 0, "new_wg": m["won_gross"], "new_bt": m["birdies_total"],
                                "new_ms": m["miss_streak"], "new_wi": m["won_improve"], "attended": False
                            })

                    # 寫入右側獎項表 (M3:Q...)
                    prize_rows = []
                    for aw_name, w_name, pr, _ in winners_list:
                        prize_rows.append([aw_name, w_name, "", pr, pr if w_name else ""])
                    if prize_rows:
                        ws_curr.update(f"M3:Q{2 + len(prize_rows)}", prize_rows)

                    # 若有填寫下個月球場名稱，自動複製預建下個月分頁並帶入最新差點
                    if next_sheet_name:
                        existing_titles = [w.title for w in sh.worksheets()]
                        if next_sheet_name in existing_titles:
                            ws_next = sh.worksheet(next_sheet_name)
                        else:
                            ws_next = ws_curr.duplicate(insert_sheet_index=0, new_sheet_name=next_sheet_name)
                        ws_next.update_acell("A1", f"捷寶建築高爾夫球隊第17屆{next_sheet_name}例賽計分表")
                        for st_m in updated_members_state:
                            r = st_m["row"]
                            ws_next.update(f"D{r}:H{r}", [["", st_m["new_hcp"], "", "", ""]])
                            ws_next.update_acell(f"K{r}", "")
                        ws_next.batch_clear(["N3:N30", "Q3:Q30"])

                    # 暫存白天算出的獎金總額供晚上第二階段自動帶入
                    st.session_state["stage1_prize_total"] = total_prize_paid

                    # --- 產生 LINE 公告文字 ---
                    st.success(f"🎉 第一階段結算完成並已寫回 Google 試算表！本月實支獎金總計：{total_prize_paid:,} 元")
                    if next_sheet_name:
                        st.info(f"📅 已同步在雲端試算表最前方預建下個月分頁：**{next_sheet_name}**，並帶入最新差點！")

                    line_msg = f"🏆【捷寶建築高爾夫球隊 {current_sheet_name} 頒獎公告】🏆\n"
                    for aw_name, w_name, pr, note in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr}元）\n"
                    line_msg += f"💰 本月實支獎金合計：{total_prize_paid:,} 元\n"

                    line_msg += "\n📉【下月差點異動（僅前三名調整）】\n"
                    hcp_changed = [p for p in participants if p["new_hcp"] != p["hcp"]]
                    if hcp_changed:
                        for p in hcp_changed:
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}（{p['hcp_reason']}）\n"
                    else:
                        line_msg += "• 本次無差點變動\n"

                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 原差點 {p['hcp']} / 淨桿 {p['net']} / 新差點 {p['new_hcp']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=280)

                    # --- 生成第一階段 PDF（成績總計與頒獎名單） ---
                    pdf = FPDF()
                    pdf.add_page()
                    has_cjk = setup_pdf_font(pdf)

                    pdf.set_font("CJK" if has_cjk else "Helvetica", size=15)
                    pdf.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆 {current_sheet_name} 成績與頒獎公告", new_x="LMARGIN", new_y="NEXT", align="C")
                    pdf.ln(2)

                    # 區塊一：得獎名單表
                    pdf.set_font("CJK" if has_cjk else "Helvetica", size=11)
                    pdf.cell(0, 8, "一、本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT")
                    pdf.set_font("CJK" if has_cjk else "Helvetica", size=9)
                    col_w1 = [35, 38, 28, 89]
                    headers1 = ["獎項名稱", "獲獎會員", "獎金(元)", "資格與備註說明"]
                    for i, h_txt in enumerate(headers1):
                        pdf.cell(col_w1[i], 7, h_txt, border=1, align="C")
                    pdf.ln()

                    for aw_name, w_name, pr, note in winners_list:
                        pdf.cell(col_w1[0], 6.5, aw_name, border=1, align="C")
                        pdf.cell(col_w1[1], 6.5, w_name if w_name else "—", border=1, align="C")
                        pdf.cell(col_w1[2], 6.5, f"{pr:,}" if w_name else "0", border=1, align="R")
                        pdf.cell(col_w1[3], 6.5, f" {note}", border=1, align="L")
                        pdf.ln()

                    pdf.cell(col_w1[0] + col_w1[1], 7, "本月實支獎金小計", border=1, align="C")
                    pdf.cell(col_w1[2], 7, f"{total_prize_paid:,}", border=1, align="R")
                    pdf.cell(col_w1[3], 7, " 已同步寫入雲端計分表", border=1, align="L")
                    pdf.ln(10)

                    # 區塊二：全體會員成績總覽表
                    pdf.set_font("CJK" if has_cjk else "Helvetica", size=11)
                    pdf.cell(0, 8, "二、全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT")
                    pdf.set_font("CJK" if has_cjk else "Helvetica", size=8.5)
                    col_w2 = [16, 26, 18, 18, 18, 18, 20, 18, 19, 19]
                    headers2 = ["名次", "姓名", "總桿", "原差點", "淨桿", "新差點", "異動", "本月博蒂", "累計博蒂", "連槓次數"]
                    for i, h_txt in enumerate(headers2):
                        pdf.cell(col_w2[i], 7, h_txt, border=1, align="C")
                    pdf.ln()

                    sorted_all = sorted(updated_members_state, key=lambda x: (x["rank"], x["no"]))
                    for st_m in sorted_all:
                        rk_str = str(st_m["rank"]) if st_m["attended"] else "請假"
                        diff = st_m["new_hcp"] - st_m["hcp"]
                        diff_str = f"{diff:+d}" if diff != 0 else "0"
                        row_vals = [
                            rk_str,
                            st_m["name"],
                            str(st_m["gross"]),
                            str(st_m["hcp"]),
                            str(st_m["net"]),
                            str(st_m["new_hcp"]),
                            diff_str,
                            str(st_m["birdie"]) if st_m["attended"] else "-",
                            str(st_m["new_bt"]),
                            str(st_m["new_ms"]),
                        ]
                        for i, v_txt in enumerate(row_vals):
                            pdf.cell(col_w2[i], 6, v_txt, border=1, align="C")
                        pdf.ln()

                    pdf_bytes = bytes(pdf.output())
                    st.download_button(
                        label=f"📥 下載《{current_sheet_name}_成績與頒獎公告.pdf》",
                        data=pdf_bytes,
                        file_name=f"捷寶球隊_{current_sheet_name}_成績與頒獎公告.pdf",
                        mime="application/pdf"
                    )

                except Exception as e:
                    st.error(f"❌ 結算寫入雲端時發生錯誤：{type(e).__name__} - {str(e)}")


# ==========================================
# 第二階段：晚上回填財務與結算餘額
# ==========================================
with tab2:
    st.subheader(f"💰 {current_sheet_name}｜晚宴回填支出與結算球隊餘額")
    st.caption("系統會自動從 Google 試算表《第17屆會費收支明細表》抓取「上期結轉餘額」與「本月會費收入」，只需填入三項支出即可產出財務報表 PDF。")

    # 自動讀取雲端財務資料
    auto_prev_bal = 0
    auto_dues_income = 0
    auto_prize_default = st.session_state.get("stage1_prize_total", 0)
    auto_dining_default = 0
    auto_misc_default = 0
    fin_fetch_ok = False
    fin_rows_cache = []

    try:
        sh = open_spreadsheet()
        if "第17屆會費收支明細表" in [w.title for w in sh.worksheets()]:
            ws_fin = sh.worksheet("第17屆會費收支明細表")
            fin_vals = ws_fin.get_all_values()
            fin_rows_cache = fin_vals
            # 尋找期初結轉餘額 (第5列 H5) 與前一個月累計結餘
            target_row_idx = 4 + int(month_num)  # 0-based: row 5 is index 4 (期初), row 6 is index 5 (1月)
            if len(fin_vals) > 4:
                prev_bal_candidate = safe_int(fin_vals[4][7], 0) if len(fin_vals[4]) > 7 else 0
                for r_i in range(5, target_row_idx):
                    if r_i < len(fin_vals) and len(fin_vals[r_i]) > 7 and str(fin_vals[r_i][7]).strip() != "":
                        prev_bal_candidate = safe_int(fin_vals[r_i][7], prev_bal_candidate)
                auto_prev_bal = prev_bal_candidate

            if target_row_idx < len(fin_vals):
                cur_fin_row = fin_vals[target_row_idx]
                if len(cur_fin_row) > 2:
                    auto_dues_income = safe_int(cur_fin_row[2], 0)
                if len(cur_fin_row) > 3 and auto_prize_default == 0:
                    auto_prize_default = safe_int(cur_fin_row[3], 0)
                if len(cur_fin_row) > 4:
                    auto_dining_default = safe_int(cur_fin_row[4], 0)
                if len(cur_fin_row) > 5:
                    auto_misc_default = safe_int(cur_fin_row[5], 0)

            # 若有《會員繳納會費表》，也同步加總該月份會費欄位確認最新實收
            if "會員繳納會費表" in [w.title for w in sh.worksheets()]:
                ws_dues = sh.worksheet("會員繳納會費表")
                dues_vals = ws_dues.get_all_values()
                dues_col_idx = 3 + int(month_num)  # E欄(1月)=index 4
                sum_dues = 0
                for d_r in range(4, len(dues_vals)):
                    row_d = dues_vals[d_r]
                    if len(row_d) > dues_col_idx and str(row_d[0]).strip().isdigit():
                        sum_dues += safe_int(row_d[dues_col_idx], 0)
                if sum_dues > 0:
                    auto_dues_income = sum_dues

            fin_fetch_ok = True
            st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額 **{auto_prev_bal:,} 元** ｜ 本月會費收入 **{auto_dues_income:,} 元**")
        else:
            st.warning("⚠️ 雲端試算表尚未偵測到《第17屆會費收支明細表》分頁，請確認已將財務工作表匯入同一份試算表中。")
    except Exception as e:
        st.error(f"❌ 自動讀取雲端財務資料失敗：{type(e).__name__} - {str(e)}")

    # 三項支出輸入框
    st.markdown("### 📝 輸入本月三項支出金額")
    fc1, fc2, fc3 = st.columns(3)
    with fc1:
        prize_spend = st.number_input("支出(1)：球敘獎金（元）", min_value=0, value=int(auto_prize_default), step=100)
    with fc2:
        dining_spend = st.number_input("支出(2)：球敘餐飲（元）", min_value=0, value=int(auto_dining_default), step=100)
    with fc3:
        misc_spend = st.number_input("支出(3)：球敘雜支（元）", min_value=0, value=int(auto_misc_default), step=50)

    total_expense = prize_spend + dining_spend + misc_spend
    net_change = auto_dues_income - total_expense
    ending_balance = auto_prev_bal + net_change

    # 即時餘額試算看板
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("上期結轉餘額", f"{auto_prev_bal:,} 元")
    m2.metric("本月會費收入", f"+{auto_dues_income:,} 元")
    m3.metric("本月三項支出合計", f"-{total_expense:,} 元")
    m4.metric("結算後最新餘額", f"{ending_balance:,} 元", delta=f"{net_change:+,} 元")

    if st.button("💾 儲存財務收支至雲端並產出《花費結餘與累計收支》PDF", type="primary"):
        with st.spinner("正在將財務數據寫回 Google 試算表並生成 PDF 報表..."):
            try:
                sh = open_spreadsheet()
                if "第17屆會費收支明細表" not in [w.title for w in sh.worksheets()]:
                    raise ValueError("找不到《第17屆會費收支明細表》分頁，無法寫入。")

                ws_fin = sh.worksheet("第17屆會費收支明細表")
                sheet_row = 5 + int(month_num)  # 1月=第6列, 2月=第7列...
                ws_fin.update(f"B{sheet_row}:H{sheet_row}", [[
                    current_sheet_name,
                    auto_dues_income,
                    prize_spend,
                    dining_spend,
                    misc_spend,
                    net_change,
                    ending_balance
                ]])

                # 重新讀取整張《第17屆會費收支明細表》以繪製完整 1~12 月累計總覽
                updated_fin_vals = ws_fin.get_all_values()

                fin_line_msg = (
                    f"💰【捷寶建築高爾夫球隊 {current_sheet_name} 財務收支結算】💰\n"
                    f"• 上期結轉餘額：{auto_prev_bal:,} 元\n"
                    f"• 本月會費收入：+{auto_dues_income:,} 元\n"
                    f"• 支出(1) 球敘獎金：-{prize_spend:,} 元\n"
                    f"• 支出(2) 球敘餐飲：-{dining_spend:,} 元\n"
                    f"• 支出(3) 球敘雜支：-{misc_spend:,} 元\n"
                    f"• 本月支出合計：-{total_expense:,} 元\n"
                    f"• 本月收支淨額：{net_change:+,} 元\n"
                    f"🏦 結算後最新餘額：{ending_balance:,} 元"
                )
                st.success("✅ 財務收支已成功寫入 Google 試算表《第17屆會費收支明細表》！")
                st.text_area("📋 財務公告（可直接複製貼至 LINE 群組）：", value=fin_line_msg, height=220)

                # 生成財務收支 PDF（《本期花費結餘明細》＋《1～12月累計收支總覽》）
                pdf_f = FPDF()
                pdf_f.add_page()
                has_cjk = setup_pdf_font(pdf_f)

                pdf_f.set_font("CJK" if has_cjk else "Helvetica", size=15)
                pdf_f.cell(0, 10, f"捷寶建築高爾夫球隊 第17屆 {current_sheet_name} 財務收支與結餘報表", new_x="LMARGIN", new_y="NEXT", align="C")
                pdf_f.ln(3)

                # 第一部分：本期花費結餘明細
                pdf_f.set_font("CJK" if has_cjk else "Helvetica", size=11)
                pdf_f.cell(0, 8, f"一、本期（{current_sheet_name}）花費與結餘明細", new_x="LMARGIN", new_y="NEXT")
                pdf_f.set_font("CJK" if has_cjk else "Helvetica", size=9.5)
                cw_a = [65, 45, 80]
                for i, h_t in enumerate(["收支項目", "金額 (新台幣/元)", "備註說明"]):
                    pdf_f.cell(cw_a[i], 7, h_t, border=1, align="C")
                pdf_f.ln()

                summary_items = [
                    ("上期結轉餘額", f"{auto_prev_bal:,}", "承接上期累計結餘（含期初結轉）"),
                    ("收入：會員會費入帳", f"+{auto_dues_income:,}", "由雲端《會員繳納會費表》自動加總"),
                    ("支出(1)：球敘獎金", f"-{prize_spend:,}", "本次例賽實際頒發獎金總額"),
                    ("支出(2)：球敘餐飲", f"-{dining_spend:,}", "賽後晚宴餐飲費用"),
                    ("支出(3)：球敘雜支", f"-{misc_spend:,}", "飲料、球資、雜項支出"),
                    ("本月三項支出合計", f"-{total_expense:,}", "支出(1) + 支出(2) + 支出(3)"),
                    ("本月收支淨額", f"{net_change:+,}", "本月會費收入 - 本月支出合計"),
                    ("結算後最新球隊總餘額", f"{ending_balance:,}", "上期結轉餘額 + 本月收支淨額"),
                ]
                for item_lbl, amt_str, desc_str in summary_items:
                    pdf_f.cell(cw_a[0], 7, f" {item_lbl}", border=1, align="L")
                    pdf_f.cell(cw_a[1], 7, amt_str, border=1, align="R")
                    pdf_f.cell(cw_a[2], 7, f" {desc_str}", border=1, align="L")
                    pdf_f.ln()

                pdf_f.ln(6)

                # 第二部分：第17屆（1～12月）累計收支總覽
                pdf_f.set_font("CJK" if has_cjk else "Helvetica", size=11)
                pdf_f.cell(0, 8, "二、第17屆（116年度 1～12月）累計收支總覽表", new_x="LMARGIN", new_y="NEXT")
                pdf_f.set_font("CJK" if has_cjk else "Helvetica", size=8)
                cw_b = [16, 26, 22, 21, 21, 20, 22, 24, 18]
                headers_b = ["月份", "球場摘要", "會費收入", "支出(1)獎金", "支出(2)餐飲", "支出(3)雜支", "當月淨額", "累計結餘", "備註"]
                for i, h_t in enumerate(headers_b):
                    pdf_f.cell(cw_b[i], 7, h_t, border=1, align="C")
                pdf_f.ln()

                # 期初列
                init_bal_disp = safe_int(updated_fin_vals[4][7], auto_prev_bal) if len(updated_fin_vals) > 4 and len(updated_fin_vals[4]) > 7 else auto_prev_bal
                pdf_f.cell(cw_b[0], 6.5, "期初", border=1, align="C")
                pdf_f.cell(cw_b[1], 6.5, "上屆移交結轉", border=1, align="C")
                for _ in range(5):
                    pdf_f.cell(cw_b[2], 6.5, "—", border=1, align="C")
                pdf_f.cell(cw_b[7], 6.5, f"{init_bal_disp:,}", border=1, align="R")
                pdf_f.cell(cw_b[8], 6.5, "期初基準", border=1, align="C")
                pdf_f.ln()

                tot_inc, tot_p1, tot_p2, tot_p3 = 0, 0, 0, 0
                for m_idx in range(1, 13):
                    r_idx = 4 + m_idx
                    r_data = updated_fin_vals[r_idx] if r_idx < len(updated_fin_vals) else []
                    m_lbl = f"{m_idx}月"
                    c_lbl = r_data[1] if len(r_data) > 1 and r_data[1] else "—"
                    inc_v = safe_int(r_data[2], 0) if len(r_data) > 2 else 0
                    p1_v = safe_int(r_data[3], 0) if len(r_data) > 3 else 0
                    p2_v = safe_int(r_data[4], 0) if len(r_data) > 4 else 0
                    p3_v = safe_int(r_data[5], 0) if len(r_data) > 5 else 0
                    net_v = safe_int(r_data[6], inc_v - p1_v - p2_v - p3_v) if len(r_data) > 6 and str(r_data[6]).strip() != "" else (inc_v - p1_v - p2_v - p3_v)
                    bal_v = safe_int(r_data[7], 0) if len(r_data) > 7 and str(r_data[7]).strip() != "" else ""
                    note_v = r_data[8] if len(r_data) > 8 else ""

                    tot_inc += inc_v
                    tot_p1 += p1_v
                    tot_p2 += p2_v
                    tot_p3 += p3_v

                    has_activity = (inc_v != 0 or p1_v != 0 or p2_v != 0 or p3_v != 0 or bal_v != "")
                    vals_b = [
                        m_lbl,
                        c_lbl,
                        f"{inc_v:,}" if has_activity else "0",
                        f"{p1_v:,}" if has_activity else "0",
                        f"{p2_v:,}" if has_activity else "0",
                        f"{p3_v:,}" if has_activity else "0",
                        f"{net_v:+,}" if has_activity else "0",
                        f"{bal_v:,}" if bal_v != "" else "—",
                        note_v
                    ]
                    for i, v_t in enumerate(vals_b):
                        al = "R" if i in (2, 3, 4, 5, 6, 7) else "C"
                        pdf_f.cell(cw_b[i], 6, v_t, border=1, align=al)
                    pdf_f.ln()

                # 全年度合計列
                tot_net = tot_inc - tot_p1 - tot_p2 - tot_p3
                tot_vals = [
                    "合計",
                    "第17屆全年度",
                    f"{tot_inc:,}",
                    f"{tot_p1:,}",
                    f"{tot_p2:,}",
                    f"{tot_p3:,}",
                    f"{tot_net:+,}",
                    f"{ending_balance:,}",
                    ""
                ]
                for i, v_t in enumerate(tot_vals):
                    al = "R" if i in (2, 3, 4, 5, 6, 7) else "C"
                    pdf_f.cell(cw_b[i], 7, v_t, border=1, align=al)
                pdf_f.ln()

                pdf_f_bytes = bytes(pdf_f.output())
                st.download_button(
                    label=f"📥 下載《{current_sheet_name}_財務收支與累計總覽.pdf》",
                    data=pdf_f_bytes,
                    file_name=f"捷寶球隊_{current_sheet_name}_財務收支與累計總覽.pdf",
                    mime="application/pdf"
                )

            except Exception as e:
                st.error(f"❌ 儲存財務收支時發生錯誤：{type(e).__name__} - {str(e)}")
