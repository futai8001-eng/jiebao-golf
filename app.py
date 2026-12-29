import streamlit as st
import openpyxl
from openpyxl.utils import get_column_letter
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os, re, time

st.set_page_config(page_title="捷寶建築高爾夫球隊雲端統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜雲端自動計分與財務結算系統")

def get_secret_val(key, default=""):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return default

def get_gspread_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    raw_info = dict(st.secrets["gcp_service_account"])
    pid = raw_info.get("project_id", "even-equinox-519108-c2")
    raw_info["client_email"] = f"golf-bot@{pid}.iam.gserviceaccount.com"
    raw_info["auth_uri"] = "https://accounts.google.com/o/oauth2/auth"
    raw_info["token_uri"] = "https://oauth2.googleapis.com/token"
    raw_info["auth_provider_x509_cert_url"] = "https://www.googleapis.com/oauth2/v1/certs"
    raw_info["client_x509_cert_url"] = f"https://www.googleapis.com/robot/v1/metadata/x509/golf-bot%40{pid}.iam.gserviceaccount.com"
    creds = Credentials.from_service_account_info(raw_info, scopes=scopes)
    return gspread.authorize(creds)

def parse_num(val, default=0):
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return int(round(val))
    s = re.sub(r"[^0-9.-]", "", str(val))
    try:
        return int(round(float(s))) if s else default
    except Exception:
        return default

def split_names(s):
    if not s:
        return []
    return [x.strip() for x in re.split(r"[,，、\s]+", str(s)) if x.strip()]

def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

def init_pdf_font(pdf):
    font_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansTC-Regular.otf",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
    ]
    for fp in font_candidates:
        if os.path.exists(fp):
            pdf.add_font("NotoSans", "", fp)
            pdf.add_font("NotoSans", "B", fp)
            return True
    return False

cn_months = {1:"一月", 2:"二月", 3:"三月", 4:"四月", 5:"五月", 6:"六月", 7:"七月", 8:"八月", 9:"九月", 10:"十月", 11:"十一月", 12:"十二月"}

# 側邊欄設定
with st.sidebar:
    st.header("⚙️ 雲端系統設定")
    saved_key = get_secret_val("GEMINI_API_KEY", "")
    if saved_key:
        st.success("✅ AI 辨識金鑰已自動載入")
        api_key = saved_key
    else:
        api_key = st.text_input("Google Gemini API Key", type="password")

    saved_url = get_secret_val("SHEET_URL", "")
    if saved_url and "docs.google.com/spreadsheets" in saved_url:
        st.success("✅ Google 試算表已自動連線")
        sheet_url = saved_url
    else:
        sheet_url = st.text_input("Google 試算表完整網址", value=saved_url)

    st.divider()
    st.subheader("📅 本次例賽設定")
    month_num = st.number_input("本次月份數字（1~12）", min_value=1, max_value=12, value=1)
    course_name = st.text_input("本次球場名稱", value="再興")
    month_label = f"{cn_months[month_num]}{course_name.strip()}"
    st.info(f"📌 本次結算分頁名稱：**{month_label}**")

    st.divider()
    st.subheader("⏭️ 預約下個月賽程")
    next_month_num = 1 if month_num == 12 else month_num + 1
    next_course = st.text_input(f"下個月（{cn_months[next_month_num]}）球場名稱（選填）", placeholder="例如：美麗華")
    next_month_label = f"{cn_months[next_month_num]}{next_course.strip()}" if next_course.strip() else ""
    if next_month_label:
        st.caption(f"✨ 結算後將自動預建分頁：**{next_month_label}**（帶入最新差點）")

# 兩階段獨立頁籤
tab1, tab2 = st.tabs(["🏆 第一階段：球場現場成績統計與頒獎", "💰 第二階段：晚上回填財務與結算餘額"])

# ==========================================
# 第一階段：球場現場成績統計與頒獎
# ==========================================
with tab1:
    st.subheader("1️⃣ 上傳比賽照片（系統自動從雲端抓取上月最新差點）")
    c_up1, c_up2 = st.columns(2)
    with c_up1:
        score_imgs = st.file_uploader("📋 上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="score_imgs")
        flag_n1_imgs = st.file_uploader("🚩 近洞獎旗幟照片（4名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="n1_imgs")
    with c_up2:
        flag_n2_imgs = st.file_uploader("🚩 二近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="n2_imgs")
        flag_n3_imgs = st.file_uploader("🚩 三近洞獎旗幟照片（2名）", type=["jpg", "jpeg", "png"], accept_multiple_files=True, key="n3_imgs")

    if st.button("🚀 自動抓取雲端資料並開始 AI 判讀", type="primary"):
        if not api_key or not sheet_url:
            st.error("請確認左側已載入 Gemini API Key 與 Google 試算表網址！")
        elif not score_imgs and not flag_n1_imgs and not flag_n2_imgs and not flag_n3_imgs:
            st.warning("請至少上傳一張成績單或旗幟照片！")
        else:
            with st.spinner("正在讀取雲端會員差點並進行 AI 影像判讀（遇尖峰時段將自動重試與切換備援模型）..."):
                step_name = "連線 Google 試算表"
                try:
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws_score = sh.get_worksheet(0)
                    all_rows = ws_score.get_all_values()

                    members = []
                    for idx in range(2, len(all_rows)):
                        row_vals = all_rows[idx]
                        no_str = str(row_vals[0]).strip() if len(row_vals) > 0 else ""
                        name_str = str(row_vals[1]).strip() if len(row_vals) > 1 else ""
                        if no_str.isdigit() and name_str:
                            orig_hcp = parse_num(row_vals[4] if len(row_vals) > 4 else "", 0)
                            prev_new_hcp = parse_num(row_vals[7] if len(row_vals) > 7 else "", None)
                            active_hcp = prev_new_hcp if prev_new_hcp is not None else orig_hcp
                            members.append({
                                "row": idx + 1,
                                "no": int(no_str),
                                "name": name_str,
                                "target": parse_num(row_vals[2] if len(row_vals) > 2 else "", 999),
                                "hcp": active_hcp,
                                "birth": parse_num(row_vals[18] if len(row_vals) > 18 else "", 1970),
                                "won_gross": parse_num(row_vals[20] if len(row_vals) > 20 else "", 0),
                                "birdies_total": parse_num(row_vals[21] if len(row_vals) > 21 else "", 0),
                                "miss_streak": parse_num(row_vals[22] if len(row_vals) > 22 else "", 0),
                                "won_improve": parse_num(row_vals[23] if len(row_vals) > 23 else "", 0),
                            })

                    step_name = "呼叫 Google Gemini AI 判讀照片"
                    client = genai.Client(api_key=api_key.strip())
                    member_names = [m["name"] for m in members]
                    prompt = f'''
                    你是捷寶建築高爾夫球隊統計官。現有正式會員名單共{len(members)}位：{member_names}。
                    我會依序傳入不同分類的照片（已附上標籤），請嚴格判讀並只回傳純 JSON 格式（不要有 markdown 標記）：
                    1. scores: 陣列，每筆包含 name(務必精準對齊正式會員名單本名；若不在名單內則為來賓，請設 is_guest:true), gross(18洞總桿整數), birdie(小鳥隻數), eagle(老鷹隻數), hole_in_one(一桿進洞隻數)。
                    2. near_pins: 物件，包含 near_1(最多4名), near_2(最多2名), near_3(最多2名)。
                       重要規則：
                       - 每張旗幟照片上方已標註屬於「近洞獎」、「二近洞獎」或「三近洞獎」，請對號填入對應欄位。
                       - 旗面上方被橫線劃掉的舊簽名一律忽略不算，只抓每支旗子「最下面（最底端）未被劃掉的簽名」作為獲獎者，並對齊會員本名。
                       - 若字跡太潦草無法確定，請寫 "待確認:猜測名字"。
                    3. warnings: 陣列，列出缺半場(OUT/IN)或字跡潦草需人工確認的提醒。
                    格式範例：
                    {{"scores":[{{"name":"謝孟勳","gross":83,"birdie":1,"eagle":0,"hole_in_one":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                    '''
                    contents = [prompt]
                    if score_imgs:
                        contents.append("【以下為球場成績單照片】")
                        for f in score_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag_n1_imgs:
                        contents.append("【以下為「近洞獎」旗幟照片（取每支旗子最下面未被劃掉的簽名）】")
                        for f in flag_n1_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag_n2_imgs:
                        contents.append("【以下為「二近洞獎」旗幟照片（取每支旗子最下面未被劃掉的簽名）】")
                        for f in flag_n2_imgs:
                            contents.append(resize_image_for_api(f))
                    if flag_n3_imgs:
                        contents.append("【以下為「三近洞獎」旗幟照片（取每支旗子最下面未被劃掉的簽名）】")
                        for f in flag_n3_imgs:
                            contents.append(resize_image_for_api(f))

                    res = None
                    last_err = None
                    models_to_try = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-3.5-flash-lite", "gemini-2.5-pro"]
                    for model_name in models_to_try:
                        for attempt in range(2):
                            try:
                                res = client.models.generate_content(model=model_name, contents=contents)
                                break
                            except (errors.ClientError, errors.ServerError) as api_err:
                                last_err = api_err
                                err_str = str(api_err)
                                if any(code in err_str for code in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "404"]):
                                    if attempt == 0 and ("503" in err_str or "UNAVAILABLE" in err_str):
                                        time.sleep(2.5)
                                        continue
                                    break
                                else:
                                    raise api_err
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

                except (errors.ClientError, errors.ServerError) as e:
                    err_msg = str(e)
                    if "503" in err_msg or "UNAVAILABLE" in err_msg:
                        st.error("⏳ Google AI 伺服器目前瞬間高負載（503 忙碌中）：系統已自動重試與切換多個模型仍遇尖峰，請等待約 10～15 秒後再點擊一次「自動抓取雲端資料並開始 AI 判讀」即可！")
                    elif "API_KEY_INVALID" in err_msg or "400" in err_msg:
                        st.error("❌ API Key 無效：請檢查 Secrets 裡的 GEMINI_API_KEY 是否正確。")
                    elif "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                        st.error("⏳ 免費額度暫時達到請求上限（429）：請等待 30 秒後再試一次。")
                    else:
                        st.error(f"❌ 在【{step_name}】階段發生連線錯誤：{err_msg}")
                except Exception as e:
                    st.error(f"❌ 在【{step_name}】階段發生錯誤：{type(e).__name__} - {repr(e)}")

    # 核對與結算區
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
            near1_str = st.text_input("🚩 近洞獎（4名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_1", [])))
        with n_col2:
            near2_str = st.text_input("🚩 二近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_2", [])))
        with n_col3:
            near3_str = st.text_input("🚩 三近洞獎（2名，逗號分隔）", value=", ".join(data.get("near_pins", {}).get("near_3", [])))

        if st.button("✅ 確認成績無誤，產出成績總計與頒獎名單", type="primary"):
            with st.spinner("正在依照章程計算差點與獎項，並寫回雲端資料庫..."):
                try:
                    score_map = {str(s.get("name", "")).strip(): s for s in edited_scores if not s.get("is_guest")}

                    participants = []
                    for m in members:
                        sc = score_map.get(m["name"])
                        if sc and parse_num(sc.get("gross"), 0) > 0:
                            gross = parse_num(sc["gross"])
                            net = gross - m["hcp"]
                            participants.append({
                                **m,
                                "gross": gross,
                                "net": net,
                                "birdie": parse_num(sc.get("birdie"), 0),
                                "eagle": parse_num(sc.get("eagle"), 0),
                                "hio": parse_num(sc.get("hole_in_one"), 0)
                            })

                    participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
                    for idx, p in enumerate(participants, start=1):
                        p["rank"] = idx

                    def calc_new_hcp(p):
                        h = p["hcp"]
                        rk = p["rank"]
                        if rk > 3:
                            return h
                        net = p["net"]
                        under_par = max(0, 72 - net)
                        if h <= 9:
                            rank_ded = {1: 1, 2: 0, 3: 0}.get(rk, 0)
                            par_ded = int(under_par * 0.25 + 0.5)
                        elif h <= 18:
                            rank_ded = {1: 2, 2: 1, 3: 0}.get(rk, 0)
                            par_ded = int(under_par * (1 / 3) + 0.5)
                        elif h <= 27:
                            rank_ded = {1: 3, 2: 2, 3: 1}.get(rk, 0)
                            par_ded = int(under_par * 0.5 + 0.5)
                        else:
                            rank_ded = {1: 4, 2: 3, 3: 2}.get(rk, 0)
                            par_ded = int(under_par * 1.0 + 0.5)
                        total_deduct = min(10, rank_ded + par_ded)
                        return max(0, h - total_deduct)

                    for p in participants:
                        p["new_hcp"] = calc_new_hcp(p)

                    winners_list = []
                    won_names = set()

                    # 1. 總桿冠軍
                    eligible_gross = [p for p in participants if p["won_gross"] == 0]
                    eligible_gross.sort(key=lambda x: (x["gross"], x["hcp"], x["birth"]))
                    gross_champ = eligible_gross[0]["name"] if eligible_gross else ""
                    if gross_champ:
                        winners_list.append(("總桿冠軍", gross_champ, 800, f"總桿 {eligible_gross[0]['gross']} 桿"))
                        won_names.add(gross_champ)
                    else:
                        winners_list.append(("總桿冠軍", "", 800, "從缺"))

                    # 2. 淨桿前三名
                    for rk, title, prize in [(1, "淨桿冠軍", 1000), (2, "淨桿亞軍", 800), (3, "淨桿季軍", 500)]:
                        wp = next((p for p in participants if p["rank"] == rk), None)
                        w = wp["name"] if wp else ""
                        note = f"淨桿 {wp['net']} 桿" if wp else ""
                        winners_list.append((title, w, prize, note))
                        if w:
                            won_names.add(w)

                    # 3. 幸運獎7
                    wp7 = next((p for p in participants if p["rank"] == 7), None)
                    w7 = wp7["name"] if wp7 else ""
                    winners_list.append(("幸運獎7", w7, 200, "淨桿第 7 名" if w7 else ""))
                    if w7:
                        won_names.add(w7)

                    # 4. BB獎（倒數第二，差點>=15）
                    bb_winner = ""
                    if len(participants) >= 2:
                        for cand in reversed(participants[:-1]):
                            if cand["hcp"] >= 15:
                                bb_winner = cand["name"]
                                break
                    winners_list.append(("BB獎", bb_winner, 500, "倒數第二順延(差點>=15)" if bb_winner else ""))
                    if bb_winner:
                        won_names.add(bb_winner)

                    # 5. 近洞、二近洞、三近洞（皆不受差點限制）
                    n1 = split_names(near1_str)[:4]
                    n2 = split_names(near2_str)[:2]
                    n3 = split_names(near3_str)[:2]

                    for i in range(4):
                        w = n1[i] if i < len(n1) else ""
                        winners_list.append(("近洞獎", w, 200, "短洞近洞" if w else ""))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n2[i] if i < len(n2) else ""
                        winners_list.append(("二近洞獎", w, 200, "四桿洞二近洞" if w else ""))
                        if w:
                            won_names.add(w)
                    for i in range(2):
                        w = n3[i] if i < len(n3) else ""
                        winners_list.append(("三近洞獎", w, 200, "五桿洞三近洞" if w else ""))
                        if w:
                            won_names.add(w)

                    # 6. 博蒂獎（年度上限10隻）
                    birdie_winners = []
                    for p in participants:
                        avail = max(0, 10 - p["birdies_total"])
                        cnt = min(p["birdie"], avail)
                        for _ in range(cnt):
                            birdie_winners.append(p["name"])
                            won_names.add(p["name"])
                    for i in range(max(3, len(birdie_winners))):
                        w = birdie_winners[i] if i < len(birdie_winners) else ""
                        winners_list.append(("博蒂獎", w, 300, "單洞低於標準桿1桿" if w else ""))

                    # 7. 跳獎 5, 10, 15（無跳20）
                    for j_rk in [5, 10, 15]:
                        w = next((p["name"] for p in participants if p["rank"] == j_rk), "")
                        winners_list.append((f"跳獎{j_rk}", w, 200, f"淨桿第 {j_rk} 名" if w else "人數未達從缺"))
                        if w:
                            won_names.add(w)

                    # 8. 能量獎（前兩次未得獎且本次出席未得其他獎）
                    energy_winners = [p["name"] for p in participants if p["name"] not in won_names and p["miss_streak"] >= 2]
                    if energy_winners:
                        for ew in energy_winners:
                            winners_list.append(("能量獎", ew, 300, "連續三次出席未得獎"))
                    else:
                        winners_list.append(("能量獎", "", 300, "無人符合"))

                    # 9. 進步獎（年度限領1次）
                    imp_winners = [p["name"] for p in participants if p["gross"] <= p["target"] and p["won_improve"] == 0]
                    if imp_winners:
                        for iw in imp_winners:
                            winners_list.append(("進步獎", iw, 1000, "突破個人進步目標桿"))
                            won_names.add(iw)
                    else:
                        winners_list.append(("進步獎", "", 1000, "無人達標"))

                    # 10. 老鷹獎
                    eagle_winners = [p["name"] for p in participants for _ in range(p["eagle"])]
                    if eagle_winners:
                        for egw in eagle_winners:
                            winners_list.append(("老鷹獎", egw, 2000, "單洞低於標準桿2桿"))
                            won_names.add(egw)
                    else:
                        winners_list.append(("老鷹獎", "", 2000, "無人擊出"))

                    # 單次批次寫回雲端 Google 試算表
                    gc = get_gspread_client()
                    sh = gc.open_by_url(sheet_url.strip())
                    ws = sh.get_worksheet(0)
                    ws.update_title(month_label)

                    p_dict = {p["name"]: p for p in participants}
                    batch_data = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表"]]}]

                    for m in members:
                        r = m["row"]
                        p = p_dict.get(m["name"])
                        if p:
                            new_won_gross = 1 if (m["won_gross"] == 1 or m["name"] == gross_champ) else 0
                            new_birdie_tot = min(10, m["birdies_total"] + p["birdie"])
                            new_streak = 0 if (m["name"] in won_names or m["name"] in energy_winners) else (m["miss_streak"] + 1)
                            new_won_imp = 1 if (m["won_improve"] == 1 or m["name"] in imp_winners) else 0
                            m["new_won_gross"] = new_won_gross
                            m["new_birdie_tot"] = new_birdie_tot
                            m["new_streak"] = new_streak
                            m["new_won_imp"] = new_won_imp

                            batch_data.append({"range": f"D{r}", "values": [[p["gross"]]]})
                            batch_data.append({"range": f"H{r}", "values": [[p["new_hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[p["birdie"] if p["birdie"] > 0 else ""]]})
                            batch_data.append({"range": f"U{r}:X{r}", "values": [[new_won_gross, new_birdie_tot, new_streak, new_won_imp]]})
                        else:
                            m["new_won_gross"] = m["won_gross"]
                            m["new_birdie_tot"] = m["birdies_total"]
                            m["new_streak"] = m["miss_streak"]
                            m["new_won_imp"] = m["won_improve"]
                            batch_data.append({"range": f"D{r}", "values": [[""]]})
                            batch_data.append({"range": f"H{r}", "values": [[m["hcp"]]]})
                            batch_data.append({"range": f"K{r}", "values": [[""]]})

                    total_prize_paid = sum(pr for _, w, pr, _ in winners_list if w)
                    award_rows = []
                    for aw_name, w_name, pr, _ in winners_list:
                        award_rows.append([aw_name, w_name, "", pr, pr if w_name else ""])
                    while len(award_rows) < 23:
                        award_rows.append(["", "", "", "", ""])
                    batch_data.append({"range": f"M3:Q{2 + len(award_rows)}", "values": award_rows})
                    ws.batch_update(batch_data, value_input_option="USER_ENTERED")

                    # 若有填寫下個月球場，自動預建下個月分頁
                    if next_month_label:
                        existing_titles = [s.title for s in sh.worksheets()]
                        if next_month_label not in existing_titles:
                            ws_next = sh.duplicate_sheet(source_sheet_id=ws.id, insert_sheet_index=0, new_sheet_name=next_month_label)
                            next_batch = [{"range": "A1", "values": [[f"捷寶建築高爾夫球隊第17屆{next_month_label}例賽計分表"]]}]
                            for m in members:
                                r = m["row"]
                                p = p_dict.get(m["name"])
                                next_hcp = p["new_hcp"] if p else m["hcp"]
                                next_batch.append({"range": f"D{r}:H{r}", "values": [["", next_hcp, "", "", ""]]})
                                next_batch.append({"range": f"K{r}", "values": [[""]]})
                            next_batch.append({"range": "N3:N25", "values": [[""] for _ in range(23)]})
                            next_batch.append({"range": "Q3:Q25", "values": [[""] for _ in range(23)]})
                            ws_next.batch_update(next_batch, value_input_option="USER_ENTERED")

                    st.session_state["day_prize_total"] = total_prize_paid

                    st.success(f"🎉 現場成績結算完成並已寫回雲端《{month_label}》！本月實支獎金總計：{total_prize_paid:,} 元" + (f"（已同步預建下月分頁《{next_month_label}》）" if next_month_label else ""))

                    line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 頒獎公告】🏆\n"
                    for aw_name, w_name, pr, _ in winners_list:
                        if w_name:
                            line_msg += f"• {aw_name}：{w_name}（{pr:,}元）\n"
                    line_msg += f"\n💰 本月實支獎金小計：{total_prize_paid:,} 元\n"
                    line_msg += "\n📉【下月差點異動（僅限前三名調整）】\n"
                    changed_hcp = [p for p in participants if p["new_hcp"] != p["hcp"]]
                    if changed_hcp:
                        for p in changed_hcp:
                            line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}（-{p['hcp']-p['new_hcp']}）\n"
                    else:
                        line_msg += "• 本次無差點變動\n"
                    line_msg += "\n📊【全體參賽成績總覽】\n"
                    for p in participants:
                        line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 原差點 {p['hcp']} / 淨桿 {p['net']} / 新差點 {p['new_hcp']}\n"

                    st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=260)

                    # 生成正式表格版《成績總計與頒獎名單》PDF
                    pdf = FPDF(orientation="P", unit="mm", format="A4")
                    pdf.set_auto_page_break(auto=True, margin=12)
                    has_cjk = init_pdf_font(pdf)
                    fn = "NotoSans" if has_cjk else "Helvetica"

                    pdf.add_page()
                    pdf.set_font(fn, "B", 15)
                    pdf.cell(0, 9, f"捷寶建築高爾夫球隊 第17屆【{month_label}】成績總計與頒獎公告", new_x="LMARGIN", new_y="NEXT", align="C")
                    pdf.ln(2)

                    pdf.set_font(fn, "B", 11)
                    pdf.set_fill_color(30, 58, 95)
                    pdf.set_text_color(255, 255, 255)
                    pdf.cell(0, 7, "  一、本次球敘得獎名單與獎金明細", new_x="LMARGIN", new_y="NEXT", fill=True)

                    pdf.set_text_color(0, 0, 0)
                    pdf.set_fill_color(230, 238, 248)
                    pdf.set_font(fn, "B", 9)
                    w_cols = [38, 42, 32, 74]
                    headers_w = ["獎項名稱", "獲獎會員", "獎金 (元)", "資格與得獎備註"]
                    for h_txt, cw in zip(headers_w, w_cols):
                        pdf.cell(cw, 6.5, h_txt, border=1, align="C", fill=True)
                    pdf.ln()

                    pdf.set_font(fn, "", 9)
                    for aw_name, w_name, pr, note in winners_list:
                        if not w_name and aw_name in ["老鷹獎", "進步獎", "能量獎"]:
                            continue
                        pdf.cell(w_cols[0], 6, aw_name, border=1, align="C")
                        pdf.cell(w_cols[1], 6, w_name if w_name else "從缺", border=1, align="C")
                        pdf.cell(w_cols[2], 6, f"{pr:,}" if w_name else "-", border=1, align="R")
                        pdf.cell(w_cols[3], 6, f" {note}", border=1, align="L")
                        pdf.ln()

                    pdf.set_font(fn, "B", 9.5)
                    pdf.set_fill_color(245, 245, 245)
                    pdf.cell(w_cols[0] + w_cols[1], 6.5, "本月實支獎金總計", border=1, align="C", fill=True)
                    pdf.cell(w_cols[2], 6.5, f"{total_prize_paid:,} 元", border=1, align="R", fill=True)
                    pdf.cell(w_cols[3], 6.5, f" 出席 {len(participants)} 人 / 請假 {len(members)-len(participants)} 人", border=1, align="L", fill=True)
                    pdf.ln(9)

                    pdf.set_font(fn, "B", 11)
                    pdf.set_fill_color(30, 58, 95)
                    pdf.set_text_color(255, 255, 255)
                    pdf.cell(0, 7, "  二、全體會員成績總計與下月差點異動表", new_x="LMARGIN", new_y="NEXT", fill=True)

                    pdf.set_text_color(0, 0, 0)
                    pdf.set_fill_color(230, 238, 248)
                    pdf.set_font(fn, "B", 8)
                    s_cols = [13, 21, 15, 15, 15, 15, 16, 13, 15, 14, 17, 17]
                    headers_s = ["名次", "會員姓名", "總桿", "原差點", "淨桿", "新差點", "差點異動", "博蒂", "累計博蒂", "連槓", "總桿冠軍", "進步獎"]
                    for h_txt, cw in zip(headers_s, s_cols):
                        pdf.cell(cw, 6.5, h_txt, border=1, align="C", fill=True)
                    pdf.ln()

                    pdf.set_font(fn, "", 8)
                    all_display = sorted(members, key=lambda x: p_dict[x["name"]]["rank"] if x["name"] in p_dict else 999)
                    for m in all_display:
                        p = p_dict.get(m["name"])
                        gross_status = "已領" if m.get("new_won_gross", m["won_gross"]) == 1 else "未領"
                        imp_status = "已領" if m.get("new_won_imp", m["won_improve"]) == 1 else "未領"
                        if p:
                            diff = p["new_hcp"] - p["hcp"]
                            diff_str = f"{diff}" if diff < 0 else "0"
                            row_cells = [
                                str(p["rank"]), p["name"], str(p["gross"]), str(p["hcp"]),
                                str(p["net"]), str(p["new_hcp"]), diff_str,
                                str(p["birdie"]) if p["birdie"] > 0 else "-",
                                f"{m['new_birdie_tot']}/10", str(m["new_streak"]),
                                gross_status, imp_status
                            ]
                        else:
                            row_cells = [
                                "請假", m["name"], "-", str(m["hcp"]), "-", str(m["hcp"]),
                                "0", "-", f"{m['birdies_total']}/10", str(m["miss_streak"]),
                                gross_status, imp_status
                            ]
                        for idx_c, (txt, cw) in enumerate(zip(row_cells, s_cols)):
                            if idx_c in (10, 11) and txt == "已領":
                                pdf.set_text_color(180, 40, 40)
                                pdf.set_font(fn, "B", 8)
                            else:
                                pdf.set_text_color(0, 0, 0)
                                pdf.set_font(fn, "", 8)
                            pdf.cell(cw, 5.8, txt, border=1, align="C")
                        pdf.set_text_color(0, 0, 0)
                        pdf.ln()

                    pdf_bytes = bytes(pdf.output())
                    st.download_button(
                        label=f"📥 下載【{month_label}】成績總計與頒獎名單 PDF",
                        data=pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_成績與頒獎公告.pdf",
                        mime="application/pdf"
                    )
                except Exception as e:
                    st.error(f"❌ 結算寫入失敗：{type(e).__name__} - {repr(e)}")

# ==========================================
# 第二階段：晚上回填財務與結算餘額
# ==========================================
with tab2:
    st.subheader(f"💰 【{month_label}】晚上回填花費與結算餘額")
    st.caption("系統自動從雲端《第17屆會費收支明細表》與《會員繳納會費表》抓取期初餘額及會費入帳，只需填入下列三項支出即可產出財務報表。")

    if sheet_url:
        try:
            gc = get_gspread_client()
            sh = gc.open_by_url(sheet_url.strip())
            ws_fin = sh.worksheet("第17屆會費收支明細表")
            fin_vals = ws_fin.get_all_values()

            init_bal = parse_num(fin_vals[4][7] if len(fin_vals) > 4 and len(fin_vals[4]) > 7 else "", 0)
            prev_bal = init_bal
            for m_idx in range(1, month_num):
                r_idx = 4 + m_idx
                if len(fin_vals) > r_idx and len(fin_vals[r_idx]) > 7 and str(fin_vals[r_idx][7]).strip() != "":
                    prev_bal = parse_num(fin_vals[r_idx][7], prev_bal)

            dues_income = 0
            if "會員繳納會費表" in [s.title for s in sh.worksheets()]:
                ws_dues = sh.worksheet("會員繳納會費表")
                dues_vals = ws_dues.get_all_values()
                col_idx = 3 + month_num
                for r_i in range(4, len(dues_vals)):
                    row_d = dues_vals[r_i]
                    if len(row_d) > 0 and str(row_d[0]).strip().isdigit() and len(row_d) > col_idx:
                        dues_income += parse_num(row_d[col_idx], 0)
            if dues_income == 0:
                cur_r = 4 + month_num
                if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 2:
                    dues_income = parse_num(fin_vals[cur_r][2], 0)

            cur_r = 4 + month_num
            db_prize = parse_num(fin_vals[cur_r][3] if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 3 else "", 0)
            db_dining = parse_num(fin_vals[cur_r][4] if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 4 else "", 0)
            db_misc = parse_num(fin_vals[cur_r][5] if len(fin_vals) > cur_r and len(fin_vals[cur_r]) > 5 else "", 0)
            default_prize = st.session_state.get("day_prize_total", db_prize)

            st.success(f"✅ 已自動抓取雲端數據：上期結轉餘額 **{prev_bal:,} 元** ｜ 本月會費收入 **{dues_income:,} 元**")

            col_e1, col_e2, col_e3 = st.columns(3)
            with col_e1:
                in_prize = st.number_input("支出(1)：球敘獎金金額", min_value=0, value=int(default_prize), step=100)
            with col_e2:
                in_dining = st.number_input("支出(2)：球敘餐飲金額", min_value=0, value=int(db_dining), step=100)
            with col_e3:
                in_misc = st.number_input("支出(3)：球敘雜支金額", min_value=0, value=int(db_misc), step=100)

            month_net = dues_income - (in_prize + in_dining + in_misc)
            final_bal = prev_bal + month_net

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("上期結轉餘額", f"{prev_bal:,} 元")
            m2.metric("本月實收會費", f"+{dues_income:,} 元")
            m3.metric("本月支出合計", f"-{(in_prize + in_dining + in_misc):,} 元")
            m4.metric("結算後最新餘額", f"{final_bal:,} 元", delta=f"{month_net:+,} 元")

            if st.button("💾 儲存支出至雲端並產出財務報告 PDF", type="primary"):
                with st.spinner("正在寫回雲端《第17屆會費收支明細表》並生成財務 PDF..."):
                    target_row = 5 + month_num
                    ws_fin.batch_update([
                        {"range": f"B{target_row}:F{target_row}", "values": [[month_label, dues_income, in_prize, in_dining, in_misc]]}
                    ], value_input_option="USER_ENTERED")

                    fin_updated = ws_fin.get_all_values()

                    pdf_f = FPDF(orientation="P", unit="mm", format="A4")
                    pdf_f.set_auto_page_break(auto=True, margin=12)
                    has_cjk = init_pdf_font(pdf_f)
                    fn = "NotoSans" if has_cjk else "Helvetica"

                    pdf_f.add_page()
                    pdf_f.set_font(fn, "B", 15)
                    pdf_f.cell(0, 9, f"捷寶建築高爾夫球隊 第17屆【{month_label}】財務收支與結餘報告", new_x="LMARGIN", new_y="NEXT", align="C")
                    pdf_f.ln(3)

                    pdf_f.set_font(fn, "B", 11)
                    pdf_f.set_fill_color(30, 58, 95)
                    pdf_f.set_text_color(255, 255, 255)
                    pdf_f.cell(0, 7, "  一、本期花費與會費結餘明細", new_x="LMARGIN", new_y="NEXT", fill=True)

                    pdf_f.set_text_color(0, 0, 0)
                    pdf_f.set_font(fn, "", 10)
                    summary_items = [
                        ("上期結轉餘額（含第16屆期初結轉）", f"{prev_bal:,} 元"),
                        ("收入：本月實收會員會費", f"+ {dues_income:,} 元"),
                        ("支出(1)：每月球敘獎金", f"- {in_prize:,} 元"),
                        ("支出(2)：球敘餐飲", f"- {in_dining:,} 元"),
                        ("支出(3)：球敘雜支", f"- {in_misc:,} 元"),
                        ("本月收支淨額", f"{month_net:+,} 元"),
                        ("結算後最新球隊總餘額", f"{final_bal:,} 元")
                    ]
                    for idx_s, (label_s, val_s) in enumerate(summary_items):
                        is_last = (idx_s == len(summary_items) - 1)
                        pdf_f.set_font(fn, "B" if is_last else "", 10)
                        pdf_f.set_fill_color(230, 238, 248) if is_last else pdf_f.set_fill_color(255, 255, 255)
                        pdf_f.cell(125, 7.5, f"  {label_s}", border=1, align="L", fill=is_last)
                        pdf_f.cell(61, 7.5, f"{val_s}  ", border=1, align="R", fill=is_last)
                        pdf_f.ln()

                    pdf_f.ln(8)

                    pdf_f.set_font(fn, "B", 11)
                    pdf_f.set_fill_color(30, 58, 95)
                    pdf_f.set_text_color(255, 255, 255)
                    pdf_f.cell(0, 7, "  二、第17屆（1～12月）累計收支總覽", new_x="LMARGIN", new_y="NEXT", fill=True)

                    pdf_f.set_text_color(0, 0, 0)
                    pdf_f.set_fill_color(230, 238, 248)
                    pdf_f.set_font(fn, "B", 8.5)
                    f_cols = [15, 25, 24, 24, 24, 24, 24, 26]
                    f_headers = ["月份", "球場/摘要", "會費收入", "支出(1)獎金", "支出(2)餐飲", "支出(3)雜支", "當月淨額", "累計結餘"]
                    for h_t, cw in zip(f_headers, f_cols):
                        pdf_f.cell(cw, 6.5, h_t, border=1, align="C", fill=True)
                    pdf_f.ln()

                    pdf_f.set_font(fn, "", 8.5)
                    pdf_f.cell(f_cols[0], 6, "期初", border=1, align="C")
                    pdf_f.cell(f_cols[1], 6, "第16屆結轉", border=1, align="C")
                    for _ in range(5):
                        pdf_f.cell(f_cols[2], 6, "-", border=1, align="C")
                    pdf_f.cell(f_cols[7], 6, f"{init_bal:,}", border=1, align="R")
                    pdf_f.ln()

                    running_bal = init_bal
                    tot_inc = tot_p = tot_d = tot_m = 0
                    for m_i in range(1, 13):
                        r_row = fin_updated[4 + m_i] if len(fin_updated) > (4 + m_i) else []
                        m_title = f"{m_i}月"
                        c_name = r_row[1] if len(r_row) > 1 else ""
                        inc_v = dues_income if m_i == month_num else parse_num(r_row[2] if len(r_row) > 2 else "", 0)
                        p_v = in_prize if m_i == month_num else parse_num(r_row[3] if len(r_row) > 3 else "", 0)
                        d_v = in_dining if m_i == month_num else parse_num(r_row[4] if len(r_row) > 4 else "", 0)
                        m_v = in_misc if m_i == month_num else parse_num(r_row[5] if len(r_row) > 5 else "", 0)

                        has_activity = (m_i <= month_num) or any([inc_v, p_v, d_v, m_v])
                        if has_activity:
                            net_v = inc_v - (p_v + d_v + m_v)
                            running_bal += net_v
                            tot_inc += inc_v
                            tot_p += p_v
                            tot_d += d_v
                            tot_m += m_v
                            vals_row = [m_title, c_name, f"{inc_v:,}", f"{p_v:,}", f"{d_v:,}", f"{m_v:,}", f"{net_v:+,}", f"{running_bal:,}"]
                        else:
                            vals_row = [m_title, c_name, "-", "-", "-", "-", "-", "-"]

                        for idx_fc, (vt, cw) in enumerate(zip(vals_row, f_cols)):
                            al = "C" if idx_fc < 2 or vt == "-" else "R"
                            pdf_f.cell(cw, 6, vt, border=1, align=al)
                        pdf_f.ln()

                    pdf_f.set_font(fn, "B", 8.5)
                    pdf_f.set_fill_color(245, 245, 245)
                    tot_net = tot_inc - (tot_p + tot_d + tot_m)
                    tot_cells = ["合計", "全年度累計", f"{tot_inc:,}", f"{tot_p:,}", f"{tot_d:,}", f"{tot_m:,}", f"{tot_net:+,}", f"{running_bal:,}"]
                    for idx_fc, (vt, cw) in enumerate(zip(tot_cells, f_cols)):
                        al = "C" if idx_fc < 2 else "R"
                        pdf_f.cell(cw, 6.5, vt, border=1, align=al, fill=True)
                    pdf_f.ln()

                    fin_pdf_bytes = bytes(pdf_f.output())
                    st.success(f"🎉 財務資料已寫回雲端《第17屆會費收支明細表》！結算後最新餘額為 {final_bal:,} 元")

                    fin_line_msg = (
                        f"💰【捷寶建築高爾夫球隊 {month_label} 財務收支快報】💰\n"
                        f"• 上期結轉餘額：{prev_bal:,} 元\n"
                        f"• 本月實收會費：+{dues_income:,} 元\n"
                        f"• 支出(1) 球敘獎金：-{in_prize:,} 元\n"
                        f"• 支出(2) 球敘餐飲：-{in_dining:,} 元\n"
                        f"• 支出(3) 球敘雜支：-{in_misc:,} 元\n"
                        f"• 本月收支淨額：{month_net:+,} 元\n"
                        f"🏦 最新球隊總餘額：{final_bal:,} 元"
                    )
                    st.text_area("📋 LINE 財務公告快報：", value=fin_line_msg, height=200)
                    st.download_button(
                        label=f"📥 下載【{month_label}】財務收支與累計總覽 PDF",
                        data=fin_pdf_bytes,
                        file_name=f"捷寶球隊_{month_label}_財務收支報告.pdf",
                        mime="application/pdf"
                    )
        except Exception as e:
            st.error(f"❌ 自動讀取雲端財務資料失敗：{type(e).__name__} - {repr(e)}")
