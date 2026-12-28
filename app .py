import streamlit as st
import openpyxl
from google import genai
from google.genai import errors
from PIL import Image
from fpdf import FPDF
import json, io, os

st.set_page_config(page_title="捷寶建築高爾夫球隊統計系統", layout="wide")
st.title("🏌️‍♂️ 捷寶建築高爾夫球隊｜自動計分與財務結算系統")

# 側邊欄：API Key（支援 Secrets 永久儲存）與基本設定
with st.sidebar:
    st.header("⚙️ 系統設定")
    default_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    api_key = st.text_input("Google Gemini API Key", value=default_key, type="password", help="貼上 AIza 開頭的金鑰")
    month_label = st.text_input("本月名稱（工作表名）", value="116年1月(再興)")
    month_num = st.number_input("月份數字（1~12）", min_value=1, max_value=12, value=1)
    st.info("💡 提示：上傳上個月的 Excel 檔與本月照片，系統將自動結算並產出新版 Excel 與 PDF。")

# 步驟 1 & 2：上傳檔案區
col1, col2 = st.columns(2)
with col1:
    st.subheader("1️⃣ 上傳基礎 Excel 檔")
    uploaded_excel = st.file_uploader("請上傳上個月的 Excel 母檔 (.xlsx)", type=["xlsx"])
with col2:
    st.subheader("2️⃣ 上傳本月比賽照片")
    score_imgs = st.file_uploader("上傳球場成績單照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)
    flag_imgs = st.file_uploader("上傳近洞/二近/三近旗幟照片（可多選）", type=["jpg", "jpeg", "png"], accept_multiple_files=True)

# 步驟 3：本月財務收支輸入
st.subheader("3️⃣ 本月財務與會費輸入（選填）")
f_col1, f_col2, f_col3 = st.columns(3)
with f_col1:
    dining_cost = st.number_input("支出(2)：球敘餐飲金額", min_value=0, value=0, step=100)
with f_col2:
    misc_cost = st.number_input("支出(3)：球敘雜支金額", min_value=0, value=0, step=100)
with f_col3:
    paid_members_str = st.text_input("本月繳納會費會員（用逗號分隔姓名）", placeholder="例如：謝孟勳,林振華")

# 圖片自動壓縮函式（避免多張高畫質照片超過免費版傳輸/Token限制）
def resize_image_for_api(uploaded_file, max_size=1280):
    img = Image.open(uploaded_file)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.thumbnail((max_size, max_size))
    return img

# AI 辨識按鈕
if st.button("🚀 開始 AI 判讀與成績試算", type="primary"):
    if not api_key or not uploaded_excel:
        st.error("請先在左側輸入 Gemini API Key，並上傳 Excel 母檔！")
    else:
        with st.spinner("AI 正在判讀成績單與近洞旗幟，請稍候約 10~15 秒..."):
            try:
                wb = openpyxl.load_workbook(uploaded_excel)
                ws_prev = wb.worksheets[0]
                members = []
                for r in range(3, 24):
                    name = str(ws_prev.cell(r, 2).value or "").strip()
                    if name:
                        members.append({
                            "row": r,
                            "no": ws_prev.cell(r, 1).value,
                            "name": name,
                            "target": ws_prev.cell(r, 3).value or 999,
                            "hcp": ws_prev.cell(r, 5).value or 0,
                            "birth": ws_prev.cell(r, 19).value or 1970,
                            "won_gross": ws_prev.cell(r, 21).value or 0,
                            "birdies_total": ws_prev.cell(r, 22).value or 0,
                            "miss_streak": ws_prev.cell(r, 23).value or 0,
                            "won_improve": ws_prev.cell(r, 24).value or 0,
                        })

                client = genai.Client(api_key=api_key.strip())
                member_names = [m["name"] for m in members]
                prompt = f"""
                你是捷寶建築高爾夫球隊統計官。現有會員名單為：{member_names}。
                請判讀我提供的成績單照片與旗幟照片，並嚴格回傳純 JSON 格式（不要有 markdown 標記）：
                1. scores: 陣列，每筆包含 name(比對會員名單，不在名單內則標記 is_guest:true), gross(18洞總桿整數), birdie(隻數), eagle(隻數), hole_in_one(隻數)。
                2. near_pins: 物件，包含 near_1(4名), near_2(2名), near_3(2名)。規則：旗面簽名「越下面（最底端）」者獲獎；若字跡潦草無法確定請寫 "待確認:猜測名字"。
                3. warnings: 陣列，列出缺半場(OUT/IN)或字跡潦草需人工確認的提醒。
                格式範例：
                {{"scores":[{{"name":"謝孟勳","gross":83,"birdie":1,"eagle":0,"hole_in_one":0,"is_guest":false}}],"near_pins":{{"near_1":[],"near_2":[],"near_3":[]}},"warnings":[]}}
                """
                contents = [prompt]
                for img_file in score_imgs + flag_imgs:
                    contents.append(resize_image_for_api(img_file))

                # 優先使用 gemini-2.5-flash，若免費額度達上限則自動切換備援模型
                res = None
                last_err = None
                for model_name in ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-2.5-flash-lite"]:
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

                raw_text = res.text.strip()
                if raw_text.startswith("```json"):
                    raw_text = raw_text[7:]
                elif raw_text.startswith("```"):
                    raw_text = raw_text[3:]
                if raw_text.endswith("```"):
                    raw_text = raw_text[:-3]
                raw_text = raw_text.strip()

                st.session_state["ai_data"] = json.loads(raw_text)
                st.session_state["members"] = members
                st.session_state["wb_bytes"] = uploaded_excel.getvalue()
                st.success("✅ AI 判讀完成！請在下方核對數據。")

            except errors.ClientError as e:
                err_msg = str(e)
                if "API_KEY_INVALID" in err_msg or "400" in err_msg:
                    st.error("❌ API Key 格式有誤或無效：請確認是否完整複製 `AIza...` 開頭的金鑰，且前後沒有多餘空格。")
                elif "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                    st.error("⏳ 免費額度暫時達到每分鐘請求上限（429）：請等待 30 秒後再點擊一次按鈕，或減少單次上傳照片張數。")
                else:
                    st.error(f"❌ Google API 連線錯誤：{err_msg}")
            except Exception as e:
                st.error(f"❌ 發生未預期錯誤：{str(e)}")

# 顯示 AI 辨識結果與微調確認區
if "ai_data" in st.session_state:
    data = st.session_state["ai_data"]
    members = st.session_state["members"]

    if data.get("warnings"):
        for w in data["warnings"]:
            st.warning(f"⚠️ AI 提醒：{w}")

    st.subheader("4️⃣ 核對與微調 AI 辨識結果")
    edited_scores = st.data_editor(data["scores"], num_rows="dynamic", use_container_width=True)

    n_col1, n_col2, n_col3 = st.columns(3)
    with n_col1:
        near1_str = st.text_input("近洞獎（4名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_1", [])))
    with n_col2:
        near2_str = st.text_input("二近洞獎（2名，逗號分隔）", value=",".join(data.get("near_pins", {}).get("near_2", [])))
    with n_col3:
        near3_str = st.text_input("三近洞獎（2名，限差點>20）", value=",".join(data.get("near_pins", {}).get("near_3", [])))

    if st.button("✅ 確認無誤，正式結算並生成報表"):
        wb = openpyxl.load_workbook(io.BytesIO(st.session_state["wb_bytes"]))
        ws = wb.worksheets[0]
        ws.title = month_label
        ws['A1'] = f"捷寶建築高爾夫球隊第17屆{month_label}例賽計分表"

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

        # 排序規則：淨桿低 -> 差點少 -> 出生年早
        participants.sort(key=lambda x: (x["net"], x["hcp"], x["birth"]))
        for idx, p in enumerate(participants, start=1):
            p["rank"] = idx

        # 差點調整規則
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
            if w:
                won_names.add(w)

        # 幸運獎7
        w7 = next((p["name"] for p in participants if p["rank"] == 7), "")
        winners_list.append(("幸運獎7", w7, 200))
        if w7:
            won_names.add(w7)

        # BB獎（倒數第二，差點>=15）
        bb_winner = ""
        if len(participants) >= 2:
            for cand in reversed(participants[:-1]):
                if cand["hcp"] >= 15:
                    bb_winner = cand["name"]
                    break
        winners_list.append(("BB獎", bb_winner, 500))
        if bb_winner:
            won_names.add(bb_winner)

        # 近洞/二近/三近
        n1 = [x.strip() for x in near1_str.split(",") if x.strip()][:4]
        n2 = [x.strip() for x in near2_str.split(",") if x.strip()][:2]
        n3_raw = [x.strip() for x in near3_str.split(",") if x.strip()]
        hcp_dict = {m["name"]: m["hcp"] for m in members}
        n3 = [x for x in n3_raw if hcp_dict.get(x, 0) > 20][:2]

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

        # 博蒂獎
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

        # 跳獎 5, 10, 15
        for j_rk in [5, 10, 15]:
            w = next((p["name"] for p in participants if p["rank"] == j_rk), "")
            winners_list.append((f"跳獎{j_rk}", w, 200))
            if w:
                won_names.add(w)

        # 能量獎（前兩次未得獎且本次出席未得其他獎）
        energy_winners = []
        for p in participants:
            if p["name"] not in won_names and p["miss_streak"] >= 2:
                energy_winners.append(p["name"])
        if energy_winners:
            for ew in energy_winners:
                winners_list.append(("能量獎", ew, 300))
        else:
            winners_list.append(("能量獎", "", 300))

        # 進步獎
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

        # 寫回 Excel Sheet 1
        p_dict = {p["name"]: p for p in participants}
        for m in members:
            r = m["row"]
            p = p_dict.get(m["name"])
            if p:
                ws.cell(r, 4, p["gross"])
                ws.cell(r, 8, p["new_hcp"])
                ws.cell(r, 11, p["birdie"] if p["birdie"] > 0 else "")
                if m["name"] == gross_champ:
                    ws.cell(r, 21, 1)
                ws.cell(r, 22, min(10, m["birdies_total"] + p["birdie"]))
                if m["name"] in won_names or m["name"] in energy_winners:
                    ws.cell(r, 23, 0)
                else:
                    ws.cell(r, 23, m["miss_streak"] + 1)
                if m["name"] in imp_winners:
                    ws.cell(r, 24, 1)
            else:
                ws.cell(r, 4, "")
                ws.cell(r, 8, m["hcp"])

        total_prize_paid = sum(pr for _, w, pr in winners_list if w)
        for idx, (aw_name, w_name, pr) in enumerate(winners_list):
            r = 3 + idx
            ws.cell(r, 13, aw_name)
            ws.cell(r, 14, w_name)
            ws.cell(r, 16, pr)
            ws.cell(r, 17, pr if w_name else "")

        # 更新財務與會費表
        if "第17屆會費收支明細表" in wb.sheetnames and "會員繳納會費表" in wb.sheetnames:
            ws_fin = wb["第17屆會費收支明細表"]
            ws_dues = wb["會員繳納會費表"]
            paid_list = [x.strip() for x in paid_members_str.split(",") if x.strip()]
            due_std = ws_dues["C2"].value or 0
            for r in range(5, 26):
                m_name = str(ws_dues.cell(r, 2).value or "").strip()
                if m_name in paid_list:
                    ws_dues.cell(r, 4 + month_num, due_std)
            fin_row = 5 + month_num
            ws_fin.cell(fin_row, 2, month_label)
            ws_fin.cell(fin_row, 4, total_prize_paid)
            ws_fin.cell(fin_row, 5, dining_cost)
            ws_fin.cell(fin_row, 6, misc_cost)

        excel_out = io.BytesIO()
        wb.save(excel_out)
        excel_out.seek(0)

        st.success(f"🎉 結算完成！本月實支獎金總計：{total_prize_paid:,} 元")
        line_msg = f"🏆【捷寶建築高爾夫球隊 {month_label} 頒獎公告】🏆\n"
        for aw_name, w_name, pr in winners_list:
            if w_name:
                line_msg += f"• {aw_name}：{w_name}（{pr}元）\n"
        line_msg += "\n📉【下月差點異動】\n"
        for p in participants:
            if p["new_hcp"] != p["hcp"]:
                line_msg += f"• {p['name']}：{p['hcp']} ➔ {p['new_hcp']}\n"
        line_msg += "\n📊【全體參賽成績總覽】\n"
        for p in participants:
            line_msg += f"第{p['rank']}名 {p['name']}：總桿 {p['gross']} / 差點 {p['hcp']} / 淨桿 {p['net']}\n"

        st.text_area("📋 點擊右上角複製，可直接貼到球隊 LINE 群組：", value=line_msg, height=280)

        # 產出完整 PDF 報表
        pdf = FPDF()
        pdf.add_page()
        font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
        if os.path.exists(font_path):
            pdf.add_font("NotoSans", "", font_path)
            pdf.set_font("NotoSans", size=14)
        else:
            pdf.set_font("Helvetica", size=14)
        pdf.cell(0, 10, f"捷寶建築高爾夫球隊 {month_label} 成績與頒獎公告", new_x="LMARGIN", new_y="NEXT", align="C")
        if os.path.exists(font_path):
            pdf.set_font("NotoSans", size=10)
        for line in line_msg.split("\n"):
            pdf.cell(0, 7, line, new_x="LMARGIN", new_y="NEXT")
        pdf_bytes = bytes(pdf.output())

        d_col1, d_col2 = st.columns(2)
        with d_col1:
            st.download_button("📥 下載更新後 Excel（下月用）", data=excel_out, file_name=f"捷寶球隊_{month_label}_結算檔.xlsx")
        with d_col2:
            st.download_button("📥 下載成績與頒獎 PDF", data=pdf_bytes, file_name=f"捷寶球隊_{month_label}_公告.pdf")
