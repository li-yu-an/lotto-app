from collections import Counter
import itertools
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="今彩 539 智慧統計 App", page_icon="📊", layout="wide"
)

st.title("今彩 539 智慧統計 App（Word 智慧資料庫與自動滾動）")
st.write(
    "請在下方上傳您的 1000 筆開獎 Word 檔（.docx）。上傳後系統會記憶在記憶體中；"
    "每當您手動新增最新一期時，會自動加入最下方並刪除最舊的一期。"
)

# --- 資料庫初始化與 Word 檔上傳區段 ---
if "df_data" not in st.session_state or st.session_state["df_data"] is None:
    st.session_state["df_data"] = None

# 若尚未載入資料，顯示上傳介面
if (
    st.session_state["df_data"] is None
    or len(st.session_state["df_data"]) < 10
):
    st.info("📌 目前尚無資料，請先上傳您的歷史開獎 Word 檔 (.docx)")
    uploaded_file = st.file_uploader(
        "選擇您的今彩 539 歷史開獎 Word 檔", type=["docx"]
    )
    if uploaded_file is not None:
        try:
            import docx

            doc = docx.Document(uploaded_file)
            table_data = []
            for table in doc.tables:
                for row in table.rows:
                    row_data = [cell.text.strip() for cell in row.cells]
                    if row_data:
                        table_data.append(row_data)

            if len(table_data) > 0:
                st.session_state["df_data"] = pd.DataFrame(table_data)
                st.success(
                    f"成功載入 Word 檔！共取得 **{len(st.session_state['df_data'])}**"
                    " 筆資料。"
                )
                st.rerun()
            else:
                st.warning("在 Word 檔中找不到任何表格資料，請確認格式。")
        except Exception as e:
            st.error(f"讀取 Word 檔發生錯誤：{e}")
    st.stop()  # 尚未有資料前暫停後續執行

df = st.session_state["df_data"]

# --- 側邊欄或上方：重新上傳或更換檔案選項 ---
with st.expander("📂 需更換資料庫？點此重新上傳 Word 檔"):
    re_uploaded = st.file_uploader("重新上傳 Word 檔", type=["docx"], key="re")
    if re_uploaded is not None:
        try:
            import docx

            doc = docx.Document(re_uploaded)
            table_data = []
            for table in doc.tables:
                for row in table.rows:
                    row_data = [cell.text.strip() for cell in row.cells]
                    if row_data:
                        table_data.append(row_data)
            if len(table_data) > 0:
                st.session_state["df_data"] = pd.DataFrame(table_data)
                st.success(
                    f"已成功覆蓋資料！共取得 **{len(st.session_state['df_data'])}**"
                    " 筆資料。"
                )
                st.rerun()
        except Exception as e:
            st.error(f"讀取 Word 檔發生錯誤：{e}")

st.divider()
st.subheader("➕ 直接在網頁新增最新一期（自動新增並滾動資料）")

with st.form("add_form"):
    c_p, c_b1, c_b2, c_b3, c_b4, c_b5 = st.columns(6)
    with c_p:
        new_period = st.text_input("新期數 (例: 115184)", value="")
    with c_b1:
        new_b1 = st.text_input("第1支", value="")
    with c_b2:
        new_b2 = st.text_input("第2支", value="")
    with c_b3:
        new_b3 = st.text_input("第3支", value="")
    with c_b4:
        new_b4 = st.text_input("第4支", value="")
    with c_b5:
        new_b5 = st.text_input("第5支", value="")

    submitted = st.form_submit_button("🚀 確認新增最新一期（自動滾動舊資料）")
    if submitted:
        if new_period and new_b1 and new_b2 and new_b3 and new_b4 and new_b5:
            new_row = pd.Series([
                new_period.strip(),
                new_b1.strip().zfill(2),
                new_b2.strip().zfill(2),
                new_b3.strip().zfill(2),
                new_b4.strip().zfill(2),
                new_b5.strip().zfill(2),
            ])
            updated_df = pd.concat(
                [df, pd.DataFrame([new_row])], ignore_index=True
            )
            # 若超過 1000 筆則自動移除最舊的一筆（可依需求調整上限）
            if len(updated_df) > 1000:
                updated_df = updated_df.iloc[1:].reset_index(drop=True)

            st.session_state["df_data"] = updated_df
            st.success(
                f"成功新增期數 {new_period}！已自動移除最舊的一筆，目前資料庫共"
                f" {len(updated_df)} 筆。"
            )
            df = st.session_state["df_data"]
            st.rerun()
        else:
            st.warning("請完整填寫期數與 5 支號碼！")

st.divider()
st.subheader("🔍 目前資料庫預覽與查詢設定")

with st.expander(
    f"點此展開檢視目前資料庫（總計 {len(df)} 筆，顯示最後 5 期）"
):
    st.dataframe(df.tail(5), use_container_width=True)

col_a, col_b = st.columns(2)
with col_a:
    period_col = st.number_input(
        "期數所在的欄位編號 (Index)", min_value=0, max_value=10, value=0
    )
with col_b:
    start_ball_col = st.number_input(
        "第 1 支球號起始的欄位編號 (Index)", min_value=0, max_value=10, value=1
    )

st.divider()
st.subheader("📌 請輸入當前最新的 5 支落球順序號碼")

c1, c2, c3, c4, c5 = st.columns(5)
with c1:
    b1 = st.text_input("第 1 支", value="33")
with c2:
    b2 = st.text_input("第 2 支", value="15")
with c3:
    b3 = st.text_input("第 3 支", value="25")
with c4:
    b4 = st.text_input("第 4 支", value="29")
with c5:
    b5 = st.text_input("第 5 支", value="35")

user_inputs = {
    1: b1.strip(),
    2: b2.strip(),
    3: b3.strip(),
    4: b4.strip(),
    5: b5.strip(),
}

if st.button("🚀 開始進行 5 個位置獨立統計、5x5 矩陣、尾數與 1~39 號分析"):
    st.divider()

    global_all_tails = []
    global_all_balls = []
    global_recent_matches = []

    for pos, target_num in user_inputs.items():
        st.markdown(
            f"### 🎯 第 {pos} 支落球（查詢號碼：`{target_num.zfill(2)}`）"
        )

        if not target_num:
            st.warning("未輸入號碼，跳過此欄位。")
            st.markdown("---")
            continue

        matches = []

        for i in range(len(df) - 1):
            try:
                period = str(df.iloc[i, int(period_col)]).strip()
                ball_col_idx = int(start_ball_col) + (pos - 1)
                current_ball = str(df.iloc[i, ball_col_idx]).strip()

                if (
                    current_ball == target_num
                    or current_ball.zfill(2) == target_num.zfill(2)
                ):
                    next_period = str(df.iloc[i + 1, int(period_col)]).strip()
                    next_five = [
                        str(df.iloc[i + 1, int(start_ball_col) + offset])
                        .strip()
                        .zfill(2)
                        for offset in range(5)
                    ]

                    matches.append({
                        "當期期數": period,
                        "當期指定落球": current_ball.zfill(2),
                        "下一期期數": next_period,
                        "下一期落球順序 (1-5支)": "、".join(next_five),
                        "next_five_list": next_five,
                    })
            except Exception:
                continue

        if len(matches) > 0:
            matches.reverse()
            recent_matches = matches[:5]
            global_recent_matches.extend(recent_matches)

            st.write(
                f"在歷史中，總共找到 **{len(matches)}** 筆紀錄，以下列出**最近 5"
                " 期**的下一期實際落球順序："
            )

            display_df = pd.DataFrame(recent_matches)[
                ["當期期數", "當期指定落球", "下一期期數", "下一期落球順序 (1-5支)"]
            ]
            st.dataframe(display_df, use_container_width=True, hide_index=True)

            target_25_balls = []
            for m in recent_matches:
                target_25_balls.extend(m["next_five_list"])

            global_all_balls.extend(target_25_balls)

            st.markdown(f"#### 📊 最近 5 期的下一期共 25 支號碼分佈（5x5 矩陣）")
            matrix_data = [
                target_25_balls[i : i + 5]
                for i in range(0, len(target_25_balls), 5)
            ]
            matrix_df = pd.DataFrame(matrix_data)
            matrix_df.columns = [
                "第 1 格",
                "第 2 格",
                "第 3 格",
                "第 4 格",
                "第 5 格",
            ]
            st.dataframe(matrix_df, use_container_width=True, hide_index=True)

            pos_tails = []
            for ball in target_25_balls:
                tail_digit = ball[-1]
                pos_tails.append(tail_digit)
                global_all_tails.append(tail_digit)

            tail_counts = Counter(pos_tails)
            tail_summary = {
                "尾數": [
                    "0 尾",
                    "1 尾",
                    "2 尾",
                    "3 尾",
                    "4 尾",
                    "5 尾",
                    "6 尾",
                    "7 尾",
                    "8 尾",
                    "9 尾",
                ],
                "次數": [tail_counts.get(str(i), 0) for i in range(10)],
            }
            tail_df = pd.DataFrame(tail_summary)
            st.markdown(f"##### 📌 這 25 支號碼的 0~9 尾數獨立統計次數")
            st.dataframe(tail_df.T, use_container_width=True)

        else:
            st.warning(
                f"在歷史資料中，找不到第 {pos} 支落球開出 `{target_num.zfill(2)}`"
                " 的紀錄。"
            )

        st.markdown("---")

    if len(global_all_tails) > 0:
        st.markdown("### 🏆 【總結】所有查詢位置合計之 0~9 尾數總統計")
        global_counts = Counter(global_all_tails)
        global_summary = {
            "尾數": [
                "0 尾",
                "1 尾",
                "2 尾",
                "3 尾",
                "4 尾",
                "5 尾",
                "6 尾",
                "7 尾",
                "8 尾",
                "9 尾",
            ],
            "總次數": [global_counts.get(str(i), 0) for i in range(10)],
        }
        global_df = pd.DataFrame(global_summary)
        st.dataframe(global_df.T, use_container_width=True)

        st.markdown("---")

        st.markdown(
            "### 📈 【總統計】所有查詢位置合計之【尾數任 3"
            " 支組合】熱門排行榜（由多到少）"
        )
        global_comb_3_counter = Counter()
        for m in global_recent_matches:
            row_tails = sorted(
                list(set([b[-1] for b in m["next_five_list"] if b.isdigit()]))
            )
            if len(row_tails) >= 3:
                for comb in itertools.combinations(row_tails, 3):
                    comb_str = "、".join([f"{t}尾" for t in comb])
                    global_comb_3_counter[comb_str] += 1

        if len(global_comb_3_counter) > 0:
            global_comb_3_data = [
                {"尾數任 3 支組合": c, "出現總次數": cnt}
                for c, cnt in global_comb_3_counter.most_common()
            ]
            st.dataframe(
                pd.DataFrame(global_comb_3_data),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("符合尾數達 3 個以上的期數不足，無法組成任 3 支尾數組合。")

        st.markdown("---")

        st.markdown(
            "### 🎲 【1~39 號總統計表格】全數 125 支號碼各號開出次數（依尾數分排對齊）"
        )
        ball_total_counts = Counter(global_all_balls)

        recent_6_counts = Counter()
        start_idx = max(0, len(df) - 6)
        for i in range(start_idx, len(df)):
            for offset in range(5):
                try:
                    b_val = (
                        str(df.iloc[i, int(start_ball_col) + offset])
                        .strip()
                        .zfill(2)
                    )
                    recent_6_counts[b_val] += 1
                except:
                    pass

        latest_period_balls = set()
        if len(df) > 0:
            for offset in range(5):
                try:
                    b_val = (
                        str(df.iloc[-1, int(start_ball_col) + offset])
                        .strip()
                        .zfill(2)
                    )
                    latest_period_balls.add(b_val)
                except:
                    pass

        tail_rows = []
        for t in range(10):
            row_cells = []
            if t == 0:
                targets = ["10", "20", "30"]
            else:
                targets = [f"{h * 10 + t:02d}" for h in range(4)]

            for n in targets:
                if int(n) <= 39:
                    cnt = ball_total_counts.get(n, 0)
                    r6_cnt = recent_6_counts.get(n, 0)
                    if r6_cnt > 0:
                        row_cells.append(f"{n}號: {cnt}次 (近6期:{r6_cnt}次)")
                    else:
                        row_cells.append(f"{n}號: {cnt}次")
                else:
                    row_cells.append("")

            while len(row_cells) < 4:
                row_cells.append("")

            tail_rows.append(row_cells[:4])

        df_tail_aligned = pd.DataFrame(tail_rows)
        df_tail_aligned.index = [
            "0 尾群",
            "1 尾群",
            "2 尾群",
            "3 尾群",
            "4 尾群",
            "5 尾群",
            "6 尾群",
            "7 尾群",
            "8 尾群",
            "9 尾群",
        ]
        df_tail_aligned.columns = ["第一欄", "第二欄", "第三欄", "第四欄"]


        def color_cells(val):
            if not val or ":" not in val:
                return ""
            num_str = val.split("號")[0].strip()
            if num_str in latest_period_balls:
                return (
                    "background-color: #ffcccc; color: black; font-weight:"
                    " bold;"
                )
            elif (
                num_str in recent_6_counts and recent_6_counts[num_str] > 0
            ):
                return (
                    "background-color: #fff2cc; color: black; font-weight:"
                    " bold;"
                )
            return ""


        styled_df = df_tail_aligned.style.map(color_cells)
        st.dataframe(styled_df, use_container_width=True)