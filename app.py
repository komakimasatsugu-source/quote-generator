import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from io import BytesIO
import re
import csv
import json

# 定数設定
PRICE_TABLE = {
    "新規制作": [
        {"category": "動画", "name": "15～30秒動画（1～2スライド）", "base_price": 35000},
        {"category": "動画", "name": "15～30秒動画（3～4スライド）", "base_price": 50000},
        {"category": "動画", "name": "15～30秒動画（5～6スライド）", "base_price": 60000},
        {"category": "動画", "name": "1テロップ編集動画", "base_price": 15000},
        {"category": "静止画", "name": "静止画コンテンツ作成", "base_price": 30000},
        {"category": "静止画", "name": "静止画コンテンツ サイズ変更", "base_price": 5000},
    ],
    "改訂": [
        {"category": "動画", "name": "静止画コンテンツ（約15秒）＋1テロップ編集（約15秒）", "base_price": 20000},
        {"category": "動画", "name": "15～30秒動画（1～4スライド）", "base_price": 15000},
        {"category": "静止画", "name": "静止画コンテンツ サイズ変更", "base_price": 5000},
    ]
}

OPTIONS = [
    {"name": "商品差し替え（1件あたり）", "tiers": [{"label": "数量指定", "price": 5000}]},
    {"name": "QRコード差し替え", "tiers": [{"label": "1～5件", "price": 5000}, {"label": "6～10件", "price": 10000}]},
    {"name": "チェーンロゴ差し替え", "tiers": [{"label": "1～5件", "price": 5000}, {"label": "6～10件", "price": 10000}]},
    {"name": "縦型編集（1件あたり）", "tiers": [{"label": "数量指定", "price": 10000}]},
    {"name": "AI音声作成（1件あたり）", "tiers": [{"label": "数量指定", "price": 20000}]},
    {"name": "色味変更（1件あたり）", "tiers": [{"label": "数量指定", "price": 10000}]},
    {"name": "その他修正（1件あたり）", "tiers": [{"label": "数量指定", "price": 5000}]},
]

# Streamlit設定
st.set_page_config(
    page_title="見積書ジェネレーター",
    page_icon="📊",
    layout="wide"
)

# セッション状態初期化
if 'custom_items' not in st.session_state:
    st.session_state.custom_items = []

def format_currency(amount):
    """金額を¥12,345形式でフォーマット"""
    return f"¥{amount:,}"

def generate_quote_number():
    """見積番号を自動生成"""
    today = datetime.now()
    date_str = today.strftime("%Y%m%d")

    # セッション状態に日付ごとのカウンターを保存
    if 'quote_counter' not in st.session_state:
        st.session_state.quote_counter = {}

    if date_str not in st.session_state.quote_counter:
        st.session_state.quote_counter[date_str] = 1

    counter = st.session_state.quote_counter[date_str]
    return f"EST-{date_str}-{counter:03d}"

def collect_selected_items():
    """選択された項目を標準化された形式で収集"""
    items = []

    # 新規制作・改訂
    for table_name in ["新規制作", "改訂"]:
        if f"{table_name}_selections" in st.session_state:
            for i, item in enumerate(PRICE_TABLE[table_name]):
                key = f"{table_name}_{i}"
                if st.session_state.get(f"{key}_selected", False):
                    qty = st.session_state.get(f"{key}_qty", 1)
                    items.append({
                        "category": f"{table_name}({item['category']})",
                        "name": item["name"],
                        "unit_price": item["base_price"],
                        "qty": qty,
                        "note": "",
                        "line_total": item["base_price"] * qty
                    })

    # オプション
    for i, option in enumerate(OPTIONS):
        key = f"option_{i}"
        if st.session_state.get(f"{key}_selected", False):
            tier_idx = st.session_state.get(f"{key}_tier", 0)
            tier = option["tiers"][tier_idx]
            qty = st.session_state.get(f"{key}_qty", 1)

            if tier["label"] == "数量指定":
                price = tier["price"] * qty
                note = f"{qty}件"
            else:
                price = tier["price"]
                note = tier["label"]

            items.append({
                "category": "オプション",
                "name": option["name"],
                "unit_price": price,
                "qty": 1,
                "note": note,
                "line_total": price
            })

    # 自由記入
    for item in st.session_state.custom_items:
        if item.get("name") and item.get("unit_price", 0) > 0:
            qty = max(1, item.get("qty", 1))
            items.append({
                "category": "自由記入",
                "name": item["name"],
                "unit_price": int(round(item["unit_price"])),
                "qty": qty,
                "note": item.get("note", ""),
                "line_total": int(round(item["unit_price"])) * qty
            })

    return items

def calc_totals(items, discount, tax_rate):
    """合計金額を計算"""
    subtotal = sum(item["line_total"] for item in items)
    discount = min(discount, subtotal)  # 値引きは小計を超えない
    taxable_amount = max(0, subtotal - discount)
    tax_amount = round(taxable_amount * tax_rate / 100)
    total_amount = taxable_amount + tax_amount

    return {
        "subtotal": subtotal,
        "discount": discount,
        "taxable_amount": taxable_amount,
        "tax_amount": tax_amount,
        "total_amount": total_amount
    }

def build_excel(items, header_info, totals, filename):
    """スクリーンショット形式に合わせたExcelファイルを生成"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積書"

    # フォント設定
    font_title = Font(name="Yu Gothic", size=14, bold=True)
    font_header = Font(name="Yu Gothic", size=10, bold=True)
    font_normal = Font(name="Yu Gothic", size=9)
    font_small = Font(name="Yu Gothic", size=8)

    # 罫線設定
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    thick_border = Border(
        left=Side(style='thick'),
        right=Side(style='thick'),
        top=Side(style='thick'),
        bottom=Side(style='thick')
    )

    # 背景色設定
    gray_fill = PatternFill(start_color="D0D0D0", end_color="D0D0D0", fill_type="solid")
    red_fill = PatternFill(start_color="FFB6C1", end_color="FFB6C1", fill_type="solid")

    # タイトル「御見積書」
    ws.merge_cells('D1:F1')
    ws['D1'] = "御見積書"
    ws['D1'].font = font_title
    ws['D1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['D1'].border = thick_border

    # 右上の会社印欄
    ws.merge_cells('H1:I2')
    ws['H1'] = "会社印"
    ws['H1'].font = font_small
    ws['H1'].alignment = Alignment(horizontal='center', vertical='center')
    ws['H1'].border = thin_border
    ws['H1'].fill = red_fill

    # 基本情報テーブル
    ws['A4'] = "品名"
    ws['A4'].font = font_header
    ws['A4'].fill = gray_fill
    ws['A4'].border = thin_border

    ws.merge_cells('B4:H4')
    ws['B4'] = header_info.get('project_name', '動画ストリーミング動画制作・POP')
    ws['B4'].font = font_normal
    ws['B4'].border = thin_border

    ws['A5'] = "金額"
    ws['A5'].font = font_header
    ws['A5'].fill = gray_fill
    ws['A5'].border = thin_border

    ws.merge_cells('B5:H5')
    ws['B5'] = f"{totals['total_amount']:,} 円（税込み）"
    ws['B5'].font = font_normal
    ws['B5'].border = thin_border

    ws['A6'] = "支払条件"
    ws['A6'].font = font_header
    ws['A6'].fill = gray_fill
    ws['A6'].border = thin_border

    ws.merge_cells('B6:H6')
    ws['B6'] = "納品現金渡り"
    ws['B6'].font = font_normal
    ws['B6'].border = thin_border

    # メインテーブルヘッダー
    row = 8
    headers = ["項目", "内容", "数量", "単位", "単価", "金額"]
    header_widths = [2, 4, 1, 1, 1, 1]  # 列の相対幅

    col = 1
    for i, header in enumerate(headers):
        if header_widths[i] > 1:
            end_col = col + header_widths[i] - 1
            ws.merge_cells(f'{get_column_letter(col)}{row}:{get_column_letter(end_col)}{row}')

        cell = ws.cell(row=row, column=col, value=header)
        cell.font = font_header
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.fill = red_fill
        cell.border = thick_border

        col += header_widths[i]

    # 企画費セクション
    row += 1
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = "企画費"
    ws[f'A{row}'].font = font_header
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'A{row}'].fill = gray_fill
    ws[f'A{row}'].border = thin_border

    # 空行
    for col_idx in range(3, 11):
        cell = ws.cell(row=row, column=col_idx)
        cell.border = thin_border

    # 企画費小計
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = "企画費小計(A)"
    ws[f'H{row}'].font = font_small
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thin_border

    ws[f'J{row}'] = "0"
    ws[f'J{row}'].font = font_normal
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thin_border

    # 制作費セクション
    row += 1
    ws.merge_cells(f'A{row}:B{row}')
    ws[f'A{row}'] = "制作費"
    ws[f'A{row}'].font = font_header
    ws[f'A{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'A{row}'].fill = gray_fill
    ws[f'A{row}'].border = thin_border

    # 制作費の明細
    for item in items:
        row += 1
        # 内容
        ws.merge_cells(f'B{row}:E{row}')
        ws[f'B{row}'] = item["name"]
        ws[f'B{row}'].font = font_normal
        ws[f'B{row}'].border = thin_border

        # 数量
        ws[f'F{row}'] = item["qty"]
        ws[f'F{row}'].font = font_normal
        ws[f'F{row}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'F{row}'].border = thin_border

        # 単位
        ws[f'G{row}'] = "式"
        ws[f'G{row}'].font = font_normal
        ws[f'G{row}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'G{row}'].border = thin_border

        # 単価
        ws[f'H{row}'] = f"{item['unit_price']:,}"
        ws[f'H{row}'].font = font_normal
        ws[f'H{row}'].alignment = Alignment(horizontal='right', vertical='center')
        ws[f'H{row}'].border = thin_border

        # 金額
        ws[f'I{row}'] = f"{item['line_total']:,}"
        ws[f'I{row}'].font = font_normal
        ws[f'I{row}'].alignment = Alignment(horizontal='right', vertical='center')
        ws[f'I{row}'].border = thin_border

        # A列を空白に
        ws[f'A{row}'].border = thin_border

    # 制作費小計
    row += 1
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = "制作費小計(B)"
    ws[f'H{row}'].font = font_small
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thin_border

    ws[f'J{row}'] = f"{totals['subtotal']:,}"
    ws[f'J{row}'].font = font_normal
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thin_border

    # 企画費・制作費計
    row += 1
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = "企画費・制作費計(A)+(B)"
    ws[f'H{row}'].font = font_small
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thin_border

    ws[f'J{row}'] = f"{totals['subtotal']:,}"
    ws[f'J{row}'].font = font_normal
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thin_border

    # 合計
    row += 1
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = "合　計"
    ws[f'H{row}'].font = font_header
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thick_border
    ws[f'H{row}'].fill = gray_fill

    ws[f'J{row}'] = f"{totals['subtotal']:,}"
    ws[f'J{row}'].font = font_header
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thick_border

    # 消費税
    row += 1
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = f"{header_info['tax_rate']:.0f}%"
    ws[f'H{row}'].font = font_normal
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thin_border

    ws[f'J{row}'] = f"{totals['tax_amount']:,}"
    ws[f'J{row}'].font = font_normal
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thin_border

    # 総合計
    row += 1
    ws.merge_cells(f'H{row}:I{row}')
    ws[f'H{row}'] = "総合計"
    ws[f'H{row}'].font = font_header
    ws[f'H{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws[f'H{row}'].border = thick_border
    ws[f'H{row}'].fill = gray_fill

    ws[f'J{row}'] = f"{totals['total_amount']:,}"
    ws[f'J{row}'].font = font_header
    ws[f'J{row}'].alignment = Alignment(horizontal='right', vertical='center')
    ws[f'J{row}'].border = thick_border

    # 備考欄
    if header_info.get("notes") or True:  # 常に備考欄を表示
        row += 2
        ws.merge_cells(f'A{row}:G{row+6}')
        ws[f'A{row}'] = f"＜備考＞\n{header_info.get('notes', '')}"
        ws[f'A{row}'].font = font_small
        ws[f'A{row}'].alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        ws[f'A{row}'].border = thin_border

    # 列幅調整
    column_widths = [12, 25, 8, 6, 12, 12, 6, 12, 12, 12]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    # 行の高さ調整
    for row_num in range(1, row + 1):
        ws.row_dimensions[row_num].height = 18

    # BytesIOに保存
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def build_google_sheets_csv(items, header_info, totals, filename):
    """Google Sheetsインポート用CSVを生成"""
    from io import StringIO
    output = StringIO()
    writer = csv.writer(output)

    # タイトル行
    writer.writerow(['', '', '', '御見積書'])
    writer.writerow([])

    # 基本情報
    writer.writerow(['品名', header_info.get('project_name', '動画制作')])
    writer.writerow(['金額', f"{totals['total_amount']:,} 円（税込み）"])
    writer.writerow(['支払条件', '納品現金渡り'])
    writer.writerow([])

    # ヘッダー
    writer.writerow(['項目', '内容', '数量', '単位', '単価', '金額'])

    # 企画費
    writer.writerow(['企画費', '', '', '', '', '0'])

    # 制作費
    writer.writerow(['制作費'])
    for item in items:
        writer.writerow(['', item['name'], item['qty'], '式', f"{item['unit_price']:,}", f"{item['line_total']:,}"])

    # 合計
    writer.writerow(['', '', '', '', '制作費小計', f"{totals['subtotal']:,}"])
    writer.writerow(['', '', '', '', '合計', f"{totals['subtotal']:,}"])
    writer.writerow(['', '', '', '', f"{header_info['tax_rate']:.0f}%", f"{totals['tax_amount']:,}"])
    writer.writerow(['', '', '', '', '総合計', f"{totals['total_amount']:,}"])

    # 備考
    if header_info.get('notes'):
        writer.writerow([])
        writer.writerow(['備考', header_info['notes']])

    output.seek(0)
    return output.getvalue().encode('utf-8')

# メイン画面
def main():
    # サイドバー
    with st.sidebar:
        st.markdown("# 📊 見積書ジェネレーター")
        st.markdown("---")

        # 基本情報入力
        st.subheader("基本情報")
        client_name = st.text_input("クライアント名*", placeholder="株式会社◯◯◯")
        contact_person = st.text_input("担当者名", placeholder="山田太郎")
        project_name = st.text_input("品名", value="動画ストリーミング動画制作・POP", placeholder="プロジェクト名")

        quote_number = st.text_input("見積番号", value=generate_quote_number())

        col1, col2 = st.columns(2)
        with col1:
            issue_date = st.date_input("発行日", value=datetime.now().date())
        with col2:
            valid_until = st.date_input("有効期限", value=datetime.now().date() + timedelta(days=30))

        tax_rate = st.number_input("税率(%)", min_value=0.0, max_value=100.0, value=10.0, step=0.1)
        discount = st.number_input("値引き(税抜)", min_value=0, value=0, step=1000)

        notes = st.text_area("備考", placeholder="その他特記事項があればご記入ください")

    # メインエリア - タブ
    items = collect_selected_items()
    totals = calc_totals(items, discount, tax_rate)

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "新規制作", "改訂", "自由記入", "オプション", "確認＆エクスポート"
    ])

    with tab1:
        render_price_table("新規制作")

    with tab2:
        render_price_table("改訂")

    with tab3:
        render_custom_items()

    with tab4:
        render_options()

    with tab5:
        render_summary(items, totals, {
            "client_name": client_name,
            "contact_person": contact_person,
            "project_name": project_name,
            "quote_number": quote_number,
            "issue_date": issue_date,
            "valid_until": valid_until,
            "tax_rate": tax_rate,
            "notes": notes
        })

def render_price_table(table_name):
    """料金表のタブを描画"""
    st.subheader(f"{table_name}料金表")

    # カテゴリでグループ化
    categories = {}
    for i, item in enumerate(PRICE_TABLE[table_name]):
        category = item["category"]
        if category not in categories:
            categories[category] = []
        categories[category].append((i, item))

    for category, items in categories.items():
        with st.expander(f"📁 {category}", expanded=True):
            for i, item in items:
                key = f"{table_name}_{i}"
                col1, col2, col3, col4, col5 = st.columns([0.1, 0.4, 0.15, 0.15, 0.2])

                with col1:
                    selected = st.checkbox("選択", key=f"{key}_selected", label_visibility="hidden")

                with col2:
                    st.write(item["name"])

                with col3:
                    st.write(format_currency(item["base_price"]))

                with col4:
                    qty = st.number_input("数量", min_value=1, value=1, key=f"{key}_qty", disabled=not selected)

                with col5:
                    total = item["base_price"] * qty if selected else 0
                    st.write(format_currency(total))

def render_options():
    """オプションタブを描画"""
    st.subheader("オプション")

    for i, option in enumerate(OPTIONS):
        key = f"option_{i}"

        with st.expander(f"⚙️ {option['name']}", expanded=True):
            col1, col2, col3, col4 = st.columns([0.1, 0.4, 0.25, 0.25])

            with col1:
                selected = st.checkbox("選択", key=f"{key}_selected", label_visibility="hidden")

            with col2:
                if len(option["tiers"]) > 1:
                    tier_labels = [tier["label"] for tier in option["tiers"]]
                    tier_idx = st.selectbox("価格帯", range(len(tier_labels)),
                                          format_func=lambda x: tier_labels[x],
                                          key=f"{key}_tier", disabled=not selected)
                else:
                    tier_idx = 0
                    st.write("数量指定")

            with col3:
                tier = option["tiers"][tier_idx]
                if tier["label"] == "数量指定":
                    qty = st.number_input("数量", min_value=1, value=1, key=f"{key}_qty", disabled=not selected)
                    price = tier["price"] * qty
                    st.write(f"{format_currency(tier['price'])} × {qty}")
                else:
                    price = tier["price"]
                    st.write(format_currency(price))

            with col4:
                if selected:
                    st.write(format_currency(price))

def render_custom_items():
    """自由記入タブを描画"""
    st.subheader("自由記入明細")

    # 新規行追加
    if st.button("➕ 行を追加"):
        st.session_state.custom_items.append({
            "name": "",
            "unit_price": 0,
            "qty": 1,
            "note": ""
        })
        st.rerun()

    # 既存行の表示・編集
    if st.session_state.custom_items:
        for i, item in enumerate(st.session_state.custom_items):
            with st.expander(f"明細 {i+1}: {item.get('name', '未入力')}", expanded=True):
                col1, col2, col3, col4, col5 = st.columns([0.3, 0.2, 0.15, 0.25, 0.1])

                with col1:
                    name = st.text_input("品目名", value=item.get("name", ""), key=f"custom_name_{i}")

                with col2:
                    unit_price = st.number_input("単価", min_value=0, value=item.get("unit_price", 0), key=f"custom_price_{i}")

                with col3:
                    qty = st.number_input("数量", min_value=1, value=item.get("qty", 1), key=f"custom_qty_{i}")

                with col4:
                    note = st.text_input("メモ", value=item.get("note", ""), key=f"custom_note_{i}")

                with col5:
                    if st.button("🗑️", key=f"delete_{i}"):
                        st.session_state.custom_items.pop(i)
                        st.rerun()

                # 更新
                st.session_state.custom_items[i] = {
                    "name": name,
                    "unit_price": unit_price,
                    "qty": qty,
                    "note": note
                }

                if name and unit_price > 0:
                    total = unit_price * qty
                    st.write(f"小計: {format_currency(int(total))}")

def render_summary(items, totals, header_info):
    """確認・エクスポートタブを描画"""
    st.subheader("見積内容確認")

    # バリデーション
    errors = []
    if not header_info["client_name"]:
        errors.append("クライアント名は必須です")

    if errors:
        for error in errors:
            st.error(error)
        return

    # 明細表示
    if items:
        df = pd.DataFrame([{
            "品目": item["name"],
            "区分": item["category"],
            "単価": format_currency(item["unit_price"]),
            "数量": item["qty"],
            "金額": format_currency(item["line_total"]),
            "備考": item["note"]
        } for item in items])

        st.dataframe(df, use_container_width=True)

        # 合計表示
        st.markdown("### 💰 合計")
        col1, col2 = st.columns([1, 1])

        with col2:
            st.write(f"**小計（税抜）:** {format_currency(totals['subtotal'])}")
            if totals['discount'] > 0:
                st.write(f"**値引き:** -{format_currency(totals['discount'])}")
                st.write(f"**課税対象額:** {format_currency(totals['taxable_amount'])}")
            st.write(f"**消費税({header_info['tax_rate']}%):** {format_currency(totals['tax_amount'])}")
            st.write(f"**🎯 合計（税込）:** {format_currency(totals['total_amount'])}")

        # ファイル生成
        col1, col2 = st.columns(2)

        with col1:
            if st.button("📊 Excel見積書を作成", type="primary"):
                date_str = header_info["issue_date"].strftime("%Y%m%d")
                client_clean = re.sub(r'[^\w\-_\.]', '', header_info["client_name"])
                filename = f"見積書_{date_str}_{client_clean}_{header_info['quote_number']}.xlsx"

                excel_data = build_excel(items, header_info, totals, filename)

                st.download_button(
                    label="💾 Excelファイルをダウンロード",
                    data=excel_data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

                # 見積番号カウンターを増加
                date_key = header_info["issue_date"].strftime("%Y%m%d")
                if date_key in st.session_state.quote_counter:
                    st.session_state.quote_counter[date_key] += 1

                st.success("Excel見積書を作成しました！")

        with col2:
            if st.button("📋 Google Sheets用CSVを作成"):
                date_str = header_info["issue_date"].strftime("%Y%m%d")
                client_clean = re.sub(r'[^\w\-_\.]', '', header_info["client_name"])
                csv_filename = f"見積書_{date_str}_{client_clean}_{header_info['quote_number']}.csv"

                csv_data = build_google_sheets_csv(items, header_info, totals, csv_filename)

                st.download_button(
                    label="💾 CSVファイルをダウンロード",
                    data=csv_data,
                    file_name=csv_filename,
                    mime="text/csv"
                )

                st.info("CSVファイルをGoogle Sheetsにインポートして使用してください。")

    else:
        st.info("明細が選択されていません。各タブから項目を選択してください。")

        # 使用方法の表示
        st.markdown("### 📋 使用方法")
        st.markdown("""
        1. **サイドバー** でクライアント情報を入力
        2. **新規制作・改訂タブ** で料金表から項目を選択
        3. **オプションタブ** で追加サービスを選択
        4. **自由記入タブ** で独自の明細を追加
        5. **確認＆エクスポートタブ** でExcel見積書を作成

        **必要なライブラリ:**
        ```bash
        pip install streamlit openpyxl
        ```

        **実行方法:**
        ```bash
        streamlit run app.py
        ```
        """)

if __name__ == "__main__":
    main()