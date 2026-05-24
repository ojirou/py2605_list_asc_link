import os
import re
import pymupdf
import pandas as pd
from urllib.parse import unquote

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


# ==========================================
# フォルダ入力
# ==========================================
target_folder = input("PDFフォルダを入力してください: ").strip()

# ダブルクォーテーション除去
target_folder = target_folder.replace('"', "")

if not os.path.exists(target_folder):
    print("フォルダが存在しません。")
    exit()


# ==========================================
# PDF検索
# ==========================================
pdf_files = [
    f for f in os.listdir(target_folder)
    if f.lower().endswith(".pdf")
]

if not pdf_files:
    print("PDFファイルが見つかりません。")
    exit()

print(f"{len(pdf_files)} 件のPDFを検出")


# ==========================================
# タイトル生成
# ==========================================
def make_title(text, asc_name):

    text = text.replace("\n", " ")

    pos = text.lower().find(asc_name.lower())

    if pos >= 0:

        start = max(0, pos - 120)
        end = min(len(text), pos + 120)

        context = text[start:end]

        # 空白整理
        context = re.sub(r"\s+", " ", context)

        # 長すぎる場合短縮
        if len(context) > 100:
            context = context[:100] + "..."

        return context

    return asc_name


# ==========================================
# リンク抽出
# ==========================================
def get_link_address(link):

    uri = ""

    try:

        # --------------------------
        # Web URI
        # --------------------------
        if "uri" in link and link["uri"]:
            uri = str(link["uri"])

        # --------------------------
        # File Link
        # --------------------------
        elif "file" in link and link["file"]:
            uri = str(link["file"])

        # --------------------------
        # Launch Link
        # --------------------------
        elif "launch" in link and link["launch"]:
            uri = str(link["launch"])

        # --------------------------
        # その他
        # --------------------------
        else:

            link_text = str(link)

            m = re.search(
                r'([A-Za-z0-9_\/\\\:\.\-\%\ ]+\.asc)',
                link_text,
                re.IGNORECASE
            )

            if m:
                uri = m.group(1)

        # --------------------------
        # URLデコード
        # --------------------------
        uri = unquote(uri)

        # file:/// 除去
        uri = uri.replace("file:///", "")

        # スラッシュ統一
        uri = uri.replace("\\\\", "\\")

        return uri.strip()

    except:
        return ""


# ==========================================
# PDF処理
# ==========================================
for pdf_file in pdf_files:

    pdf_path = os.path.join(target_folder, pdf_file)

    print(f"\n処理中: {pdf_file}")

    results = []

    try:

        doc = pymupdf.open(pdf_path)

        # ==================================
        # ページループ
        # ==================================
        for page_no in range(len(doc)):

            page = doc[page_no]

            page_text = page.get_text()

            # ==================================
            # PDFリンク取得
            # ==================================
            links = page.get_links()

            for link in links:

                # デバッグ確認したい場合
                # print(link)

                uri = get_link_address(link)

                if not uri:
                    continue

                # asc判定
                if ".asc" not in uri.lower():
                    continue

                asc_name = os.path.basename(uri)

                title = make_title(page_text, asc_name)

                results.append({
                    "Page": page_no + 1,
                    "Title": title,
                    "ASC File": asc_name,
                    "Link": uri
                })

            # ==================================
            # テキスト中URL検索
            # ==================================
            text_urls = re.findall(
                r'https?://[^\s<>"\']+',
                page_text
            )

            for url in text_urls:

                if ".asc" not in url.lower():
                    continue

                asc_name = os.path.basename(url)

                title = make_title(page_text, asc_name)

                results.append({
                    "Page": page_no + 1,
                    "Title": title,
                    "ASC File": asc_name,
                    "Link": url
                })

        # ==================================
        # 重複除去
        # ==================================
        unique = []

        seen = set()

        for r in results:

            key = (
                r["Page"],
                r["Link"]
            )

            if key not in seen:
                seen.add(key)
                unique.append(r)

        # ==================================
        # ascなし
        # ==================================
        if not unique:
            print("ascリンクなし")
            continue

        # ==================================
        # DataFrame
        # ==================================
        df = pd.DataFrame(unique)

        # ==================================
        # Excel保存
        # ==================================
        excel_path = os.path.splitext(pdf_path)[0] + ".xlsx"

        with pd.ExcelWriter(
            excel_path,
            engine="openpyxl"
        ) as writer:

            df.to_excel(
                writer,
                index=False,
                sheet_name="ASC Links"
            )

        # ==================================
        # Excel装飾
        # ==================================
        wb = load_workbook(excel_path)

        ws = wb["ASC Links"]

        # 列幅調整
        for col in ws.columns:

            max_len = 0

            col_letter = get_column_letter(
                col[0].column
            )

            for cell in col:

                if cell.value:

                    max_len = max(
                        max_len,
                        len(str(cell.value))
                    )

            ws.column_dimensions[
                col_letter
            ].width = min(max_len + 2, 100)

        # ==================================
        # ハイパーリンク
        # ==================================
        for row in range(2, ws.max_row + 1):

            cell = ws[f"D{row}"]

            if cell.value:

                cell.hyperlink = cell.value

                cell.font = Font(
                    color="0000FF",
                    underline="single"
                )

        wb.save(excel_path)

        print(f"保存完了: {excel_path}")

    except Exception as e:

        print(f"エラー: {pdf_file}")

        print(e)

print("\n完了")