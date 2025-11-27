from docx import Document
from docx.opc.exceptions import OpcError
import os
import sys


def parse_docx_content(docx_path):
    """
    解析 .docx 檔案，提取段落與表格，保持原始順序
    """
    document_content = []

    try:
        doc = Document(docx_path)
    except OpcError as e:
        print(f"錯誤：無法開啟檔案（可能損壞或不是標準 docx）：{e}")
        return document_content
    except Exception as e:
        print(f"開啟檔案時發生未知錯誤：{e}")
        return document_content

    paragraph_iter = iter(doc.paragraphs)
    table_iter = iter(doc.tables)

    for element in doc.element.body:
        if element.tag.endswith('p'):  # 段落
            try:
                para = next(paragraph_iter)
                text = para.text.strip()
                if text:  # 只保留有內容的段落
                    document_content.append({"type": "paragraph", "content": para.text})
            except StopIteration:
                break

        elif element.tag.endswith('tbl'):  # 表格
            try:
                table = next(table_iter)
                table_data = []
                for row in table.rows:
                    row_texts = [cell.text.strip() for cell in row.cells]
                    if any(row_texts):  # 至少有一格有內容才加入
                        table_data.append(row_texts)
                if table_data:
                    document_content.append({"type": "table", "content": table_data})
            except StopIteration:
                break

    return document_content


def save_as_markdown(document_content, md_path="output/parsed_result.md"):
    """
    將解析結果轉為 Markdown 檔案
    """
    os.makedirs(os.path.dirname(md_path), exist_ok=True)

    with open(md_path, "w", encoding="utf-8") as f:
        f.write("# Word 檔案內容轉存（Markdown 格式）\n\n")
        f.write(f"**來源檔案**：{os.path.basename(docx_path)}\n\n")
        f.write("---\n\n")

        table_counter = 0

        for item in document_content:
            if item["type"] == "paragraph":
                text = item["content"]
                # 保留段落內的換行，但避免過多空行
                text = text.replace("\r\n", "\n").replace("\r", "\n")
                lines = text.split("\n")
                for line in lines:
                    line = line.strip()
                    if line:
                        f.write(f"**純文字格式：**\n\n")
                        f.write(line + "\n")
                f.write("\n")  # 段落間空一行

            elif item["type"] == "table":
                table = item["content"]

                f.write(f"**表格格式：**\n\n")

                if not table:
                    f.write("_（空表格）_\n\n")
                    continue

                # 寫 Markdown 表格
                col_count = len(table[0])
                f.write("| " + " | ".join(table[0]) + " |\n")
                f.write("| " + " --- |" * col_count + "\n")
                for row in table[1:]:
                    # 確保每行欄位數一致（補空）
                    while len(row) < col_count:
                        row.append("")
                    row = row[:col_count]  # 截斷多餘欄位
                    f.write("| " + " | ".join(row) + " |\n")
                f.write("\n---\n\n")

    print(f"成功轉換為 Markdown 檔案：")
    print(f"   {os.path.abspath(md_path)}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使用方法：")
        print("   python3 main 檔案名稱.docx")
        print("\n範例：")
        print("   python main 合約書.docx")
        print("\n注意：請將 .docx 檔案放在本程式同目錄下的「docs」資料夾內")
        sys.exit(1)

    filename = sys.argv[1]

    if not filename.lower().endswith('.docx'):
        print("錯誤：請提供 .docx 檔案")
        sys.exit(1)

    docx_path = os.path.join("docs", filename)

    if not os.path.exists(docx_path):
        print(f"找不到檔案：{docx_path}")
        print("請確認檔案已放在「docs」資料夾中")
        sys.exit(1)

    print(f"正在解析：{docx_path}")

    content = parse_docx_content(docx_path)

    if not content:
        print("沒有提取到任何內容，可能檔案是空的或全是圖片")
    else:
        print(f"成功提取 {len(content)} 個內容塊（段落 + 表格）")

    # 輸出 Markdown（檔名自動對應）
    output_name = os.path.splitext(filename)[0] + ".md"
    output_path = os.path.join("output", output_name)

    save_as_markdown(content, output_path)
