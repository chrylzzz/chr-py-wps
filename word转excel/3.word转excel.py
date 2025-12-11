"""
date 2025/12/11
@author chryl

word 转 excel
    word中的正文,在excel中生成时,参考word的换行进行生成
"""
# 导入处理docx文档的库
from docx import Document
# 导入处理Excel的库
import pandas as pd
# 导入文件路径相关的异常处理模块
import os


def docx_to_excel(docx_path, excel_path):
    """
    将docx文档中的1-9级标题（含编号）和Normal样式正文提取并写入Excel
    核心功能：同一标题下的Normal正文合并为一行，且保留源文档换行格式
    :param docx_path: 输入的docx文件路径
    :param excel_path: 输出的excel文件路径
    :return: None
    """
    # ========== 第一步：校验输入文件是否存在 ==========
    if not os.path.exists(docx_path):
        print(f"错误：找不到文件【{docx_path}】，请检查文件路径是否正确！")
        return
    if not docx_path.endswith(".docx"):
        print("错误：输入文件必须是.docx格式！")
        return

    try:
        # ========== 第二步：初始化变量 ==========
        doc = Document(docx_path)
        excel_headers = [f"{i}级标题" for i in range(1, 10)] + ["正文"]
        result_data = []
        current_headings = {level: "" for level in range(1, 10)}
        # 缓存同一标题层级下的Normal正文片段
        normal_text_buffer = []

        # ========== 第三步：遍历所有段落 ==========
        for para in doc.paragraphs:
            # 核心改动：保留段落内的换行符，仅去除首尾空白
            # 替换 \r\n 为 \n，统一换行符格式
            para_text = para.text.strip().replace("\r\n", "\n")
            if not para_text:
                continue

            para_style = para.style.name
            is_heading = False

            # ========== 第四步：识别标题段落 ==========
            if para_style.startswith("Heading "):
                try:
                    heading_level = int(para_style.split(" ")[1])
                    if 1 <= heading_level <= 9:
                        # 遇到新标题：先把缓存的正文合并写入
                        if normal_text_buffer:
                            # 用 \n 连接多个正文段落，保留换行格式
                            combined_text = "\n".join(normal_text_buffer)
                            row = [current_headings[level] for level in range(1, 10)]
                            row.append(combined_text)
                            result_data.append(row)
                            # 清空缓存
                            normal_text_buffer = []

                        # 更新当前标题层级，清空下级标题
                        current_headings[heading_level] = para_text
                        for sub_level in range(heading_level + 1, 10):
                            current_headings[sub_level] = ""
                        is_heading = True
                except ValueError:
                    pass

            # ========== 第五步：识别Normal正文并缓存 ==========
            if not is_heading and para_style == "Normal":
                normal_text_buffer.append(para_text)

        # ========== 第六步：处理文档末尾的剩余正文 ==========
        if normal_text_buffer:
            combined_text = "\n".join(normal_text_buffer)
            row = [current_headings[level] for level in range(1, 10)]
            row.append(combined_text)
            result_data.append(row)

        # ========== 第七步：写入Excel并提示自动换行设置 ==========
        df = pd.DataFrame(result_data, columns=excel_headers)
        df.to_excel(excel_path, index=False, engine="openpyxl")
        print(f"✅ 转换成功！Excel文件已保存至：\n{os.path.abspath(excel_path)}")
        print(f"📊 共生成 {len(result_data)} 行数据")
        print("💡 提示：在Excel中选中「正文」列 → 右键 → 设置单元格格式 → 对齐 → 勾选「自动换行」，即可显示换行效果")

    except Exception as e:
        print(f"❌ 转换失败！错误信息：{str(e)}")


# ========== 主函数执行入口 ==========
if __name__ == "__main__":

    # 输入Word路径
    INPUT_DOCX = "/Users/chryl/Downloads/waat_xg20251211111.docx"
    # 输出Excel路径
    OUTPUT_EXCEL = "/Users/chryl/Downloads/test.xlsx"
    # 执行转换
    docx_to_excel(
        docx_path=INPUT_DOCX,
        excel_path=OUTPUT_EXCEL
    )
