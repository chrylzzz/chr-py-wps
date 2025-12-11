"""
date 2025/12/11
@author chryl

word 转 excel
    word中的每一行,都在excel中生成一行

示例
1 级标题	2 级标题	3 级标题	...	9 级标题	正文
项目概述			...		            本项目用于实现 xxx 功能
项目概述	功能模块	...		            模块分为 A/B/C 三个部分
项目概述	功能模块	模块 A	...		    模块 A 负责数据采集
"""
# 导入处理docx文档的库
from docx import Document
# 导入处理Excel的库
import pandas as pd
# 导入文件路径相关的异常处理模块
import os


def docx_to_excel(
        docx_path: str,
        excel_path: str = "docx标题正文提取.xlsx",
        max_title_level: int = 9
):
    """
    将docx文档中的1-9级标题和对应正文提取并写入Excel
    :param docx_path: 输入的docx文件路径
    :param excel_path: 输出的excel文件路径
    :param max_title_level: 最大标题层级（默认9）
    :return: None
    """
    # ========== 第一步：校验输入文件是否存在 ==========
    if not os.path.exists(docx_path):
        print(f"错误：找不到文件【{docx_path}】，请检查文件路径是否正确！")
        return  # 路径错误直接终止函数
    if not docx_path.endswith(".docx"):
        print("错误：输入文件必须是.docx格式！")
        return

    try:
        # ========== 第二步：初始化docx文档对象 ==========
        doc = Document(docx_path)

        # 定义Excel表头：1-9级标题 + 正文列
        excel_headers = [f"{i}级标题" for i in range(1, max_title_level + 1)] + ["正文"]
        # 存储最终要写入Excel的数据列表
        result_data = []
        # 初始化当前各级标题的存储字典，默认值为空字符串
        current_headings = {level: "" for level in range(1, max_title_level + 1)}

        # ========== 第三步：遍历docx文档的所有段落 ==========
        for para in doc.paragraphs:
            # 去除段落文本首尾的空格和换行符
            # para_text = para.text.strip()
            # 核心改动：将段落内的换行符替换为空格，合并断行内容
            para_text = para.text.strip().replace("\n", " ").replace("\r", " ")
            # 跳过空段落，避免无效数据
            if not para_text:
                continue

            # 获取当前段落的样式名称（例如 Heading 1、Normal 等）
            para_style = para.style.name
            # 标记当前段落是否为标题（1-9级）
            is_heading = False

            # ========== 第四步：识别标题段落并更新层级 ==========
            if para_style.startswith("Heading "):
                try:
                    # 提取标题层级（例如从 Heading 3 中提取 3）
                    heading_level = int(para_style.split(" ")[1])
                    # 仅处理1-9级标题
                    if 1 <= heading_level <= max_title_level:
                        # 更新当前层级的标题内容
                        current_headings[heading_level] = para_text
                        # 清空当前层级以下的所有标题（避免低级标题残留）
                        for sub_level in range(heading_level + 1, max_title_level + 1):
                            current_headings[sub_level] = ""
                        is_heading = True
                except ValueError:
                    # 防止样式名称格式异常导致的报错
                    pass

            # ========== 第五步：识别正文段落并收集数据 ==========
            if not is_heading:
                # 按1-9级的顺序提取当前标题内容
                row = [current_headings[level] for level in range(1, max_title_level + 1)]
                # 追加当前正文内容到行尾
                row.append(para_text)
                # 将该行数据加入结果列表
                result_data.append(row)

        # ========== 第六步：将数据写入Excel文件 ==========
        # 创建DataFrame对象，数据+表头对应
        df = pd.DataFrame(result_data, columns=excel_headers)
        # 写入Excel，index=False 表示不生成行索引
        df.to_excel(excel_path, index=False, engine="openpyxl")
        print(f"✅ 转换成功！Excel文件已保存至：{os.path.abspath(excel_path)}")
        print(f"✅ 共处理：{len(result_data)} 条数据")

    except Exception as e:
        # 捕获其他意外错误（如文件损坏、权限不足等）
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
        excel_path=OUTPUT_EXCEL,
        max_title_level=7
    )
