# -*- coding: utf-8 -*-
"""
🚀 Word LaTeX Professional Renderer (v5.0 Ultimate Edition)
-----------------------------------------------------------
基于 GeminiHelper 架构经验，采用纯数据驱动的 OXML 注入技术。
完全抛弃 Word COM 依赖，实现“零窗口、高可靠、秒级渲染”。

Lead Architect: Antigravity Architect
"""

import re
import os
import sys
import io
import time
import argparse
import subprocess
from datetime import datetime
from docx import Document
from docx.oxml import parse_xml
from mathml_engine import MathMLEngine

# 1. 环境加固：强制 UTF-8 与控制台优化
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

class LaTeXRendererCLI:
    def __init__(self):
        self.engine = MathMLEngine()
        self.stats = {"success": 0, "fail": 0, "paragraphs": 0, "tables": 0}
        self.pattern = re.compile(r'(\${1,2})(.*?)\1', re.DOTALL)

    def print_header(self):
        header = f"""
======================================================================
  🚀 WORD LATEX RENDERER v5.0 - PRO EDITION
  [Pure OXML Engine | No Word Window Required]
  Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
======================================================================
        """
        print(header, flush=True)

    def process_paragraph(self, para, context="Body"):
        text = para.text
        if not text or '$' not in text:
            return

        matches = list(self.pattern.finditer(text))
        if not matches:
            return

        print(f"\n   [扫描] {context} 段落识别到 {len(matches)} 个公式候选对", flush=True)
        
        orig_text = text
        para.text = "" 
        last_end = 0

        for idx, match in enumerate(matches):
            # 1. 恢复前导文本
            pre = orig_text[last_end:match.start()]
            if pre: para.add_run(pre)

            # 2. 准备 TeX 内容
            delim = match.group(1)
            tex = match.group(2).strip()
            is_block = (len(delim) == 2)

            if not tex:
                para.add_run(match.group(0)) # 还原空 $$
                last_end = match.end()
                continue

            # 3. 执行核心注入
            log_prefix = f"      - [{ 'BLOCK ' if is_block else 'INLINE'}] 公式 {idx+1}: {repr(tex[:25])}..."
            print(log_prefix, end="", flush=True)
            
            try:
                omml_str = self.engine.tex_to_omml(tex, is_block=is_block)
                if omml_str:
                    omml_element = parse_xml(omml_str)
                    para._p.append(omml_element)
                    self.stats["success"] += 1
                    print(" [✅ 注入成功]", flush=True)
                else:
                    para.add_run(match.group(0))
                    print(" [⚠️ 空结果]", flush=True)
            except Exception as e:
                para.add_run(match.group(0))
                self.stats["fail"] += 1
                print(f" [❌ 转换失败: {e}]", flush=True)
            
            last_end = match.end()

        # 4. 恢复后缀文本
        post = orig_text[last_end:]
        if post: para.add_run(post)

    def run(self, input_path, output_path):
        if not os.path.exists(input_path):
            print(f"❌ 错误: 找不到输入文件: {input_path}")
            return False

        start_time = time.time()
        print(f"📂 正在加载文档: {os.path.basename(input_path)}...", flush=True)
        doc = Document(input_path)
        
        # 处理正文
        for para in doc.paragraphs:
            self.process_paragraph(para, "正文")
            self.stats["paragraphs"] += 1

        # 处理表格
        for table in doc.tables:
            self.stats["tables"] += 1
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        self.process_paragraph(para, "表格")

        print(f"\n💾 正在保存结果...", flush=True)
        doc.save(output_path)
        
        duration = time.time() - start_time
        print(f"\n" + "-"*70)
        print(f"✨ 处理完成！")
        print(f"   • 耗时: {duration:.2f} 秒")
        print(f"   • 成功转换: {self.stats['success']} 个公式")
        print(f"   • 失败/跳过: {self.stats['fail']} 个")
        print(f"   • 扫描范围: {self.stats['paragraphs']} 段落, {self.stats['tables']} 表格")
        print(f"📄 输出文件: {os.path.abspath(output_path)}")
        print("-"*70)
        return True

def locate_file(file_path):
    """Windows 全自动定位文件"""
    try:
        subprocess.run(['explorer', '/select,', os.path.normpath(os.path.abspath(file_path))])
    except:
        pass

def main():
    cli = LaTeXRendererCLI()
    cli.print_header()

    parser = argparse.ArgumentParser(description='LaTeX to Word OXML Converter')
    parser.add_argument('input', nargs='?', help='Input Word document path')
    parser.add_argument('-o', '--output', help='Output path')
    args = parser.parse_args()

    input_file = args.input
    # 交互引导模式
    if not input_file:
        input_file = input("\n📂 请输入 Word 文档路径 (直接拖入文件): ").strip().strip('"')
        if not input_file: return

    output_file = args.output
    if not output_file:
        print(f"\n💾 保存选项:")
        print(f"   0 - 覆盖原件")
        print(f"   1 - 保存副本 (_rendered.docx)")
        choice = input("\n请选择 (0/1): ").strip()
        
        input_dir = os.path.dirname(os.path.abspath(input_file))
        base_name = os.path.basename(input_file)
        name, ext = os.path.splitext(base_name)
        
        if choice == '0':
            output_file = input_file
        else:
            output_file = os.path.join(input_dir, f"{name}_rendered{ext}")

    if cli.run(input_file, output_file):
        if not args.input:
            if input("\n是否立即打开文件夹定位该文件？(y/n): ").strip().lower() == 'y':
                locate_file(output_file)
            input("\n按回车键退出程序...")

if __name__ == "__main__":
    main()
