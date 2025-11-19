# -*- coding: utf-8 -*-
"""
Word LaTeX公式渲染器 - CLI工具
自动将Word文档中的 $...$ LaTeX公式转换为Word公式对象
支持自动渲染为专业格式

核心原理：
1. 保留 $LaTeX$ 格式不变
2. 用Word COM API模拟Alt+=操作，将LaTeX标记为公式对象
3. 调用BuildUp()方法渲染为专业的二维格式

优势：利用Word原生LaTeX支持，无需维护命令映射表
"""

import re
import os
import sys
import subprocess
import argparse
import time

def print_banner():
    """显示炫酷的启动横幅"""
    banner = r"""
╔════════════════════════════════════════════════════════════════════╗
║                                                                    ║
║   ██╗    ██╗ ██████╗ ██████╗ ██████╗     ██╗      █████╗ ████████╗║
║   ██║    ██║██╔═══██╗██╔══██╗██╔══██╗    ██║     ██╔══██╗╚══██╔══╝║
║   ██║ █╗ ██║██║   ██║██████╔╝██║  ██║    ██║     ███████║   ██║   ║
║   ██║███╗██║██║   ██║██╔══██╗██║  ██║    ██║     ██╔══██║   ██║   ║
║   ╚███╔███╔╝╚██████╔╝██║  ██║██████╔╝    ███████╗██║  ██║   ██║   ║
║    ╚══╝╚══╝  ╚═════╝ ╚═╝  ╚═╝╚═════╝     ╚══════╝╚═╝  ╚═╝   ╚═╝   ║
║                                                                    ║
║              ███████╗ ██████╗ ██████╗ ███╗   ███╗██╗   ██╗██╗      ║
║              ██╔════╝██╔═══██╗██╔══██╗████╗ ████║██║   ██║██║      ║
║              █████╗  ██║   ██║██████╔╝██╔████╔██║██║   ██║██║      ║
║              ██╔══╝  ██║   ██║██╔══██╗██║╚██╔╝██║██║   ██║██║      ║
║              ██║     ╚██████╔╝██║  ██║██║ ╚═╝ ██║╚██████╔╝███████╗ ║
║              ╚═╝      ╚═════╝ ╚═╝  ╚═╝╚═╝     ╚═╝ ╚═════╝ ╚══════╝ ║
║                                                                    ║
║              ██████╗ ███████╗███╗   ██╗██████╗ ███████╗██████╗     ║
║              ██╔══██╗██╔════╝████╗  ██║██╔══██╗██╔════╝██╔══██╗    ║
║              ██████╔╝█████╗  ██╔██╗ ██║██║  ██║█████╗  ██████╔╝    ║
║              ██╔══██╗██╔══╝  ██║╚██╗██║██║  ██║██╔══╝  ██╔══██╗    ║
║              ██║  ██║███████╗██║ ╚████║██████╔╝███████╗██║  ██║    ║
║              ╚═╝  ╚═╝╚══════╝╚═╝  ╚═══╝╚═════╝ ╚══════╝╚═╝  ╚═╝    ║
║                                                                    ║
╚════════════════════════════════════════════════════════════════════╝

    🚀 LaTeX → Word 公式转换器 & 自动渲染工具
    📦 Version 3.0.0 - Word Native API
    ⚡ 一键转换 | 自动渲染 | 专业格式
    
    💡 功能：将 $...$ LaTeX 公式转换为 Word 原生公式对象
    🎨 特色：利用Word原生LaTeX支持，100%命令兼容
    
"""
    print(banner)

def check_dependencies(auto_install=False):
    """检查并安装必要的依赖"""
    print("🔍 检查依赖...")
    
    try:
        import docx
        from docx import Document
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        print("   ✅ python-docx")
        return True
    except ImportError:
        print("   ❌ python-docx - 未安装")
        
        if auto_install or not sys.stdin.isatty():
            print("\n📦 正在自动安装依赖...")
            try:
                subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'python-docx'])
                print("✅ 依赖安装完成！")
                return True
            except subprocess.CalledProcessError as e:
                print(f"❌ 依赖安装失败: {e}")
                return False
        else:
            try:
                choice = input("\n是否自动安装 python-docx？(y/n): ").strip().lower()
                if choice == 'y':
                    print("\n📦 正在安装依赖...")
                    try:
                        subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'python-docx'])
                        print("✅ 依赖安装完成！")
                        return True
                    except subprocess.CalledProcessError as e:
                        print(f"❌ 依赖安装失败: {e}")
                        return False
                else:
                    print("❌ 请先安装依赖后重新运行程序")
                    return False
            except EOFError:
                print("\n⚠️  非交互式环境，跳过依赖安装")
                return False

def check_dollar_signs(file_path):
    """检查$符号是否成对出现"""
    try:
        from docx import Document
        
        doc = Document(file_path)
        total_dollar_count = 0

        for para in doc.paragraphs:
            text = para.text
            dollar_count = text.count('$')
            total_dollar_count += dollar_count

        if total_dollar_count % 2 != 0:
            print(f"\n❌ 错误：文档中的$符号数量为奇数 ({total_dollar_count})，无法正确匹配公式对！")
            print("请检查文档中的公式格式，确保每个公式都被一对$符号包围。")
            return False

        print(f"✅ $符号检查通过 (共 {total_dollar_count} 个，{total_dollar_count//2} 对公式)")
        return True

    except Exception as e:
        print(f"❌ 检查$符号时出错: {e}")
        return False

def get_save_mode(input_path):
    """获取保存模式"""
    print(f"\n💾 请选择保存模式:")
    print(f"   0 - 覆盖原文件 (⚠️ 会替换 {input_path})")
    print(f"   1 - 保存到当前目录 ({os.getcwd()})")
    print(f"   2 - 指定保存路径")

    while True:
        choice = input("\n请选择 (0/1/2): ").strip()

        if choice == '0':
            return input_path

        elif choice == '1':
            base_name = os.path.basename(input_path)
            name, ext = os.path.splitext(base_name)
            output_path = os.path.join(os.getcwd(), f"{name}_processed{ext}")
            return output_path

        elif choice == '2':
            output_path = input("请输入完整的保存路径: ").strip().strip('"')
            if not output_path:
                print("❌ 保存路径不能为空")
                continue

            if not output_path.lower().endswith('.docx'):
                output_path += '.docx'

            return output_path

        else:
            print("❌ 无效选择，请输入 0、1 或 2")

def check_and_close_word_document(file_path):
    """检查Word文档是否被打开，如果打开则询问是否关闭"""
    try:
        import win32com.client
        
        abs_path = os.path.abspath(file_path)
        
        try:
            word = win32com.client.GetActiveObject("Word.Application")
            
            for doc in word.Documents:
                if os.path.abspath(doc.FullName).lower() == abs_path.lower():
                    print(f"\n⚠️  检测到文档已在Word中打开")
                    
                    choice = input("\n是否保存并关闭文档以继续处理？(y/n): ").strip().lower()
                    
                    if choice == 'y':
                        try:
                            if doc.Saved == False:
                                print("💾 正在保存文档...")
                                doc.Save()
                                print("✅ 文档已保存")
                            
                            print("🔒 正在关闭文档...")
                            doc.Close()
                            print("✅ 文档已关闭")
                            time.sleep(1)
                            return True
                        except Exception as e:
                            print(f"❌ 关闭文档失败: {e}")
                            return False
                    else:
                        print("❌ 用户取消操作")
                        return False
        except:
            pass
        
        return True
        
    except ImportError:
        return True
    except Exception as e:
        return True

def auto_render_formulas(file_path):
    """
    自动打开Word并将公式渲染为专业格式
    
    新流程（基于Word原生API）：
    1. 打开Word文档
    2. 查找所有 $...$ LaTeX公式
    3. 调用 OMaths.Add() 将其转换为公式对象（等价于 Alt+=）
    4. 调用 BuildUp() 渲染为专业格式
    """
    
    print("\n" + "="*70)
    print("🎨 自动转换并渲染公式")
    print("="*70)
    
    try:
        import win32com.client
    except ImportError:
        print("⚠️  缺少 pywin32 依赖")
        try:
            choice = input("是否自动安装 pywin32？(y/n): ").strip().lower()
            if choice == 'y':
                print("\n📦 正在安装 pywin32...")
                subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'pywin32'])
                print("✅ pywin32 安装完成")
                import win32com.client
            else:
                print("⏭️  跳过自动渲染")
                return False
        except:
            print("❌ 安装失败，跳过自动渲染")
            return False
    
    if not os.path.exists(file_path):
        print(f"❌ 错误：文件不存在: {file_path}")
        return False
    
    abs_path = os.path.abspath(file_path)
    print(f"\n📂 文档路径: {abs_path}")
    
    word = None
    doc = None
    
    try:
        print("\n⏳ 正在启动Word...")
        import win32com.client
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = True
        
        # 强制切换为 LaTeX 模式
        try:
            print("⚙️  正在切换公式输入模式为 LaTeX...")
            word.CommandBars.ExecuteMso("EquationModeLaTeX")
        except Exception as e:
            print(f"⚠️  无法切换 LaTeX 模式 (可能已是该模式或版本不支持): {e}")

        print("⏳ 正在打开文档...")
        doc = word.Documents.Open(abs_path)
        
        print("✅ 文档已打开")
        print("\n🔍 第一步：查找并转换 $LaTeX$ 为公式对象...")
        
        # 移除固定延时，改为智能等待
        # time.sleep(2) 
        
        converted_count = 0
        failed_count = 0
        
        find = doc.Content.Find
        find.ClearFormatting()
        find.Text = r"$*$"
        find.MatchWildcards = True
        
        while find.Execute():
            try:
                found_range = find.Parent
                if found_range.OMaths.Count == 0:
                    found_range.OMaths.Add(found_range)
                    converted_count += 1
                else:
                    # 如果已经是公式，跳过，避免死循环
                    break
                
                if converted_count % 10 == 0:
                    print(f"   ⏳ 已转换 {converted_count} 个公式...")
                
            except Exception as e:
                failed_count += 1
                if failed_count <= 3:
                    print(f"   ⚠️  转换失败: {e}")
                continue
        
        print(f"\n✅ 第一步完成：{converted_count} 个LaTeX公式已转换为公式对象")
        
        if failed_count > 0:
            print(f"⚠️  {failed_count} 个公式转换失败")
        
        print("\n🔍 第二步：渲染公式为专业格式...")
        
        # 等待 Word 更新对象模型
        # time.sleep(1)
        
        formula_count = doc.OMaths.Count
        print(f"📊 检测到 {formula_count} 个公式对象")
        
        if formula_count == 0:
            print("⚠️  警告：文档中没有检测到公式对象")
            # 即使没有公式，也保存并关闭，避免卡死
            doc.Save()
            return False
        else:
            rendered_count = 0
            render_failed = 0
            
            for i in range(1, formula_count + 1):
                try:
                    # 使用 BuildUp 渲染
                    doc.OMaths.Item(i).BuildUp()
                    rendered_count += 1
                    
                    if rendered_count % 10 == 0:
                        print(f"   ⏳ 已渲染 {rendered_count}/{formula_count} 个公式...")
                    
                except Exception as e:
                    render_failed += 1
                    if render_failed <= 3:
                        print(f"   ⚠️  公式 {i} 渲染失败: {e}")
            
            print(f"\n✅ 第二步完成！")
            print(f"📊 最终统计：")
            print(f"   • LaTeX→公式对象: {converted_count} 个")
            print(f"   • 渲染为专业格式: {rendered_count} 个")
            if failed_count > 0:
                print(f"   • 转换失败: {failed_count} 个")
            if render_failed > 0:
                print(f"   • 渲染失败: {render_failed} 个")
            
            print("\n💾 正在保存文档...")
            doc.Save()
            print("✅ 文档已保存")
        
        print("\n" + "="*70)
        print("✅ 自动转换与渲染完成")
        print("="*70)
        print("\n💡 Word将保持打开状态，您可以查看结果")
        
        return True
        
    except Exception as e:
        print(f"\n❌ 处理错误: {e}")
        import traceback
        traceback.print_exc()
        # 尝试安全关闭
        try:
            if 'doc' in locals() and doc:
                doc.Close(SaveChanges=False)
            if 'word' in locals() and word:
                word.Quit()
        except:
            pass
        return False

def process_document(input_path, output_path):
    """
    处理Word文档 - 使用Word原生LaTeX转换功能
    """
    try:
        from docx import Document
        
        print(f"\n{'='*70}")
        print(f"🔄 开始处理文档")
        print(f"{'='*70}")
        print(f"📂 输入: {input_path}")
        print(f"📄 输出: {output_path}")

        doc = Document(input_path)
        formula_count = 0

        print(f"\n🔍 扫描文档中的LaTeX公式...")

        for para in doc.paragraphs:
            text = para.text
            matches = list(re.finditer(r'\$(.*?)\$', text))
            if matches:
                formula_count += len(matches)

        print(f"📊 检测到 {formula_count} 个LaTeX公式（保持 $...$ 格式）")

        print(f"\n💾 保存文档...")
        doc.save(output_path)

        print(f"\n{'='*70}")
        print(f"✅ 文档准备完成！")
        print(f"{'='*70}")
        print(f"📊 统计:")
        print(f"   • 检测到: {formula_count} 个公式")
        print(f"📄 输出文件: {output_path}")
        print(f"\n💡 接下来将使用Word自动转换功能（模拟Alt+=）")
        print(f"{'='*70}")

        return True

    except Exception as e:
        print(f"\n❌ 处理失败: {e}")
        import traceback
        traceback.print_exc()
        return False

def main():
    """主函数"""
    os.environ['PYTHONIOENCODING'] = 'utf-8'

    if sys.platform == 'win32':
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            kernel32.SetConsoleOutputCP(65001)
            kernel32.SetConsoleCP(65001)
        except:
            pass
    
    print_banner()
    
    parser = argparse.ArgumentParser(
        description='Word LaTeX公式渲染器 - 将Word文档中的 $...$ LaTeX公式转换为Word公式对象',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  python main.py                           # 交互模式
  python main.py document.docx             # 处理指定文档
  python main.py document.docx -o output.docx  # 指定输出文件
  python main.py document.docx --overwrite     # 覆盖原文件
        """
    )

    parser.add_argument('input_file', nargs='?', help='输入的Word文档路径 (.docx)')
    parser.add_argument('-o', '--output', help='输出文件路径')
    parser.add_argument('--overwrite', action='store_true', help='覆盖原文件')
    parser.add_argument('--auto-install', action='store_true', help='自动安装缺失的依赖包')

    args = parser.parse_args()

    print("\n" + "="*70)
    if not check_dependencies(args.auto_install):
        return
    print("="*70)

    if args.input_file:
        file_path = args.input_file

        if not os.path.exists(file_path):
            print(f"❌ 文件不存在: {file_path}")
            return

        if not file_path.lower().endswith('.docx'):
            print("❌ 只支持 .docx 格式的Word文档")
            return

        if args.overwrite:
            output_path = file_path
        elif args.output:
            output_path = args.output
            if not output_path.lower().endswith('.docx'):
                output_path += '.docx'
        else:
            base_name = os.path.basename(file_path)
            name, ext = os.path.splitext(base_name)
            output_path = os.path.join(os.getcwd(), f"{name}_processed{ext}")

    else:
        while True:
            file_path = input("\n📂 请输入Word文档路径: ").strip().strip('"')
            if not file_path:
                print("❌ 文件路径不能为空")
                continue

            if not os.path.exists(file_path):
                print(f"❌ 文件不存在: {file_path}")
                continue

            if not file_path.lower().endswith('.docx'):
                print("❌ 只支持 .docx 格式的Word文档")
                continue

            break

        output_path = get_save_mode(file_path)

    if not check_dollar_signs(file_path):
        return

    print("\n" + "="*70)
    print("🔍 检查文档状态...")
    print("="*70)
    if not check_and_close_word_document(file_path):
        print("❌ 无法继续：文档仍在使用中")
        return

    if not args.input_file:
        print(f"\n🔄 准备执行:")
        print(f"   输入文件: {file_path}")
        print(f"   输出文件: {output_path}")

        if output_path == file_path:
            confirm = input("\n⚠️  将覆盖原文件，确定继续？(y/n): ").strip().lower()
            if confirm != 'y':
                print("❌ 操作已取消")
                return

    success = process_document(file_path, output_path)

    if success:
        print(f"\n🎉 文档准备完成！")
        
        print("\n" + "="*70)
        print("🎨 自动转换与渲染")
        print("="*70)
        print("现在将使用Word原生功能自动处理公式：")
        print("   第一步：将 $LaTeX$ 标记为公式对象（模拟Alt+=）")
        print("   第二步：渲染为专业的二维格式")
        
        render_choice = input("\n是否自动转换并渲染公式？(y/n): ").strip().lower()
        
        if render_choice == 'y':
            render_success = auto_render_formulas(output_path)
            
            if render_success:
                print("\n✅ 完整流程已完成！")
            else:
                print("\n⚠️  自动渲染未成功，但文档已生成")
        else:
            print("\n⏭️  跳过自动渲染")
            
            open_choice = input("\n是否现在打开文档？(y/n): ").strip().lower()
            if open_choice == 'y':
                try:
                    os.startfile(output_path)
                    print(f"✅ 已打开文档")
                except:
                    print(f"❌ 无法自动打开，请手动打开: {output_path}")
    else:
        print(f"\n❌ 处理失败！")

    if not args.input_file:
        input("\n按Enter键退出...")

if __name__ == "__main__":
    main()
