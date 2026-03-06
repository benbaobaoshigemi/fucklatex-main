import os
import lxml.etree as etree
import latex2mathml.converter
import xml.etree.ElementTree as ET

class MathMLEngine:
    """
    MathML 转换引擎 - 吸收 GeminiHelper (GeminiMate) 核心经验
    实现 Word 兼容的公式清洗与对齐补丁
    """
    
    NAMESPACE_MML = "http://www.w3.org/1998/Math/MathML"
    ET.register_namespace('mml', NAMESPACE_MML)
    
    # 尝试定位 MML2OMML.XSL
    XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL"
    if not os.path.exists(XSLT_PATH):
        # 尝试 Office 15
        XSLT_PATH = r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL"

    @staticmethod
    def tex_to_omml(tex: str, is_block: bool = False) -> str:
        """
        全链路：TeX -> MathML -> Cleaned MathML -> OMML
        """
        # 1. 转为清洗后的 MathML
        cleaned_mathml = MathMLEngine.tex_to_word_mathml(tex, is_block)
        
        # 2. XSLT 转为 OMML
        if not os.path.exists(MathMLEngine.XSLT_PATH):
            raise FileNotFoundError(f"MML2OMML.XSL not found at {MathMLEngine.XSLT_PATH}")

        xslt_doc = etree.parse(MathMLEngine.XSLT_PATH)
        transform = etree.XSLT(xslt_doc)
        
        mathml_doc = etree.fromstring(cleaned_mathml.encode('utf-8'))
        omml_doc = transform(mathml_doc)
        
        return etree.tostring(omml_doc, encoding='utf-8').decode('utf-8')

    @staticmethod
    def tex_to_word_mathml(tex: str, is_block: bool = False) -> str:
        """
        核心逻辑：TeX -> MathML -> Cleaned Word MathML
        """
        if not tex or not tex.strip():
            return ""

        if not latex2mathml:
            raise ImportError("Please install latex2mathml: pip install latex2mathml")

        # 1. 初始转换
        try:
            mathml_raw = latex2mathml.converter.convert(tex)
        except Exception as e:
            # 记录详细错误以供调试
            print(f"\n[MathML Converter Error] TeX: {repr(tex)}")
            print(f"Error Detail: {e}")
            raise e
        
        # 2. XML 解析与清洗
        try:
            root = ET.fromstring(mathml_raw)
            return MathMLEngine.clean_mathml(root, is_block)
        except Exception as e:
            print(f"MathML Cleanup Error: {e}")
            return mathml_raw # 退化模式

    @staticmethod
    def clean_mathml(root: ET.Element, is_block: bool) -> str:
        """
        按照 GeminiHelper MISTAKE_BOOK_V2.md 经验进行清洗
        1. 移除 annotation 节点
        2. 注入 block 模式下的 mpadded lspace="0" 补丁
        3. 转换命名空间前缀
        """
        # 移除 annotation 和 annotation-xml
        for ann in list(root.findall(".//{http://www.w3.org/1998/Math/MathML}annotation")):
            parent = root.find(f".//*[{ann.tag}]/..")
            if parent is not None:
                parent.remove(ann)
        
        for ann_xml in list(root.findall(".//{http://www.w3.org/1998/Math/MathML}annotation-xml")):
            parent = root.find(f".//*[{ann_xml.tag}]/..")
            if parent is not None:
                parent.remove(ann_xml)

        # 注入 mpadded 补丁 (The GEMINI EXPERIENCE)
        # Word 在 Display 模式下有时会产生位移，mpadded lspace="0" 可以重置排版原点
        if is_block:
            # 获取根节点下的第一个 mrow
            mrow = root.find("{http://www.w3.org/1998/Math/MathML}mrow")
            if mrow is not None and len(mrow) > 0:
                # 创建补丁节点
                mpadded = ET.Element("{http://www.w3.org/1998/Math/MathML}mpadded", {"lspace": "0"})
                # 将 mrow 的原有内容转移到 mpadded 中
                for child in list(mrow):
                    mrow.remove(child)
                    mpadded.append(child)
                mrow.append(mpadded)
            
            # 设置 display 属性
            root.set("display", "block")
        else:
            root.set("display", "inline")

        # 序列化为字符串，确保前缀为 mml
        # 注意：Word 实际上更喜欢没有前缀但在 math 标签声明命名空间的格式
        # 或者使用 m:oMath 包装。这里返回干净的 mml 字符串。
        xml_str = ET.tostring(root, encoding='utf-8', method='xml').decode('utf-8')
        
        # 添加命名空间统一化处理（去除 ns0 这种自动生成的前缀，替换为 mml）
        xml_str = xml_str.replace('ns0:', 'mml:').replace(':ns0', ':mml')
        if 'xmlns:mml' not in xml_str:
            xml_str = xml_str.replace('<math', '<mml:math xmlns:mml="http://www.w3.org/1998/Math/MathML"')
            xml_str = xml_str.replace('</math>', '</mml:math>')
            
        return xml_str

if __name__ == "__main__":
    # 最小验证脚本
    test_tex = r"E=mc^2"
    try:
        engine = MathMLEngine()
        print("--- Generated MathML (Block Mode) ---")
        mml = engine.tex_to_word_mathml(test_tex, is_block=True)
        print(mml)
        
        print("\n--- Generated OMML (Word Office Math) ---")
        omml = engine.tex_to_omml(test_tex, is_block=True)
        print(omml[:500] + "...")
    except Exception as e:
        print(f"Test Failed: {e}")
