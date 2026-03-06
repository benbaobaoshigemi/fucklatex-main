# 🚀 Word LaTeX Professional Renderer (v5.0 Ultimate)

> **Antigravity Architect 终极产品化版本**  
> 彻底告别不稳定的 Word COM 模拟，拥抱工业级的纯数据 OXML 注入。

## 🌟 核心特性 (v5.0)

-   **[极致速度] 纯 OXML 注入**：不再依赖 Word COM 接口，不再需要打开 Word 窗口，不再有模拟按键的延迟。处理速度提升 **10倍+**。
-   **[全域扫描] 全量递归引擎**：支持正文段落、复杂表格、嵌套单元格中的公式全量识别。
-   **[完美对齐] GeminiHelper 补丁**：内置 `mpadded lspace="0"` 对齐逻辑。完美识别 `$$ ... $$` 格式，自动应用行间公式对齐优化。
-   **[高容错] 健壮解析**：针对空公式、异常 TeX 结构、Windows 编码陷阱进行了专项加固。
-   **[原生格式] Word 官方对象**：转换结果为 Word 原生可编辑公式对象，支持任意缩放，导出 PDF 无损。

## 🛠️ 快速开始

### 1. 安装依赖
```powershell
pip install python-docx lxml latex2mathml
```

### 2. 运行渲染器
你可以运行 `latex_render.py` 或 `main.py`（两者已同步）：
```powershell
python latex_render.py
```
或直接双击运行：
```powershell
python main.py
```

## 📂 目录结构清单
-   `latex_render.py` / `main.py`：5.0 核心 CLI 引擎。
-   `mathml_engine.py`：LaTeX 到 OXML 的转换核心（GeminiHelper 补丁所在处）。
-   `SOLUTION_SUMMARY.md`：重构背后的核心原理与对齐补丁技术说明。

---

> [!TIP]
> **使用建议**：运行后根据交互提示选择“保存副本”，它会自动在原文件所在目录生成渲染后的文档，并提供“一键定位”功能。
