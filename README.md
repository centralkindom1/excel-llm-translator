# Excel Qwen 翻译插件

这是一个专为 Microsoft Excel 2007 设计的翻译插件，利用通义千问 (Qwen Plus) 大模型实现中英双向翻译。

## 🌟 功能亮点

- **自动识别语种**：无需手动切换，智能识别中英文并互译。
- **批量翻译**：支持右键菜单一键翻译选中的多个单元格。
- **工作表公式**：支持 `=QWEN_TRANSLATE(A1)` 函数，实时自动更新。
- **深度兼容**：专为 Office 2007 优化（VBA 6.0），也向下/向上兼容。
- **安全可靠**：使用 WinHTTP 和 ADODB.Stream 处理 UTF-8，无乱码。

## ⚙️ 配置说明

插件已预设以下配置（位于 `QwenTranslator.bas`）：
- **模型**：Qwen Plus
- **API 接口**：DashScope OpenAI 兼容模式
- **API Key**：已根据您的要求预设

## 🚀 快速安装

1. 下载项目中的 `QwenTranslator.bas` 和 `JsonConverter.bas`。
2. 打开 Excel 2007，按 `Alt + F11` 进入 VBA 编辑器。
3. **右键点击** 您的项目，选择 **导入文件** 并导入上述两个文件。
4. 在菜单栏点击 **工具 -> 引用**，勾选：
   - `Microsoft Scripting Runtime`
   - `Microsoft WinHTTP Services, version 5.1`
5. 保存工作簿。建议另存为 **Excel 加载宏 (.xlam)** 以便在所有文档中使用。

详细安装步骤请参阅：[INSTALL_GUIDE_ZH.md](INSTALL_GUIDE_ZH.md)

## 📖 使用手册

### 1. 右键批量翻译
选中需要翻译的区域 -> 点击鼠标**右键** -> 选择 **Qwen 翻译**。

### 2. 使用翻译公式
在任意单元格输入：`=QWEN_TRANSLATE("Hello world")` 或 `=QWEN_TRANSLATE(A1)`。

## ⚠️ 安全警告

本项目包含您的 API Key。请勿将此代码公开分享或上传到公共仓库，以免造成额度损失。建议在使用前将 API Key 替换为环境变量或加密保存（如需）。

## 📄 许可证

本项目采用 [MIT License](LICENSE)。
