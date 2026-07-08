# Excel Qwen 翻译插件 (Office 2007 优化版)

这是一个为 Microsoft Excel 2007 深度优化的翻译插件，基于阿里通义千问 (Qwen Plus) 大模型，支持中英双向自动翻译。

## ⚠️ 安全警告

本项目代码中包含您的 **API Key**。
**如果您打算将此项目推送到公共 GitHub 仓库，请务必删除代码中的 API Key 或将其设为私有仓库！** 否则他人可能会消耗您的 API 额度。

## 功能特点

- **双向翻译**：自动识别语种，实现中译英、英译中。
- **三种使用方式**：
  - **右键菜单**：选中单元格后右键点击“Qwen 翻译”。
  - **公式函数 (UDF)**：直接在单元格输入 `=QWEN_TRANSLATE(A1)`。
  - **批量处理**：支持大批量单元格一键翻译，带进度提示。
- **健壮性**：
  - 完美支持 **Emoji 表情** 和特殊 Unicode 字符。
  - 自动处理 API 返回的 **UTF-8 BOM**，避免出现乱码。
  - 网络请求带超时保护，防止 Excel 假死。
- **兼容性**：专为 Office 2007 编写，使用 `WinHTTP` 和 `ADODB.Stream` 确保兼容性。

## 核心配置

本项目默认已配置以下参数：
- **模型**：Qwen Plus
- **接口地址**：`https://dashscope.aliyuncs.com/compatible-mode/v1`
- **API Key**: `sk-61df8f385a7c44239dc5b5410f929cca` (请妥善保管)

## 快速使用

1. **右键翻译**：选中需要翻译的单元格 -> 点击鼠标右键 -> 选择 **"Qwen 翻译"**。
2. **函数翻译**：在单元格中输入 `=QWEN_TRANSLATE("Hello World")`。

## 详细安装指南

请参考 [INSTALL_GUIDE_ZH.md](INSTALL_GUIDE_ZH.md) 获取详细的安装步骤。

## 许可证

MIT License
