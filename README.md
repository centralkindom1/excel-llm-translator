# Excel Qwen 翻译插件

这是一个为 Microsoft Excel 2007 开发的翻译插件，基于阿里通义千问 (Qwen Plus) 大模型，支持中英双向自动翻译。

## ⚠️ 安全警告

本项目代码中包含您的 **API Key**。
**如果您打算将此项目推送到公共 GitHub 仓库，请务必删除代码中的 API Key 或将其设为私有仓库！** 否则他人可能会消耗您的 API 额度。

## 功能特点

- **双向翻译**：自动识别语种，实现中译英、英译中。
- **批量处理**：支持选中多个单元格、整行或整列一键翻译，智能过滤非文本单元格。
- **自定义函数**：支持使用 `=QWEN_TRANSLATE(text)` 公式进行翻译。
- **性能优化**：内置 session 级翻译缓存，避免重复请求，节省 API 额度。
- **右键集成**：深度集成到 Excel 右键菜单（单元格、行、列菜单）。
- **兼容性强**：专为 Office 2007 优化，解决了旧版本处理 UTF-8 和 JSON 的痛点。
- **易于部署**：纯 VBA 编写，导入即可使用。

## 核心配置

本项目默认已配置以下参数：
- **模型**：Qwen Plus
- **接口地址**：`https://dashscope.aliyuncs.com/compatible-mode/v1`
- **API Key**: 已在代码中预设 (sk-61df...cca)

## 快速使用

1. 在 Excel 中选中需要翻译的单元格。
2. 点击鼠标**右键**。
3. 选择 **"Qwen 翻译"**。
4. 结果将直接填入单元格。

或使用公式：
`=QWEN_TRANSLATE("Hello World")` -> 返回 "你好，世界"

## 详细安装指南

请参考 [INSTALL_GUIDE_ZH.md](INSTALL_GUIDE_ZH.md) 获取详细的安装步骤。

## 许可证

MIT License
