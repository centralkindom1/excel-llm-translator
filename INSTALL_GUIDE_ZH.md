# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件导入到 Excel 2007 中。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。
2. **源码管理**：请确保不要在公开的 GitHub 仓库中暴露包含 API Key 的文件。

## 第一步：准备环境

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮** -> **Excel 选项**。
3. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”** 并确定。
4. 进入 **Excel 选项 -> 信任中心 -> 信任中心设置 -> 宏设置**，选择 **“启用所有宏”**（建议仅在受信任的环境下操作）。

## 第二步：导入代码文件

1. 点击 **“开发工具”** 选项卡中的 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器菜单栏，点击 **文件 -> 导入文件** (或在项目资源管理器右键点击)。
3. 依次导入本项目中的两个文件：
   - `JsonConverter.bas`
   - `QwenTranslator.bas`

## 第三步：设置引用（推荐）

虽然本项目使用了 Late Binding（后期绑定）技术以提高兼容性，但为了获得最佳性能，建议执行此步骤：
1. 在 VBA 编辑器菜单，点击 **工具 -> 引用**。
2. 确保勾选以下项（如果没有请忽略，程序会自动尝试加载）：
   - **Microsoft Scripting Runtime**
   - **Microsoft WinHTTP Services, version 5.1**
3. 点击确定。

## 第四步：激活菜单

1. 在 VBA 编辑器中，双击 `QwenTranslator` 模块。
2. 将光标放在 `Auto_Open` 过程内，按 **F5** 运行，或者直接保存并重新打开 Excel。
3. 现在，当您在 Excel 单元格上点击**右键**时，应该能看到 **“Qwen 翻译”** 菜单。

## 第五步：保存为插件 (.xlam)

如果您希望该功能在所有 Excel 文件中都可用：
1. 在 Excel 主界面，点击 **Office 按钮 -> 另存为 -> 其他格式**。
2. 保存类型选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam`。
3. 在 Excel 中进入 **加载项** 管理器，勾选 `QwenTranslator` 即可。

---

## 进阶说明

### 如何使用自定义函数
在任意单元格输入 `=QWEN_TRANSLATE("Hello")` 即可调用大模型进行翻译。

### 遇到错误怎么办？
- 如果翻译结果显示 `Error: ...`，通常是网络问题或 API 欠费。
- 如果右键菜单没出来，请尝试手动运行 `AddToContextMenu` 过程。
