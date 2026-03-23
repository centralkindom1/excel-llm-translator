# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议将包含 API Key 的文件列入 `.gitignore` 或使用环境变量（由于 Excel 2007 环境下 VBA 较难直接获取系统环境变量，建议保持源代码文件安全）。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (Book1.xlsx)`），选择 **导入文件**。
3. 分别选择本项目中的以下两个文件进行导入：
   - `JsonConverter.bas`
   - `QwenTranslator.bas`

## 第三步：设置必要的引用（必须）

为了让代码正确运行，必须启用以下库：

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于处理翻译缓存字典)
   - **Microsoft WinHTTP Services, version 5.1** (用于执行 API 网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (推荐，用于处理 UTF-8 编码的 ADODB.Stream)
3. 点击确定。

## 第四步：激活右键菜单

如果您是第一次导入，右键菜单可能还未显示。
1. 在 VBA 编辑器中，展开 `模块` -> 双击 `QwenTranslator`。
2. 将光标放在 `Sub Auto_Open()` 代码行内。
3. 按键盘上的 **F5** 键运行该过程。
4. 现在回到 Excel 界面，右键点击任意单元格，您应该能看到 **"Qwen 翻译"** 和 **"清空翻译缓存"**。

## 第五步：使用 UDF 公式 (可选)

导入后，您可以在任何单元格中使用公式：
`=QWEN_TRANSLATE(B2)`
这将自动将 B2 单元格的内容翻译为另一种语言。

---

## 保存为加载宏 (推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存（通常保存在 AddIns 默认文件夹）。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
