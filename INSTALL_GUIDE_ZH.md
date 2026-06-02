# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议将包含 API Key 的文件列入 `.gitignore` 或使用环境变量（虽然 VBA 处理环境变量较复杂，建议直接小心保存文件）。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿，选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (必须，用于 Dictionary 对象)
   - **Microsoft WinHTTP Services, version 5.1** (必须，用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (可选，用于处理 UTF-8 流，通常已默认包含)
3. 点击确定。

## 第四步：初始化插件

1. 导入文件后，您可以关闭并重新打开 Excel，或者手动运行初始化。
2. 在 VBA 编辑器中，按下 `F5` 运行 `QwenTranslator` 模块中的 `Auto_Open` 或 `AddToContextMenu` 过程。
3. 之后，在 Excel 工作表的单元格上点击右键，应能看到 **"Qwen 翻译"** 菜单。

## 第五步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第六步：使用方法

### 批量翻译
1. 选中要翻译的单元格（支持多选，建议不要超过 50 个以保证响应速度）。
2. **右键点击** 选中的单元格。
3. 点击 **Qwen 翻译**。

### 公式翻译 (UDF)
在任意单元格输入 `=QWEN_TRANSLATE(待翻译内容)` 即可实现动态翻译。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
