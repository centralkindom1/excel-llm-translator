# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：设置必要的引用（关键）

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器菜单栏，点击 **工具 (Tools) -> 引用 (References)**。
3. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存对象)
   - **Microsoft ActiveX Data Objects 6.1 Library** (或 2.8，用于 ADODB.Stream 处理 UTF-8)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
4. 点击确定。

## 第三步：导入代码文件

1. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (工作簿1)`）。
2. 选择 **导入文件 (Import File...)**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第四步：初始化插件

1. 导入完成后，在左侧双击 `QwenTranslator` 模块。
2. 将光标定位在 `AddToContextMenu` 过程内。
3. 按 **F5** 运行，或者回到 Excel 重新打开文件。
4. 现在右键点击单元格，您应该能看到 **“Qwen 翻译”** 菜单。

## 第五步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能直接使用：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel 加载项 -> 转到**，勾选 `QwenTranslator`。

## 使用技巧

1. **公式使用**：直接在单元格输入 `=QWEN_TRANSLATE(A1)`。
2. **整行/整列翻译**：点击行号或列标选中，然后右键选择翻译。插件会自动识别有效区域。
3. **性能建议**：如果一次性翻译超过 100 个单元格，建议分批进行。

## 故障排除

1. **右键没有出现菜单**：手动运行一次 `QwenTranslator` 里的 `AddToContextMenu`。
2. **公式报错 #NAME?**：请确保已正确导入 `.bas` 文件到当前工作簿或已加载 .xlam 加载宏。
3. **API 报错**：请检查网络连接，以及 `QwenTranslator.bas` 顶部的 `API_KEY` 是否配置正确。
