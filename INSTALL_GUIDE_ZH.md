# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，请确保 API Key 已妥善处理（如使用私有仓库）。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (Book1)`），选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下三项（若已勾选则跳过）：
   - **Microsoft Scripting Runtime** (必须，用于 Dictionary 对象和缓存)
   - **Microsoft WinHTTP Services, version 5.1** (必须，用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 UTF-8 编码处理)
3. 点击确定。

## 第四步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第五步：使用方法

1. **右键批量翻译**：选中单元格后右键点击，选择 **"Qwen 翻译"**。
2. **函数翻译**：在单元格中使用公式 `=QWEN_TRANSLATE(A1)`。
3. **缓存管理**：如果需要强制刷新翻译结果，右键选择 **"清空翻译缓存"**。

---

## 常见问题排查

1. **报错 "User-defined type not defined"**：请检查第三步中的“引用”是否全部正确勾选。
2. **右键没有菜单**：
   - 请尝试在 VBA 编辑器中运行 `AddToContextMenu` 过程。
   - 或者关闭并重新打开 Excel（如果您已将代码放入 `Auto_Open` 或保存为加载宏）。
3. **翻译结果显示 Error**：
   - 检查网络连接。
   - 检查 API Key 是否有效。
   - 检查 API 额度是否耗尽。
