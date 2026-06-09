# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件导入到 Excel 2007 中。

## 第一步：准备代码文件

确保您的本地目录中有以下两个文件：
1. `QwenTranslator.bas` (核心翻译逻辑)
2. `JsonConverter.bas` (JSON 解析支持)

## 第二步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第三步：导入代码

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器菜单栏，点击 **文件 -> 导入文件** (Ctrl + M)。
3. 先后导入 `JsonConverter.bas` 和 `QwenTranslator.bas`。
4. (可选) 如果您想在所有表格中使用，建议将代码导入到 `PERSONAL.XLSB` 或保存为 `.xlam` 加载宏。

## 第四步：设置必要的引用 (非常重要)

1. 在 VBA 编辑器菜单栏，点击 **工具 (Tools) -> 引用 (References)**。
2. 在弹出的列表中，**必须** 勾选以下两项：
   - **Microsoft Scripting Runtime** (用于处理翻译缓存和 JSON 对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于连接通义千问 API)
   - **Microsoft ActiveX Data Objects 2.8 Library** (用于 UTF-8 编码处理)
3. 点击确定。

## 第五步：激活菜单

1. 导入完成后，回到 Excel。
2. 按 `Alt + F8`，选择 `AddToContextMenu` 并运行。
3. 现在，您在单元格上点击**右键**，就能看到 **"Qwen 翻译"** 菜单了。

## 常见问题

1. **公式怎么用？**
   - 直接在单元格输入 `=QWEN_TRANSLATE(A1)` 即可。
2. **翻译很慢？**
   - 翻译速度取决于您的网络环境和 API 响应。本插件已内置缓存，重复翻译将瞬间完成。
3. **想修改 API Key？**
   - 在 VBA 编辑器中双击 `QwenTranslator` 模块，修改顶部的 `API_KEY` 常量。

---
*注：本项目专为 Office 2007 优化，使用 Late Binding 减少了引用丢失的可能性，但上述三个核心引用仍建议勾选以确保最佳稳定性。*
