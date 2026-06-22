# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议将包含 API Key 的文件列入 `.gitignore` 或使用环境变量（虽然 VBA 处理环境变量较复杂，建议直接小心保存文件）。
3. **推送到公共仓库**：在将代码推送到 GitHub 等公共平台前，**请务必删除代码中的真实 API Key**。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器菜单栏，点击 **文件 -> 导入文件** (或在左侧项目资源管理器右键)。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (用于 UTF-8 编码处理)
3. 点击确定。

## 第四步：初始化插件

1. 导入完成后，在 VBA 编辑器中找到 `QwenTranslator` 模块。
2. 将光标定位在 `AddToContextMenu` 过程内，按 **F5** 运行；或者重新打开 Excel，插件会自动初始化右键菜单。

## 第五步：使用方法

### 1. 右键批量翻译
- 选中单元格，**右键点击**，选择 **Qwen 翻译**。
- 如果需要清除翻译结果缓存，可以右键选择 **清空翻译缓存**。

### 2. 使用公式翻译
- 在单元格中输入：`=QWEN_TRANSLATE("Hello")` 或 `=QWEN_TRANSLATE(A1)`。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
