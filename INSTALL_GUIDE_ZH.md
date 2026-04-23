# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **环境要求**：本插件专为 Windows 上的 Excel 2007 设计，但也兼容 2010 及更高版本。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿名（例如 `工作簿1`），选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用 (重要)

由于 Office 2007 的限制，必须手动开启以下引用：
1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于处理 JSON 对象和缓存)
   - **Microsoft WinHTTP Services, version 5.1** (用于发送网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于处理 UTF-8 编码)
3. 点击确定。

## 第四步：保存与自动启动

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，建议命名为 `QwenTranslator.xlam`。
4. 保存后，进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第五步：功能使用

### 1. 右键菜单
- 选中单元格、整行或整列，**右键点击**，选择 **"Qwen 翻译"**。
- 插件会自动识别语言并完成双向翻译。

### 2. 工作表函数
- 在单元格输入公式：`=QWEN_TRANSLATE("Hello World")` 或 `=QWEN_TRANSLATE(A1)`。
- **注意**：大量使用函数可能会因网络请求较多导致 Excel 短暂等待。

### 3. 管理缓存
- 如果需要重新获取最新的翻译结果，可以使用右键菜单中的 **"清空翻译缓存"**。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
