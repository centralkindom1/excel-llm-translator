# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议将包含 API Key 的文件列入 `.gitignore` 或使用私有仓库。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (工作簿1)`），选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用

为了确保插件正常运行（处理 JSON、发送网络请求和 UTF-8 转换），必须开启以下引用：

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络 API 请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 `ADODB.Stream` 处理 UTF-8 编码)
3. 点击确定。

## 第四步：保存为加载宏 (推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 在“保存类型”下拉框中选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 点击 **Office 按钮 -> Excel 选项 -> 加载项**。
5. 在下方“管理”下拉框选择“Excel 加载项”，点击“转到”。
6. 勾选 `QwenTranslator` 并点击确定。

## 第五步：使用方法

### 批量翻译
1. 选中要翻译的单元格。
2. **右键点击** 选中的单元格。
3. 点击 **Qwen 翻译**。

### 公式翻译 (UDF)
- 在任意单元格输入 `=QWEN_TRANSLATE("Hello")` 或 `=QWEN_TRANSLATE(A1)`。

---

## 故障排除

1. **右键没有出现菜单**：
   - 尝试在 VBA 编辑器中点击 `QwenTranslator` 模块，点击工具栏的“运行”图标执行 `AddToContextMenu` 子过程。
   - 或者重新启动 Excel。
2. **翻译显示 #VALUE! 或 Error**：
   - 检查“工具 -> 引用”是否已勾选上述三个必要的库。
   - 检查网络是否可以访问 `dashscope.aliyuncs.com`。
3. **API Key 无效**：
   - 确认 `QwenTranslator.bas` 顶部的 `API_KEY` 是否正确且未过期。
