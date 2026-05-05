# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议使用私有仓库。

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

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项（如果已勾选则跳过）：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于 API 网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (用于 UTF-8 编码处理)
3. 点击确定。

## 第四步：保存并使用

### 方案 A：作为普通工作簿使用
1. 直接将工作簿另存为 **Excel 启用宏的工作簿 (*.xlsm)**。
2. 每次打开此文件即可使用右键翻译功能。

### 方案 B：作为全局插件使用 (推荐)
1. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
2. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
3. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**。
4. 勾选 `QwenTranslator` 并确定。
5. 之后打开任何 Excel 文件，右键菜单都会出现翻译选项。

## 第五步：功能使用详解

### 1. 批量翻译
选中区域后，右键点击选择 **Qwen 翻译**。插件会自动识别中英文并互译。
注意：如果选中超过 50 个单元格，插件会弹出提示确认，以防误操作导致长时间等待。

### 2. 公式翻译 (UDF)
在单元格中输入 `=QWEN_TRANSLATE("Hello")` 或 `=QWEN_TRANSLATE(A1)`。
结果会自动显示在单元格内。

### 3. 清空缓存
翻译结果会缓存在当前 Excel 会话中。如果由于网络原因翻译不完整或需要刷新，请点击右键菜单的 **"清空翻译缓存"**。

---

## 常见问题排查

1. **右键没有菜单？**
   - 检查宏是否已被禁用。
   - 在 VBA 编辑器中手动点击 `QwenTranslator` 模块里的 `AddToContextMenu` 过程并运行（按 F5）。
2. **UDF 返回错误？**
   - 确保已导入 `JsonConverter.bas`。
   - 检查引用中是否已勾选 `Microsoft Scripting Runtime`。
3. **乱码问题？**
   - 插件已内置 UTF-8 转换逻辑，确保您的 Windows 系统支持基本的 Unicode 即可。
