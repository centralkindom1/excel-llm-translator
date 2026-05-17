# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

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
2. 在弹出的列表中，找到并勾选以下项（如果已经勾选则忽略）：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存对象)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 UTF-8 编码处理)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
3. 点击确定。

*注意：本项目已尽可能使用后期绑定 (Late Binding)，但勾选上述引用可提高稳定性。*

## 第四步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第五步：使用方法

### 1. 右键批量翻译
- 选中要翻译的文本单元格。
- **右键点击**，选择 **Qwen 翻译**。
- 如果选中超过 50 个单元格，系统会弹出确认提示。

### 2. 使用公式翻译 (UDF)
- 在任何单元格输入 `=QWEN_TRANSLATE(目标单元格)`。
- 例如：`=QWEN_TRANSLATE(A1)`。

### 3. 管理缓存
- 插件会自动缓存已翻译过的内容，以提高速度。
- 如需刷新翻译或清除内存占用，请右键选择 **清空翻译缓存**。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
