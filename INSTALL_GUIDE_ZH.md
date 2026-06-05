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

## 第三步：设置必要的引用 (重要)

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于 API 请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (用于 UTF-8 编码转换)
3. 点击确定。

## 第四步：保存与加载 (可选但推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第五步：使用方法

### 1. 右键批量翻译
选中单元格区域 -> 右键 -> **Qwen 翻译**。

### 2. 公式翻译
在单元格内输入 `=QWEN_TRANSLATE("文本或单元格引用")`。

### 3. 管理缓存
如果翻译结果有误或需要强制刷新，右键点击选择 **清空翻译缓存**。

---

## 常见问题处理

- **错误：找不到工程或库**：请检查“第三步”中的引用是否全部勾选。
- **右键没菜单**：请在 VBA 编辑器中手动运行一次 `AddToContextMenu` 过程，或重新打开 Excel。
- **API 请求失败 (Status: 401)**：请检查 `QwenTranslator` 模块顶部的 `API_KEY` 是否配置正确。
