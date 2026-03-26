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
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿，选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用（推荐）

虽然代码中采用了后期绑定以提高兼容性，但建议勾选以下引用以获得更好的开发体验和稳定性：
1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (用于 ADODB.Stream，推荐)
3. 点击确定。

## 第四步：保存并注册插件

### 如果只是当前文件使用
- 按 `Ctrl + S` 保存您的 Excel 文件为 **Excel 启用宏的工作簿 (*.xlsm)**。

### 如果希望在所有 Excel 文件中都能使用（推荐）
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第五步：使用方法

### 1. 右键翻译（批量处理）
- 选中要翻译的单元格。
- **右键点击** 选中的单元格。
- 点击 **Qwen 翻译**。

### 2. 函数翻译（实时更新）
- 在任何单元格输入公式：`=QWEN_TRANSLATE("Hello")` 或 `=QWEN_TRANSLATE(A1)`。

### 3. 清理缓存
- 如果需要刷新翻译结果，点击右键菜单中的 **“清空翻译缓存”**。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
