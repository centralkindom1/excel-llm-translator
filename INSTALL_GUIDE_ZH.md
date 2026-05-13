# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：请勿将包含您真实 API Key 的代码文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，建议在提交前删除 API Key 或将项目设置为私有仓库。

## 第一步：填写 API Key

1. 打开本项目中的 `QwenTranslator.bas` 文件。
2. 找到顶部的 `Private Const API_KEY As String = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx"`。
3. 将 `sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx` 替换为您从阿里灵积 (DashScope) 获得的真实 API Key。
4. 保存文件。

## 第二步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第三步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (Book1)`），选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第四步：设置必要的引用

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下项（如果尚未勾选）：
   - **Microsoft Scripting Runtime** (用于缓存和 JSON 解析)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 UTF-8 处理)
3. 点击确定。

## 第五步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 第六步：使用方法

### 方式 A：右键菜单
1. 选中要翻译的单元格。
2. **右键点击** 选中的单元格、行标题或列标题。
3. 点击 **Qwen 翻译**。

### 方式 B：公式函数
1. 在单元格中输入 `=QWEN_TRANSLATE(源单元格)`。
2. 例如：`=QWEN_TRANSLATE(A1)`。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
