# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 GitHub 存储此项目，**强烈建议将仓库设为私有 (Private)**。

## 第一步：准备代码文件

确保您已经下载了以下两个文件：
- `JsonConverter.bas` (JSON 解析核心)
- `QwenTranslator.bas` (翻译逻辑与 API 接口)

## 第二步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第三步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (工作簿1)`）。
3. 选择 **导入文件... (Import File...)**。
4. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第四步：设置必要的引用

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用 (Tools -> References)**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于处理 API 返回的 JSON 数据)
   - **Microsoft WinHTTP Services, version 5.1** (用于发起网络请求)
3. 点击确定。

## 第五步：保存为加载宏 (强烈推荐)

如果您希望在所有 Excel 文件中都能直接使用此功能，而不是仅限当前文件：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 在“保存类型”下拉菜单中选择 **Excel 加载宏 (*.xlam)**。
4. 命名为 `QwenTranslator.xlam` 并保存（默认会保存到 AddIns 目录）。
5. 进入 **Excel 选项 -> 加载项 -> 管理: Excel 加载项 -> 转到**。
6. 勾选 `QwenTranslator` 并点击确定。

## 第六步：使用方法

### 1. 使用右键菜单
- 选中单元格，点击**右键**，选择 **Qwen 翻译**。

### 2. 使用工作表函数 (UDF)
- 在任何单元格输入 `=QWEN_TRANSLATE(A1)`。
- 插件会自动识别语种：如果是中文则翻译为英文，如果是英文则翻译为中文。

---

## 进阶配置

如果您需要修改模型或 API Key：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 在左侧找到 `QwenTranslator` 模块并双击。
3. 修改代码顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
