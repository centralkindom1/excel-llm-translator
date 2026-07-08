# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，请务必将其设为私有仓库。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (Book1)`），选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用 (非常重要)

1. 在 VBA 编辑器菜单栏，点击 **工具 (Tools) -> 引用 (References)**。
2. 在弹出的列表中，找到并勾选以下两项：
   - **Microsoft Scripting Runtime** (用于处理 JSON 对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于发送网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于处理 UTF-8 编码)
3. 点击确定。

## 第四步：初始化插件

1. 导入完成后，在 VBA 编辑器中找到 `QwenTranslator` 模块。
2. 将光标放在 `AddToContextMenu` 子程序内，按 **F5** 运行，或者关闭并重新打开 Excel。
3. 此时，在 Excel 单元格上点击右键，应能看到 **“Qwen 翻译”** 菜单。

## 第五步：保存为加载宏 (推荐)

如果您希望每次打开 Excel 都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 在“保存类型”下拉菜单中选择 **Excel 加载宏 (*.xlam)**。
4. 命名为 `QwenTranslator.xlam` 并保存到默认路径。
5. 进入 **Excel 选项 -> 加载项 -> 管理: Excel 加载项 -> 转到**，勾选 `QwenTranslator`。

## 使用说明

### 1. 右键菜单批量翻译
- 选中一个或多个单元格。
- 右键点击，选择 **Qwen 翻译**。
- 程序会自动识别语种（中英互译）并替换原单元格内容。

### 2. 使用公式翻译
- 在单元格中输入：`=QWEN_TRANSLATE(A1)`
- 这种方式不会修改原单元格，适合保留原文的情况。

---

## 故障排除

1. **错误：未定义类型**
   - 请检查“第三步”中的引用是否全部勾选。
2. **右键没有菜单**
   - 请在 VBA 中手动运行一次 `AddToContextMenu`。
3. **翻译结果显示 [Error...]**
   - 请检查网络连接。
   - 检查 API Key 是否配置正确。
