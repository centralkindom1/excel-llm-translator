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
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿（例如 `VBAProject (Book1)`），选择 **导入文件...**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用

虽然插件使用了后期绑定技术来提高兼容性，但为了获得最佳性能和稳定性，建议检查以下引用：
1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 确保勾选以下项（如果列表中没有，通常是因为系统环境不同，插件会自动尝试使用替代方案）：
   - **Microsoft Scripting Runtime** (用于 Dictionary 对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
3. 点击确定。

## 第四步：保存并测试

1. 回到 Excel 主界面。
2. 在 A1 单元格输入 "Hello world"。
3. **方法 A (右键菜单)**：右键点击 A1，选择 **Qwen 翻译**。
4. **方法 B (公式)**：在 B1 输入 `=QWEN_TRANSLATE(A1)`。
5. 如果看到 "你好，世界"，说明安装成功！

## 第五步：保存为加载宏 (可选但推荐)

如果您希望在所有 Excel 文件中都能随时调用此翻译功能：
1. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
2. 在“保存类型”中选择 **Excel 加载宏 (*.xlam)**。
3. 文件名设为 `QwenTranslator.xlam`。
4. 保存路径通常会自动跳转到 AddIns 目录，直接点击保存。
5. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**。
6. 勾选 `QwenTranslator` 并确定。

---

## 进阶配置

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
