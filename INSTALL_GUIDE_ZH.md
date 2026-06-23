# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，请确保仓库为私有。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧项目资源管理器中，右键点击您的工作簿名称，选择 **导入文件**。
3. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：设置必要的引用（关键）

1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下三项：
   - **Microsoft Scripting Runtime** (用于 Dictionary 缓存对象)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络 API 请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 ADODB.Stream 处理 UTF-8)
3. 点击确定。

## 第四步：保存与激活

### 方案 A：作为加载宏永久使用（推荐）
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam`。
4. 此时 Excel 会自动跳转到 AddIns 目录，直接点击保存。
5. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

### 方案 B：仅在当前工作簿使用
1. 将文件另存为 **Excel 启用宏的工作簿 (*.xlsm)**。

## 第五步：使用方法

1. **右键翻译**：选中单元格区域 -> 右键 -> 点击 **Qwen 翻译**。
2. **公式翻译**：在单元格输入 `=QWEN_TRANSLATE("Hello World")`。
3. **清理缓存**：右键菜单选择 **清空翻译缓存** 可强制重新从 API 获取最新翻译。

---

## 常见问题排查

1. **右键没有出现菜单？**
   - 尝试重新打开 Excel，或者在 VBA 中手动运行一次 `AddToContextMenu` 子程序。
2. **公式返回 #NAME?**
   - 请检查 `QwenTranslator` 模块是否已成功导入。
3. **翻译中文字符显示乱码或报错？**
   - 请确保在“引用”中勾选了 `Microsoft ActiveX Data Objects` 库。
4. **API 请求失败 (Status: 401)**
   - API Key 无效或已过期，请检查 `QwenTranslator.bas` 顶部的 `API_KEY` 常量。
