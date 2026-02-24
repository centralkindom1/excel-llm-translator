# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：如果您使用 Git 管理此项目，请务必注意 API Key 的安全。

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

## 第三步：设置引用 (可选)

本项目使用了 **后期绑定 (Late Binding)** 技术，通常情况下**不需要**手动设置引用即可运行。

如果您的环境较为特殊导致报错，可以尝试在 VBA 编辑器菜单栏点击 **工具 -> 引用**，并勾选：
- `Microsoft Scripting Runtime`
- `Microsoft WinHTTP Services, version 5.1`
- `Microsoft ActiveX Data Objects 6.1 Library` (或 2.8，用于 ADODB.Stream)

## 第四步：保存为加载宏 (推荐)

如果您希望在所有 Excel 文件中都能使用此功能：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 选择 **Excel 加载宏 (*.xlam)**，命名为 `QwenTranslator.xlam` 并保存。
   - *提示：通常会自动跳转到 AddIns 目录。*
4. 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

---

## 使用方法

### 方法一：右键菜单（推荐批量翻译）

1. 选中要翻译的一个或多个单元格。
2. **右键点击** 选中的区域。
3. 点击 **Qwen 翻译**。

### 方法二：工作表函数（UDF）

像普通公式一样使用：
- 在单元格中输入：`=QWEN_TRANSLATE(A1)`
- 支持自动识别中英文并进行双向翻译。

### 翻译缓存管理

为了提高速度并节省 API 额度，插件会自动缓存已翻译过的内容（仅限当前 Excel 会话）。
如果您需要刷新翻译结果，可以：
1. 右键点击单元格。
2. 选择 **清空翻译缓存**。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY` 或 `MODEL_NAME` 常量。
