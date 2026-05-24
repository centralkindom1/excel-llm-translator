# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件导入到 Excel 2007 中，并确保所有功能正常运行。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：本项目专为 Excel 2007 设计，使用 Late Binding 减少对外部库引用的强依赖，但建议开启必要引用以提高性能。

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

## 第三步：设置必要的引用 (建议)

虽然代码尝试使用后期绑定，但为了确保稳定性，建议：
1. 在 VBA 编辑器菜单栏，点击 **工具 -> 引用**。
2. 在弹出的列表中，找到并勾选以下项：
   - **Microsoft Scripting Runtime** (用于缓存和 JSON 处理)
   - **Microsoft WinHTTP Services, version 5.1** (用于网络请求)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或更高版本，用于 UTF-8 处理)
3. 点击确定。

## 第四步：初始化插件

1. 在 VBA 编辑器中，双击左侧的 `QwenTranslator` 模块。
2. 将光标放在 `AddToContextMenu` 子程序内。
3. 按 **F5** 键运行，或者回到 Excel 界面重新打开文件（如果已保存为支持宏的格式）。
4. 此时，在 Excel 工作表中点击右键，您应该能看到 **"Qwen 翻译"** 和 **"清空翻译缓存"**。

## 第五步：保存工作簿

1. 如果您希望在此工作簿中使用，请将其保存为 **Excel 启用宏的工作簿 (*.xlsm)**。
2. 如果您希望在所有 Excel 文件中都能使用：
   - 点击 **Office 按钮 -> 另存为 -> 其他格式**。
   - 选择 **Excel 加载宏 (*.xlam)**，保存到默认目录。
   - 进入 **Excel 选项 -> 加载项 -> 管理: Excel加载项 -> 转到**，勾选 `QwenTranslator`。

## 常见操作说明

- **批量翻译**：选中区域 -> 右键 -> Qwen 翻译。
- **公式翻译**：`=QWEN_TRANSLATE(A1)`。
- **清除缓存**：右键 -> 清空翻译缓存（当您更换了 API Key 或模型，或者想重新获取翻译时使用）。

---

## 进阶修改

如果您需要更改 API Key 或模型：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 在 `QwenTranslator` 模块顶部修改 `API_KEY` 或 `MODEL_NAME`。
3. 点击“保存”图标。
