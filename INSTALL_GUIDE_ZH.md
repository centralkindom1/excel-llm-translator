# Excel Qwen 翻译插件安装指南 (Office 2007)

本指南将指导您如何将翻译插件手动导入到 Excel 2007 中并保存为加载宏 (.xlam)，以便永久使用。

## ⚠️ 重要安全提示

1. **保护您的 API Key**：本项目的 `QwenTranslator.bas` 文件中包含您的 API Key。请勿将此文件发送给不信任的人员。
2. **源码管理**：建议使用私有仓库管理代码。

## 第一步：启用“开发工具”选项卡

1. 打开 Excel 2007。
2. 点击左上角的 **Office 按钮**。
3. 点击右下角的 **Excel 选项**。
4. 在“常用”选项中，勾选 **“在功能区显示‘开发工具’选项卡”**。
5. 点击确定。

## 第二步：导入代码文件

1. 在“开发工具”选项卡中，点击 **Visual Basic** (或按 `Alt + F11`)。
2. 在 VBA 编辑器左侧“项目资源管理器”中，右键点击您的工作簿名称（例如 `VBAProject (工作簿1)`）。
3. 选择 **导入文件... (Import File...)**。
4. 分别选择本项目中的 `JsonConverter.bas` 和 `QwenTranslator.bas` 进行导入。

## 第三步：启用必要的引用 (可选但推荐)

虽然本插件主要使用后期绑定 (Late Binding)，但为了更好的稳定性，建议启用以下引用：
1. 在 VBA 编辑器菜单栏，点击 **工具 (Tools) -> 引用 (References)**。
2. 在弹出的列表中，找到并勾选：
   - **Microsoft Scripting Runtime** (用于 Dictionary 对象)
   - **Microsoft ActiveX Data Objects 2.8 Library** (或类似版本，用于 ADODB.Stream)
3. 点击确定。

## 第四步：保存为加载宏 (强烈推荐)

如果您希望在所有 Excel 文件中都能直接使用“Qwen 翻译”：
1. 回到 Excel 主界面。
2. 点击 **Office 按钮 -> 另存为 -> 其他格式**。
3. 在“保存类型”下拉菜单中选择 **Excel 加载宏 (*.xlam)**。
4. 命名为 `QwenTranslator.xlam` 并点击保存。
5. 进入 **Excel 选项 -> 加载项 -> 管理: Excel 加载项 -> 转到**。
6. 勾选 `QwenTranslator` 并确定。

## 第五步：使用方法

### 1. 右键菜单
- 选中单元格，**右键点击**。
- 点击 **Qwen 翻译** 执行翻译。
- 点击 **清空翻译缓存** 释放内存并重置缓存。

### 2. 公式使用 (UDF)
- 直接在单元格中输入：`=QWEN_TRANSLATE(A1)`
- 插件会自动根据内容进行英中或中英翻译。

---

## 进阶修改

如果您需要更改 API 配置：
1. 按 `Alt + F11` 打开 VBA 编辑器。
2. 在左侧双击 `QwenTranslator` 模块。
3. 修改顶部的 `API_KEY`、`BASE_URL` 或 `MODEL_NAME` 常量。
