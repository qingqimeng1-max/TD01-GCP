# CRA 监查问题打印工具

Windows 本地工具，用于将 Excel 监查问题打印到 LONK PD01 热敏打印机。V2.0 包含四套标签模板、可见行打印、按行选择与补打、设备选择及打印预览。

请先在 Excel 中保存筛选结果，再导入 .xlsx 文件。问题描述列为必需列。首次使用时扫描并选择 PD01，建议先打印测试页。打印结果显示已发送时，请核对实际出纸。

构建使用 Python 3.12，依赖见 requirements-local.txt。在 Windows 安装依赖后运行 build.bat，产物位于 dist。使用说明及测试记录见 [V2.0 使用与验收](V2.0-使用与验收.md)。

本项目使用 TiMini-Print，相关许可证见 vendor/timiniprint/LICENSE。
