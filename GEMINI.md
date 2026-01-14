# 飞书匹配助手 (Feishu Matching Assistant)

## 项目概述
本项目是一个基于 **Python** 和 **CustomTkinter** 开发的桌面应用程序。其核心功能是自动化比对本地表格数据（Excel/CSV）与飞书（Feishu/Lark）群聊记录，旨在通过模糊匹配算法快速定位异常或缺失的数据。

### 核心功能
- **本地数据导入**: 支持拖拽上传 `.xlsx`, `.xls`, `.csv` 文件。
- **飞书 API 集成**: 自动从指定群组（通过 `container_id`）获取特定时间范围内的聊天记录。
- **智能模糊匹配**: 使用 `fuzzywuzzy` 库，根据用户配置的“查找列”和“比对列”，对表格行与聊天消息进行相似度评分。
- **结果导出**: 生成带有样式标记的 Excel 报告，直观显示匹配状态、各列匹配得分及飞书原始消息。
- **配置持久化**: 自动保存用户上次使用的匹配规则和阈值。

### 核心技术栈
- **GUI**: `customtkinter` (现代化 UI 交互)
- **飞书 SDK**: `lark-oapi`
- **数据处理**: `pandas`, `openpyxl`
- **模糊比对**: `fuzzywuzzy`
- **其他**: `tkcalendar` (日期选择), `windnd` (文件拖拽支持)

---

## 项目结构
- `main.py`: **程序入口**。负责 UI 渲染、多线程任务调度及逻辑编排。
- `feishu_api.py`: **飞书接口层**。封装了消息获取逻辑，支持分页查询和关键词过滤。
- `processor.py`: **业务处理层**。包含文件读取、数据清洗、匹配核心算法及 Excel 报告生成。
- `sdk.py`: 飞书官方 SDK 的参考示例代码。
- `user_settings.json`: 存储用户的匹配配置（如查找列、比对列、阈值）。
- `文档.txt` / `飞书匹配.md`: 项目需求与开发说明文档。
- `打包.txt`: 包含使用 `auto-py-to-exe` 进行打包的注意事项和参数说明。

---

## 运行与构建

### 开发环境运行
1. **安装依赖**:
   ```bash
   pip install customtkinter pandas lark-oapi fuzzywuzzy openpyxl tkcalendar windnd python-Levenshtein
   ```
2. **启动应用**:
   ```bash
   python main.py
   ```

### 生产环境打包
项目推荐使用 `auto-py-to-exe` 进行打包。
- **模式**: `Window Based` (不显示控制台窗口, `--noconsole`)
- **打包方式**: `One Directory` (单目录模式)
- **高级设置**: 需要在 `collect-all` 中添加 `customtkinter`, `tkcalendar`, `babel`。

---

## 开发约定
- **配置安全**: 飞书 `APP_ID` 和 `APP_SECRET` 目前硬编码在 `main.py` 中，生产环境建议考虑环境变量或加密存储。
- **线程处理**: UI 线程与业务线程分离，所有长耗时任务（API 请求、匹配计算）应在 `App.run()` 中通过线程执行。
- **数据清洗**: 在比对前，程序会对数值型数据进行 `_clean_val` 处理（例如去除 `.0`），以确保匹配准确性。
- **匹配逻辑**: 
  - 先通过“查找列”定位飞书相关消息。
  - 再通过“比对列”计算 `partial_ratio` 相似度。
  - 最终状态根据设置的阈值（默认 80-85）判定。
