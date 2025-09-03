# 变更日志 (Changelog)

所有项目的重要变更都会记录在这个文件中。

格式基于 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.0.0/)，
本项目遵循 [语义化版本控制](https://semver.org/lang/zh-CN/)。

## [1.0.0] - 2025-09-03

### 新增 (Added)
- 🎉 初始版本发布
- ✨ 基于MCP协议的Excel处理服务器
- 📊 支持Excel文件读写（.xlsx, .xls, .csv）
- 🔍 数据查询和筛选功能
- ✏️ 单元格数据修改
- 📋 工作表操作（创建、删除、重命名）
- 🧮 公式计算和应用
- 📈 基础图表操作支持
- 🎨 数据格式化功能
- 🛡️ 完整的安全机制
  - 路径验证
  - 文件大小限制
  - 访问权限控制
  - 自动备份功能
- 📝 详细的错误日志记录
- 🧪 完整的测试套件
- 📚 详细的文档和安装指南

### 技术特性 (Technical Features)
- Python 3.10+ 支持
- 异步文件操作
- 模块化架构设计
- 配置驱动的服务器行为
- MCP工具接口：
  - `read_excel_file` - 读取Excel文件
  - `write_excel_file` - 写入数据
  - `create_excel_file` - 创建新文件
  - `query_excel_data` - 数据查询
  - `get_excel_info` - 文件信息获取
  - `create_worksheet` - 创建工作表
  - `delete_worksheet` - 删除工作表
  - `rename_worksheet` - 重命名工作表
  - `apply_formula` - 公式应用
  - `list_worksheets` - 列出工作表
  - `get_range_info` - 范围信息获取

### 文档 (Documentation)
- README.md - 项目概述和快速开始
- INSTALL.md - 详细安装配置指南
- PROJECT_STRUCTURE.md - 项目结构说明
- CONTRIBUTING.md - 贡献指南
- 示例数据文件和配置文件

### 依赖项 (Dependencies)
- mcp >= 1.2.0 - MCP协议支持
- openpyxl >= 3.1.0 - Excel文件处理
- pandas >= 2.0.0 - 数据处理
- numpy >= 1.24.0 - 数值计算
- xlrd >= 2.0.0 - .xls文件读取
- aiofiles >= 23.0.0 - 异步文件操作

---

## 版本规则

- **Major (主版本号)**: 不兼容的API更改
- **Minor (次版本号)**: 向后兼容的功能新增
- **Patch (修订号)**: 向后兼容的问题修正

## 更新类型说明

- **新增 (Added)**: 新功能
- **变更 (Changed)**: 现有功能的修改
- **弃用 (Deprecated)**: 即将移除的功能
- **移除 (Removed)**: 已移除的功能
- **修复 (Fixed)**: Bug修复
- **安全 (Security)**: 安全相关的修复