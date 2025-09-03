# Excel MCP Server

一个基于Model Context Protocol (MCP)的Excel处理服务器，使AI助手能够读取、写入和操作Excel文件。

## 功能特性

- 📊 Excel文件读取和写入 (.xlsx, .xls, .csv)
- 🔍 数据查询和筛选
- ✏️ 单元格数据修改
- 📋 工作表操作（创建、删除、重命名）
- 🧮 公式计算和应用
- 📈 基础图表操作
- 🎨 数据格式化

## 安装

1. 克隆项目：
```bash
git clone <repository-url>
cd excel-mcp
```

2. 安装依赖：
```bash
pip install -r requirements.txt
```

## 配置

### Claude Desktop集成

在Claude Desktop的配置文件中添加：

```json
{
  "mcpServers": {
    "excel-mcp": {
      "command": "python",
      "args": ["/absolute/path/to/excel-mcp/server.py"],
      "env": {
        "EXCEL_MCP_CONFIG": "/absolute/path/to/config.json"
      }
    }
  }
}
```

## 使用方法

启动服务器：
```bash
python server.py
```

## 支持的操作

- `read_excel_file` - 读取Excel文件内容
- `write_excel_file` - 写入数据到Excel文件
- `create_excel_file` - 创建新的Excel文件
- `query_excel_data` - 查询Excel数据
- `get_excel_info` - 获取Excel文件信息
- `create_worksheet` - 创建新工作表
- `delete_worksheet` - 删除工作表
- `rename_worksheet` - 重命名工作表
- `apply_formula` - 应用Excel公式
- `format_cells` - 设置单元格格式

## 安全特性

- 文件路径验证
- 文件大小限制
- 允许/禁止路径配置
- 内存使用监控

## 许可证

MIT License