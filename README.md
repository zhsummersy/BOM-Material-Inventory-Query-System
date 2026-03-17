# BOM-Material-Inventory-Query-System
BOM Material Inventory Query System
# BOM物料库存查询系统
<img width="1670" height="882" alt="image" src="https://github.com/user-attachments/assets/c2751e04-03af-4c2a-bb47-9d21a87c49d1" />
<img width="1672" height="892" alt="image" src="https://github.com/user-attachments/assets/ef2e978f-f902-4300-bd36-698a2e7fc5aa" />

## 📋 项目简介

这是一个基于Flask的BOM物料树形查询系统，用于查询物料清单（BOM）的库存情况，并支持需求分析功能。系统可以递归展示物料的多层BOM结构，计算各级物料的库存、检验数量，并根据需求数量分析物料满足情况。

## ✨ 主要功能

### 1. **客户物料编码查询**
- 输入客户物料编码，查询对应的内部物料ID和图号
- 支持多个匹配结果展示

### 2. **物料树形查询**
- 输入物料编号，递归展示完整的BOM树形结构
- 支持展开/折叠BOM树节点
- 显示物料的库存、出入库、检验数据
- 支持输入需求数量，分析物料满足情况
  - 绿色表示满足需求
  - 红色表示短缺数量

### 3. **Excel批量上传分析**
- 上传包含客户物料编码和需求数量的Excel文件
- 系统自动查询所有物料的完整BOM结构和库存数据
- 生成带分析结果的Excel文件并自动下载
- 支持下载和使用模板文件

### 4. **数据展示**
- 展示期初数量、入库、出库、剩余库存
- 展示进料检验、完工检验数据
- 计算含检验剩余和含期初剩余
- 按BOM层级树形展示，支持展开/折叠

## 🛠️ 技术栈

### 后端
- **Python 3.6+**
- **Flask** - Web框架
- **pymssql** - SQL Server数据库连接
- **openpyxl** - Excel文件处理
- **Werkzeug** - WSGI工具集

### 前端
- HTML5/CSS3
- JavaScript (原生)
- SheetJS (XLSX) - Excel预览

## 🔧 安装与配置

### 1. 克隆项目

```bash
git clone [https://github.com/yourusername/bom-inventory-query](https://github.com/zhsummersy/BOM-Material-Inventory-Query-System).git
cd bom-inventory-query
```

### 2. 安装依赖

```bash
pip install -r requirements.txt
```

### 3. 创建依赖文件

创建 `requirements.txt`：

```
Flask==2.3.3
pymssql==2.2.8
openpyxl==3.1.2
Werkzeug==2.3.7
```

### 4. 配置数据库

编辑 `app.py` 中的数据库配置：

```python
DB_CONFIG = {
    'server': '',  # 数据库服务器地址
    'user': '',          # 用户名
    'password': '',             # 密码
    'database': '',         # 数据库名
    'port': ,                # 端口
    'charset': 'GBK'             # 字符编码
}
```

### 5. 创建模板目录

```bash
mkdir -p static/file
```

将模板文件 `in.xlsx` 放入 `static/file/` 目录（模板文件需包含"客户物料编码"和"需求数量"两列）。

## 🚀 运行项目

```bash
python app.py
```

访问：http://localhost:5000

## 📁 项目结构

```
bom-inventory-query/
│
├── app.py                  # 主应用程序
├── index.html              # 前端页面
├── requirements.txt        # 依赖包列表
├── README.md               # 说明文档
│
├── static/
│   └── file/
│       └── in.xlsx         # 模板文件
│
└── sql_logs/               # SQL日志目录（自动创建）
    └── YYYY-MM-DD.txt      # 按日期生成的SQL日志
```

## 📊 Excel模板说明

上传的Excel文件必须包含两列（列名可包含关键词）：

| 列要求 | 关键词示例 |
|--------|-----------|
| 客户物料编码列 | "客户物料编码"、"客户料"、"客户编码" |
| 需求数量列 | "需求数量"、"需求量"、"需求数" |

系统会自动识别包含这些关键词的列。

## 📝 输出Excel说明

生成的Excel文件包含以下列：

| 列名 | 说明 |
|------|------|
| 客户物料编码 | 原始输入的客户编码 |
| 图号 | 物料对应的图号 |
| 物料编码 | 内部物料ID |
| 物料名称 | 物料名称 |
| 单位用量 | BOM中的用量 |
| 期初数量 | 2019年期初库存 |
| 入库 | 总入库数量 |
| 出库 | 总出库数量 |
| 剩余 | 入库-出库 |
| 进料检验 | 进料检验数量 |
| 完工检验 | 完工检验数量 |
| 含检验剩余 | 进料检验-完工检验 |
| 含期初剩余 | 剩余+期初 |
| 需求量 | 计算后的需求量 |
| 可用/短缺 | 可用数量或短缺提示 |
| 状态 | ✓ 满足 或 ✗ 短缺 |
| 当日缺料数量 | 短缺数量 |
| 最迟到货日期 | (预留字段) |

## 💡 使用说明

### 单物料查询
1. 在"客户物料编码"输入框输入编码，点击"查询物料"
2. 系统自动填入物料ID，可选输入需求数量
3. 点击"分析需求"查看树形结果

### 批量上传
1. 准备包含客户物料编码和需求数量的Excel文件
2. 点击"选择文件"上传
3. 点击"生成分析"，系统处理后自动下载结果文件

### 模板功能
- **加载模板**：预览模板文件格式
- **下载模板**：下载标准模板文件

## 🔒 注意事项

- 数据库连接使用GBK编码，确保中文正常显示
- 期初数量仅查询2019年数据，可根据需要修改SQL
- 系统会自动排除仓ID为208的库存
- 进料检验类型为10，完工检验类型为29
- 上传文件大小限制为50MB

## 🐛 常见问题

### Q: 数据库连接失败
A: 检查数据库配置是否正确，确保网络可访问

### Q: Excel上传后没有结果
A: 确保Excel包含正确的列名，且数据不为空

### Q: 中文乱码
A: 系统已配置UTF-8编码，如仍有问题检查数据库编码设置

## 📄 许可证

[MIT License](LICENSE)

## 👥 贡献指南

欢迎提交Issue和Pull Request来改进项目。

## 📞 联系方式

如有问题，请联系项目维护者。

---

**版本：** 1.0.0  
**最后更新：** 2026年

# BOM Material Inventory Query System

## 📋 Project Overview

A Flask-based BOM (Bill of Materials) material inventory query system that displays multi-level BOM structures with inventory data and supports demand analysis. The system recursively shows the complete BOM tree, calculates inventory and inspection quantities at all levels, and analyzes material availability based on demand.

## ✨ Key Features

### 1. **Customer Material Code Query**
- Query internal material ID and drawing number by entering customer material code
- Supports display of multiple matching results

### 2. **Material Tree Query**
- Enter material ID to recursively display complete BOM tree structure
- Supports expand/collapse of BOM tree nodes
- Displays inventory, inbound/outbound, and inspection data
- Supports demand quantity input and material availability analysis
  - Green indicates sufficient stock
  - Red indicates shortage

### 3. **Batch Excel Upload & Analysis**
- Upload Excel file containing customer material codes and demand quantities
- System automatically queries complete BOM structures and inventory data
- Generates and automatically downloads Excel file with analysis results
- Supports template download and preview

### 4. **Data Display**
- Shows initial quantity, inbound, outbound, remaining inventory
- Displays incoming inspection and completion inspection data
- Calculates inspection-adjusted remaining and initial-inclusive remaining
- Tree-structured display by BOM level with expand/collapse support

## 🛠️ Tech Stack

### Backend
- **Python 3.6+**
- **Flask** - Web Framework
- **pymssql** - SQL Server Database Connection
- **openpyxl** - Excel File Processing
- **Werkzeug** - WSGI Utilities

### Frontend
- HTML5/CSS3
- JavaScript (Vanilla)
- SheetJS (XLSX) - Excel Preview

## 🔧 Installation & Configuration

### 1. Clone Repository

```bash
git clone [https://github.com/yourusername/bom-inventory-query](https://github.com/zhsummersy/BOM-Material-Inventory-Query-System).git
cd bom-inventory-query
```

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Create Requirements File

Create `requirements.txt`:

```txt
Flask==2.3.3
pymssql==2.2.8
openpyxl==3.1.2
Werkzeug==2.3.7
```

### 4. Configure Database

Edit database configuration in `app.py`:

```python
DB_CONFIG = {
    'server': '',  # Database server address
    'user': '',          # Username
    'password': '',             # Password
    'database': '',         # Database name
    'port': ,                # Port
    'charset': 'GBK'             # Character encoding
}
```

### 5. Create Template Directory

```bash
mkdir -p static/file
```

Place template file `in.xlsx` in `static/file/` directory (template must contain "Customer Material Code" and "Demand Quantity" columns).

## 🚀 Running the Application

```bash
python app.py
```

Access: http://localhost:5000

## 📁 Project Structure

```
bom-inventory-query/
│
├── app.py                  # Main application
├── index.html              # Frontend page
├── requirements.txt        # Dependencies list
├── README.md               # Documentation
│
├── static/
│   └── file/
│       └── in.xlsx         # Template file
│
└── sql_logs/               # SQL log directory (auto-created)
    └── YYYY-MM-DD.txt      # Daily SQL logs
```

## 📊 Excel Template Format

Uploaded Excel files must contain two columns (column names can include keywords):

| Column Requirement | Keyword Examples |
|-------------------|------------------|
| Customer Material Code | "customer material code", "customer code", "cust code" |
| Demand Quantity | "demand quantity", "required qty", "demand qty" |

The system automatically identifies columns containing these keywords.

## 📝 Output Excel Description

Generated Excel file includes the following columns:

| Column | Description |
|--------|-------------|
| Customer Material Code | Original input customer code |
| Drawing Number | Material drawing number |
| Material ID | Internal material ID |
| Material Name | Material description |
| Unit Usage | BOM usage quantity |
| Initial Qty | Initial inventory (2019) |
| Inbound | Total inbound quantity |
| Outbound | Total outbound quantity |
| Remaining | Inbound - Outbound |
| Incoming Inspection | Incoming inspection quantity |
| Completion Inspection | Completion inspection quantity |
| Inspection Remaining | Incoming - Completion inspection |
| Total with Initial | Remaining + Initial |
| Required Qty | Calculated demand quantity |
| Available/Shortage | Available quantity or shortage indicator |
| Status | ✓ Satisfied or ✗ Shortage |
| Daily Shortage | Shortage quantity |
| Latest Arrival Date | (Reserved field) |

## 💡 Usage Guide

### Single Material Query
1. Enter customer material code in the input field, click "Query Material"
2. System automatically fills material ID, optionally input demand quantity
3. Click "Analyze Demand" to view tree-structured results

### Batch Upload
1. Prepare Excel file with customer material codes and demand quantities
2. Click "Choose File" to upload
3. Click "Generate Analysis" - system processes and automatically downloads result file

### Template Functions
- **Load Template**: Preview template file format
- **Download Template**: Download standard template file

## 🔒 Important Notes

- Database connection uses GBK encoding for proper Chinese character display
- Initial quantity only queries 2019 data (modify SQL as needed)
- System automatically excludes warehouse ID 208 from calculations
- Incoming inspection type: 10, Completion inspection type: 29
- Maximum file upload size: 50MB

## 🐛 Troubleshooting

### Q: Database connection fails
A: Check database configuration and network connectivity

### Q: No results after Excel upload
A: Ensure Excel contains correct column names and non-empty data

### Q: Chinese character encoding issues
A: System is configured with UTF-8 encoding; check database encoding if issues persist

## 🤝 Contributing

Issues and Pull Requests are welcome to improve the project.

## 📄 License

[MIT License](LICENSE)

---

**Version:** 1.0.0  
**Last Updated:** 2026
