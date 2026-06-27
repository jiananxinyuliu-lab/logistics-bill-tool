# 物流账单自动化处理工具

基于 Python 的物流账单批量处理工具，支持从 Excel 总表自动拆分各客户账单、计算加收费用、生成格式化财报。

## 功能

- 读取物流总表，自动识别所有客户
- 按客户拆分运费、综合费、中心异形件加收等数据
- 自动计算黑吉辽地区 6% 限量加收费用
- 生成带格式化的 Excel 账单（边框、对齐、日期格式）
- Tkinter 图形界面，一键批量处理
- 多线程运行，界面不卡顿

## 技术栈

| 分类 | 技术 |
|------|------|
| 数据处理 | Pandas、OpenPyXL |
| 界面 | Tkinter |
| 打包 | PyInstaller |

## 项目结构

```
├── table_organization.py   # 核心业务逻辑（BillManager 类）
├── frontend.py             # Tkinter 图形界面
├── new_table.py            # 优化后的处理模块
└── 物流账单自动处理工具.spec  # PyInstaller 打包配置
```

## 运行

```bash
python frontend.py
```

## 作者

大二在读，Python + Java 后端方向。
