# KM-202MD 物料标签打印

面向 **KM-202MD**（TSPL 热敏标签机）的物料标签生成与直打工具。  
用 Excel/CSV 填内容 → 生成 PDF 预览 + 可扫描的 TSPL 原生条码 → 写入 `/dev/usb/lp*` 打印。

物理纸张：**50×80mm** 竖向出纸，内容按横版（`TEXT/BARCODE` 旋转 90°）排版。

> 本仓库只包含程序与**脱敏示例模板**，不含真实客户/物料数据。

## 功能

- 表格驱动：一列 = 标签上一行，支持「名称：值」两列对齐
- 同时输出 `label.pdf`（预览）与 `label.tspl`（实际打印）
- 条码使用 TSPL 原生 `BARCODE`（避免 PDF→CUPS raster 导致无法扫描）
- 自动识别可用的 `/dev/usb/lp*` 设备

## 目录结构

```
printer/
├── README.md
├── requirements.txt
├── labels/
│   ├── generate_label.py   # 生成 PDF + TSPL
│   ├── print_label.sh      # 生成并发送到打印机
│   ├── settings.yaml       # 纸张 / 字体 / TSPL 参数
│   ├── label.xlsx          # 示例数据模板（可改）
│   ├── label.csv           # CSV 示例模板
│   ├── init_template.py    # 重新生成空白示例模板
│   └── output/             # 生成物（gitignore）
└── tspl-driver-extract/    # CUPS TSPL 驱动解压参考（可选）
```

真实业务数据请放在本地 `labels/label_业务名.xlsx`（该命名已在 `.gitignore` 中排除，不会上传）。

## 环境要求

- Linux（已验证于 Debian/Ubuntu 类系统）
- Python 3.10+
- 依赖见 `requirements.txt`
- 中文字体（默认文泉驿正黑）

```bash
sudo apt install fonts-wqy-zenhei
pip3 install -r requirements.txt
```

- 用户需在 `lp` 组，并能写 `/dev/usb/lp*`：

```bash
sudo usermod -aG lp $USER
# 重新登录后生效
ls -l /dev/usb/lp*
```

## 快速开始

```bash
cd labels

# 1）用示例模板，或复制后改业务数据（本地保留）
cp label.xlsx label_demo.xlsx
# 编辑 label_demo.xlsx

# 2）生成预览 + TSPL
python3 generate_label.py -d label_demo.xlsx

# 3）打印
DATA=label_demo.xlsx ./print_label.sh

# 指定设备（可选）
TSPL_DEVICE=/dev/usb/lp1 DATA=label_demo.xlsx ./print_label.sh
```

多份打印：把 `output/label.tspl` 末尾 `PRINT 1` 改成 `PRINT N` 后写入设备。

## 表格格式

A 列为行类型，**B 列起每一列 = 标签上的一行**：

| A列 | B列 | C列 | … |
|-----|-----|-----|---|
| 内容 | 物料标签 | 客户：示例客户有限公司 | … |
| 字号 | 13 | 9 | … |
| 加粗 | 是 | 否 | … |
| 对齐 | 居中 | 左 | … |

约定：

- 字段写成 `名称：值`（中文冒号），程序会左右两列对齐
- 条码列填 `BARCODE:编码` 或 `条码:编码`
- 增删列会自动增减标签行数

重新生成脱敏示例模板：

```bash
python3 generate_label.py --init
# 或
python3 init_template.py
```

## 常用 settings.yaml 参数

| 参数 | 含义 |
|------|------|
| `label.feed_width_mm` / `feed_height_mm` | 出纸尺寸（默认 50×80） |
| `style.line_spacing_mm` | 行距（行多时可改为 `4.0`） |
| `tspl.landscape_stack_top_mm` | 内容起始位置（越大越靠上） |
| `tspl.barcode_above_gap_mm` | 条码与上方文字间距 |
| `tspl.barcode_text_row_gap_dots` | 条码与下方数字行间距 |
| `tspl.print_speed` / `print_density` | 速度与浓度（防拖墨可降速降浓） |
| `tspl.device` | 参考设备路径（脚本会自动探测） |

## 打印原理说明

| 路径 | 结果 |
|------|------|
| PDF → CUPS → 位图 | 布局可见，条码常糊、无法扫 |
| TSPL 原生 `BARCODE` | 打印机固件出条码，可扫 |

本项目默认走第二种：`print_label.sh` 直接把 `.tspl` 写到 USB 设备。

## 许可

内部工具；`tspl-driver-extract` 来自第三方 CUPS TSPL 驱动解压内容，仅作参考，请遵循其原项目许可。
