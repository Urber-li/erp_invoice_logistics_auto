# ERP 发票物流编号自动回写工具

下载地址https://github.com/Urber-li/erp_invoice_logistics_auto/releases/download/exe/ERPInvoiceLogisticsAuto.zip

这是一个用于批量处理发票物流编号的桌面自动化工具。程序可以读取 Excel 中的发票号，打开 ERP 网页，自动把发票号填入指定输入框，获取物流编号后再写回 Excel 对应位置。

项目位置：

```text
\erp_invoice_logistics_auto
```

已打包程序位置：

```text
\ERPInvoiceLogisticsAuto\ERPInvoiceLogisticsAuto.exe
```

> 注意：运行 exe 时需要保留整个 `ERPInvoiceLogisticsAuto` 文件夹，不要只单独复制 exe，因为浏览器运行文件在 `_internal` 目录中。

## 功能

- 导入 Excel 文件。
- 选择工作表。
- 支持按列处理：一行一张发票。
- 支持按行处理：一列一张发票。
- 输入 ERP 系统网址并自动打开浏览器。
- 用户可先在 ERP 页面登录。
- 支持点击网页元素自动选择：
  - 发票号输入框
  - 查询按钮
  - 物流编号结果位置
- 自动逐条查询发票号并写回物流编号。
- 支持跳过已有物流编号。
- 运行前自动备份 Excel。
- 支持打包为 Windows exe。
- 附带本地 ERP 测试网站和随机发票 Excel。

## 目录结构

```text
erp_invoice_logistics_auto
├─ gui_main.py                         # 桌面版入口
├─ main.py                             # 命令行版入口
├─ run_gui.bat                         # 运行桌面版
├─ run.bat                             # 运行命令行版
├─ install.bat                         # 安装依赖
├─ build_exe.bat                       # 打包 exe
├─ requirements.txt                    # Python 依赖
├─ config.yaml                         # 命令行版配置
├─ src\erp_invoice_logistics_auto       # 核心源码
├─ test_assets                         # 测试文件和测试网站
└─ logs                                # 运行日志
```

## 安装依赖

首次运行前，双击：

```bat
install.bat
```

安装脚本会完成：

- 创建 `.venv` 虚拟环境
- 安装 Python 依赖
- 安装 Playwright 浏览器

## 运行桌面版

双击：

```bat
run_gui.bat
```

也可以直接运行已打包 exe：

```text
C:\ERPInvoiceLogisticsAuto_dist\ERPInvoiceLogisticsAuto\ERPInvoiceLogisticsAuto.exe
```

## 桌面版使用流程

1. 点击“导入 Excel”，选择需要处理的 Excel 文件。
2. 选择工作表。
3. 选择处理方式：
   - 按列处理：发票号在某一列，物流编号写到另一列，同一行对应。
   - 按行处理：发票号在某一行，物流编号写到另一行，同一列对应。
4. 选择发票号所在列/行。
5. 选择物流编号写入列/行。
6. 输入 ERP 系统网址。
7. 点击“确认并打开网址”。
8. 在浏览器中登录 ERP。
9. 回到程序，依次点击：
   - “选择发票号输入框”
   - “选择查询按钮（可选）”
   - “选择物流编号位置”
10. 在 ERP 页面点击对应控件。
11. 点击“开始获取并回写”。

## 选择器说明

程序会尽量通过点击网页元素自动生成选择器。如果 ERP 页面比较复杂，也可以手动填写 CSS 选择器。

示例：

```text
input[name='invoiceNo']
input[placeholder*='发票']
button:has-text('查询')
td[data-field='trackingNo']
```

如果 ERP 输入发票号后按 Enter 就能查询，可以不选择查询按钮，并勾选“无查询按钮时按 Enter 查询”。

## Excel 处理方式

### 按列处理

适合这种表格：

| 发票号 | 订单号 | 物流编号 |
| --- | --- | --- |
| FP202606090001 | ORDER-001 | |
| FP202606090002 | ORDER-002 | |

设置方式：

```text
发票号列：A
写入物流编号列：C
开始行：2
```

### 按行处理

适合这种表格：

|  | B | C | D |
| --- | --- | --- | --- |
| 发票号 | FP001 | FP002 | FP003 |
| 物流编号 | | | |

设置方式：

```text
发票号行：1
写入物流编号行：2
开始列：B
```

## 本地测试网站

项目内置了一个模拟 ERP 系统的网站，包含登录、注册、退出登录、ERP 菜单和物流查询功能。

启动测试网站：

```bat
test_assets\test_site\run_test_site.bat
```

访问地址：

```text
http://127.0.0.1:8765
```

默认账号：

```text
账号：test
密码：123456
```

测试网站选择器：

```text
发票号输入框：#invoiceNo
查询按钮：#queryBtn
物流编号位置：#trackingNo
```

测试 Excel：

```text
test_assets\sample_invoices.xlsx
```

## 打包 exe

双击：

```bat
build_exe.bat
```

生成目录：

```text
C:\ERPInvoiceLogisticsAuto_dist\ERPInvoiceLogisticsAuto
```

可执行文件：

```text
C:\ERPInvoiceLogisticsAuto_dist\ERPInvoiceLogisticsAuto\ERPInvoiceLogisticsAuto.exe
```

如果需要把程序发给别人，请打包整个 `ERPInvoiceLogisticsAuto` 文件夹。

## 命令行版

命令行版仍然保留，适合固定 ERP 页面和固定 Excel 格式的场景。

先修改：

```text
config.yaml
```

然后双击：

```bat
run.bat
```

建议第一次测试时，把 `config.yaml` 里的：

```yaml
run:
  max_rows: 1
```

确认成功后再改回：

```yaml
run:
  max_rows: 0
```

## 注意事项

- 运行前请关闭要写入的 Excel 文件，否则保存可能失败。
- 程序默认会在原 Excel 同目录生成备份文件。
- 如果发票号有前导 0，请把 Excel 发票号列设置为文本格式。
- 每处理一条都会保存一次，中途中断后已成功写入的数据会保留。
- 如果 ERP 页面在跨域 iframe 中，点击选择器可能无法自动捕捉，需要手动填写选择器。
- 如果 ERP 查询结果加载较慢，可以适当调大 UI 中的“等待毫秒”。
- 日志和错误信息会显示在桌面程序下方日志框中。

## 常见问题

### 打不开 ERP 浏览器

先确认已经运行过：

```bat
install.bat
```

如果仍然失败，重新运行：

```bat
build_exe.bat
```

### Excel 保存失败

通常是因为 Excel 文件正在被 WPS 或 Excel 打开。关闭表格后重新运行。

### 查询到的是上一条物流编号

把“等待毫秒”调大，例如：

```text
1500
```

也可以重新选择物流编号结果位置，尽量点最终显示物流编号的输入框或单元格。

### 自动选择网页位置不准确

可以手动填写 CSS 选择器。测试网站可用：

```text
#invoiceNo
#queryBtn
#trackingNo
```

## 开发入口

桌面版入口：

```text
gui_main.py
```

核心模块：

```text
src\erp_invoice_logistics_auto\gui.py
src\erp_invoice_logistics_auto\browser_worker.py
src\erp_invoice_logistics_auto\excel_batch.py
```
