# 测试资产使用说明

## 文件

- `sample_invoices.xlsx`：随机测试 Excel。
- `test_site/index.html`：本地 ERP 测试网站。
- `test_site/run_test_site.bat`：启动测试网站。

## 启动测试网站

双击：

```bat
test_site\run_test_site.bat
```

浏览器访问：

```text
http://127.0.0.1:8765
```

## 登录测试系统

默认账号：

```text
账号：test
密码：123456
```

也可以点击页面上的“注册新账号”创建本地测试账号。账号保存在浏览器 `localStorage`，只用于本机静态测试站。

## 在程序里测试

1. 打开 `ERPInvoiceLogisticsAuto.exe`。
2. 导入 `sample_invoices.xlsx`。
3. 按列测试：
   - 工作表选 `按列测试`
   - 发票号列选 `A  发票号`
   - 写入物流编号列选 `E  物流编号`
   - 开始行填 `2`
4. ERP 网址填 `http://127.0.0.1:8765`，点击“确认并打开网址”。
5. 在测试 ERP 页面登录。默认账号 `test`，密码 `123456`。
6. 选择页面位置：
   - 发票号输入框：点击页面里的“发票号”输入框
   - 查询按钮：点击“查询”按钮
   - 物流编号位置：点击“物流编号”输入框
7. 点击“开始获取并回写”。

如果自动选择位置不方便，也可以手动填：

```text
发票号输入框：#invoiceNo
查询按钮：#queryBtn
物流编号位置：#trackingNo
```

读取方式保持 `auto` 即可。
