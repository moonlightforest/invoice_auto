# invoice_auto

发票自动化处理项目。

程序会从固定文件夹中自动选择最新可用文件，不要求改名。

## 固定文件夹

- 淘宝导出数据：`D:\AI-Codex\invoice_auto\input\taobao_export`
- 税局官方模板：`D:\AI-Codex\invoice_auto\input\tax_template`
- 输出文件：`D:\AI-Codex\invoice_auto\output`
- 已处理文件备份：`D:\AI-Codex\invoice_auto\archive\已处理原始文件`

## 每日使用流程

1. 淘宝后台导出发票数据，csv 或 Excel 都可以。
2. 直接放入：
   `D:\AI-Codex\invoice_auto\input\taobao_export`
3. 文件名不用修改。
4. 税局下载官方批量导入模板。
5. 直接放入：
   `D:\AI-Codex\invoice_auto\input\tax_template`
6. 文件名不用修改。
7. 双击运行：
   `D:\AI-Codex\invoice_auto\run_invoice.bat`
8. 到 output 文件夹拿“税局可导入模板_日期.xlsx”上传税局。

## 下载收集箱监听

浏览器下载目录：`D:\00#收集箱`

启动监听：

```bat
D:\AI-Codex\invoice_auto\start_download_monitor.bat
```

已经设置为 Windows 登录后自动启动；如果没有运行，也可以手动双击上面的 bat。

监听启动后，新增的淘宝开票数据表格会自动移动到：

```text
D:\AI-Codex\invoice_auto\input\taobao_export
```

移动成功后，监听脚本会自动运行 `main.py`，在 output 文件夹生成税局可导入模板、异常订单和开票汇总。

停止监听：

```bat
D:\AI-Codex\invoice_auto\stop_download_monitor.bat
```

监听日志：

```text
D:\AI-Codex\invoice_auto\download_monitor.log
```

## Playwright 安全规则

Playwright 自动化默认使用可见浏览器运行，不使用 `headless=True`。

默认安全配置：

- 不绕过验证码、扫码、短信验证、实名验证。
- 遇到验证页面，暂停等待人工完成。
- 淘宝导出按钮最多点击 1 次。
- 120 秒内没有下载成功时，最多重试 1 次。
- 不无限刷新页面。
- 不并发打开多个淘宝或税局业务页面。
- 每一步操作之间随机等待 1 到 3 秒。
- 每 2 天定时任务启动时，应随机延迟 5 到 30 分钟。
- 税局上传成功后，必须停在确认开具前。
- 默认 `allow_final_issue: false`。
- 出现异常、验证码、登录失效、导入失败时，截图并退出。
- 所有操作写入 `automation/logs/`。

配置文件：

```text
D:\AI-Codex\invoice_auto\automation\safety_config.json
```

## 文件识别规则

淘宝导出数据支持 `.csv`、`.xlsx`、`.xls`。程序会优先选择文件名包含 `invoice_taxBureauInvoiceInfo` 的文件；如果有多个，选择修改时间最新的；如果没有关键词匹配，则选择文件夹里最新的 csv/xlsx/xls。

税局模板支持 `.xlsx`、`.xls`。程序会优先选择文件名包含“批量开票”“导入开票模板”“开票模板”的文件；如果有多个，选择修改时间最新的；如果没有关键词匹配，则选择文件夹里最新的 xlsx/xls。

程序会自动排除 `~$` 开头的 Excel 临时文件，以及 `.tmp`、`.crdownload`、`.part` 文件。

## 配置

配置文件：`D:\AI-Codex\invoice_auto\config.yaml`

```yaml
project_name: "办公用品"
tax_code: "1060401990000000000"
seller_bank: "1"
seller_bank_account: "1"
default_tax_rate: "0.01"
amount_tolerance: 0.01
```
