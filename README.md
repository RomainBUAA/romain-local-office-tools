# romain-local-office-tools — 纯浏览器本地离线办公小工具合集（零上传）

> **100% 浏览器本地内存解析，文件绝不上传至任何服务器，支持断网（关 Wi-Fi / 飞行模式）运行。**

面向日常财务报销、行政汇总、运营对账、合同批处理与表格排错场景，提供四款免安装、开箱即用的浏览器端离线办公工具（及 14 篇中文高频痛点速查指南）：

---

## 一、在线 10 秒零安装试玩（支持断网验证）

| 工具 | 核心场景 | 支持格式 | 10 秒在线试玩入口 |
|---|---|---|---|
| **Tool 1：数电发票报销汇总工具** | 批量提取发票号码、开票日期、购销双方、金额、税额与价税合计，自动标红重复发票，一键导出报销表 | `.xml` / `.ofd` / `.pdf`（非扫描文本层） | 👉 https://tools.romain-ai.com/tools/invoice-excel/ |
| **Tool 2：Excel 清洗与公式报错排查工具** | 全工作表扫描 `#REF! / #N/A / #VALUE! / #DIV/0! / #NAME? / #NUM!` 错误定位与中文修复建议；一键清洗隐形空格（含 NBSP）、日期、手机号，按主键去重并合并多表 | `.xlsx` / `.xls` / `.csv` | 👉 https://tools.romain-ai.com/tools/excel-cleaner/ |
| **Tool 3：微信/支付宝/银行账单合并对账工具** | 本地解析微信/支付宝 CSV（含 GBK）与银行流水 XLSX，统一时间与收支正负、按流水号去重、关键词自动分类、标出异常大额，一键导出多 Sheet 标准对账表 | `.csv` / `.xlsx` | 👉 https://tools.romain-ai.com/tools/bill-reconcile/ |
| **Tool 4：PDF 本地批处理工具箱** | 纯浏览器本地批量合并、按页码/每 N 页拆分打包、中英文透明水印、文本层表格提取导出 Excel，零上传服务器 | `.pdf` | 👉 https://tools.romain-ai.com/tools/pdf-toolbox/ |

### 如何 10 秒亲自验证「真的不上传文件」？
1. 在浏览器打开上面任意工具链接并等待页面加载完成；
2. **拔掉网线或关闭电脑 Wi-Fi（彻底断网）**；
3. 拖入你的数电发票或 Excel/CSV 表格，点击解析与导出；
4. 断网状态下照样秒出汇总表与 `.xlsx/.csv` 下载文件，证明全部解析逻辑 100% 在本地浏览器内存完成，零网络传输。

---

## 二、数电发票本地解析核心字段规范（XML / OFD / PDF）

数电发票（全面数字化电子发票）本地提取时，推荐重点核对以下 10 项报销标准字段：

| 字段 | 说明 | 常见避坑点 |
|---|---|---|
| 发票号码 | 20 位数字（数电票）或 8 位数字（传统电票） | **报销查重唯一主键**，同一发票号重复出现必须标红阻断 |
| 开票日期 | 统一格式化为 `YYYY-MM-DD` | XML 与 PDF 文本层常见中文日期（`2026年12月28日`）需标准化 |
| 销方名称 / 税号 | 销售方企业全称与纳税人识别号 | 核对供应商抬头避免开错 |
| 购方名称 / 税号 | 购买方企业全称与纳税人识别号 | 公司报销必检项 |
| 金额（不含税） | 数值型，保留两位小数 | 切忌按字符串拼接求和 |
| 税额 | 数值型，免税票为 `0.00` | 需核验 `金额 + 税额 = 价税合计` |
| 价税合计 | 报销总金额 | 汇总后应与手工合计交叉核对 |
| 发票类型 / 来源格式 | `XML` / `OFD` / `PDF` | **边界说明**：纯拍照或扫描图片型 PDF 无文本层，需 OCR，本离线工具不上传云端因此仅支持含文本层的标准数电发票 |

---

## 三、常见 Excel 公式报错速查与修复对照表

| 报错类型 | 常见根因（人话） | 推荐修复顺序 |
|---|---|---|
| `#REF!` | 公式引用的行、列或工作表被删除，引用坐标失效 | **优先排查**：切忌盲目套 `IFERROR`，先核对被删源表或重写正确单元格区域 |
| `#DIV/0!` | 分母单元格为空、文本或 `0` | 检查分母源数据是否缺失，确认业务允许后再用 `IF(B2=0, 0, A2/B2)` |
| `#N/A` | `VLOOKUP` / `XLOOKUP` / `MATCH` 查无此项 | **90% 源于隐形空格或类型不一致**：清理前后空格、全角空格、不间断空格 `CHAR(160)` 并统一数字/文本格式 |
| `#VALUE!` | 算术运算中混入了带空格文本、中文单位或异常日期 | 先清洗文本空格与格式，再重算 |
| `#NAME?` | 函数名拼错、中文引号/逗号或引用了未定义名称 | 核对英文半角括号与函数拼写 |
| `#NUM!` | 数值溢出或无效数学运算（如负数开平方） | 检查公式边界输入 |

---

## 四、使用边界与隐私声明

- **零服务端架构**：本系列工具为纯前端静态页面（基于浏览器端 JS 解析，无后端接口、无账号体系、无文件内容上报）。
- **明确边界**：
  - 发票工具支持标准数电 `.xml`、`.ofd` 与含文本层 `.pdf`，**不支持纯扫描/拍照图片型 PDF**；
  - 表格工具支持常见 `.xlsx`、`.xls`、`.csv`，**不执行 VBA 宏、不破解加密受保护工作簿**；
- 建议先免费试跑自有样例（发票免费导出前 3 份，表格公式报错诊断 100% 免费、免费清洗导出前 50 行），确认符合自己格式需求后再按需使用完整版。

---

## 五、中文高频痛点速查指南（14 篇全离线实操）

| 分类 | 指南 | 一句话 | 链接 |
|---|---|---|---|
| 索引 | 全部 14 篇中文指南 | 一页找齐发票 / Excel / 账单 / PDF 四类离线做法 | https://tools.romain-ai.com/guides/index.html |
| 发票转 Excel | 数电发票 XML 批量转 Excel：离线汇总报销表并自动去重 | 本地离线解析、按 20 位发票号码自动去重、14 列报销表导出 | https://tools.romain-ai.com/guides/shudian-fapiao-xml-to-excel.html |
| 发票转 Excel | OFD 发票批量转 Excel：按发票号去重、离线导出报销表 | 20 位发票号码标重、价税合计双口径核对 | https://tools.romain-ai.com/guides/ofd-fapiao-batch-excel-dedup.html |
| 发票转 Excel | PDF 电子发票抽取字段转 Excel：离线、先判文本层 | 先判断有无文本层，再本地离线解析去重导出 | https://tools.romain-ai.com/guides/pdf-fapiao-extract-to-excel-offline.html |
| 发票转 Excel | 报销发票查重：按发票号码判重的 5 步离线做法 | 20 位发票号主键查重与双价税合计交叉验证 | https://tools.romain-ai.com/guides/fapiao-duplicate-check-reimbursement.html |
| Excel 排错 | Excel VLOOKUP 出现 #N/A 怎么办：三步定位与修复 | 空格/类型不一致/区域未锁定位与中文修复建议 | https://tools.romain-ai.com/guides/excel-vlookup-na-error-fix.html |
| Excel 排错 | Excel 公式报错大全：#REF! #DIV/0! #VALUE! #NAME? 修复顺序 | 全表扫描定位与安全修复顺序 | https://tools.romain-ai.com/guides/excel-formula-errors-div0-ref-value.html |
| Excel 排错 | Excel 清洗不可见空格、日期、手机号 | 清理全角/NBSP/零宽字符与格式统一 | https://tools.romain-ai.com/guides/excel-clean-invisible-spaces-phones-dates.html |
| Excel 排错 | Excel 多工作表合并去重：按表头对齐、保留来源表 | 多表按表头合并与联合主键去重 | https://tools.romain-ai.com/guides/excel-merge-multi-sheets-dedup-offline.html |
| 账单对账 | 微信与支付宝账单合并成 Excel：本地离线去重与分类汇总 | 统一字段、流水号去重与分类汇总 | https://tools.romain-ai.com/guides/wechat-alipay-bill-merge-excel.html |
| 账单对账 | 银行流水对账与去重：合并多账户流水、逐笔核对 | 多账户流水合并与主键差异核对 | https://tools.romain-ai.com/guides/bank-statement-reconcile-dedup-excel.html |
| 账单对账 | 月度财务审核离线做法：发票、账单、流水合并对账 | 三组数对平全离线做法 | https://tools.romain-ai.com/guides/finance-monthly-bill-audit-offline.html |
| PDF 离线处理 | PDF 合并拆分的在线工具都要上传？本地离线做法 | 断网也能用的按页拆分与合并 | https://tools.romain-ai.com/guides/pdf-merge-split-offline-no-upload.html |
| PDF 离线处理 | PDF 批量加水印（不上传、不挡签名） | 中英文水印、透明度与位置本地设置 | https://tools.romain-ai.com/guides/pdf-add-watermark-offline-batch.html |
| PDF 离线处理 | PDF 表格抽取到 Excel：本地离线、核对合计 | 先判文本层，按坐标对齐行列导出 Excel | https://tools.romain-ai.com/guides/pdf-extract-table-to-excel-offline.html |

---

## 六、相关链接

- 工具主站：https://tools.romain-ai.com/
- 数电发票本地汇总工具：https://tools.romain-ai.com/tools/invoice-excel/
- Excel 清洗与公式排错工具：https://tools.romain-ai.com/tools/excel-cleaner/
- 多渠道账单本地合并对账工具：https://tools.romain-ai.com/tools/bill-reconcile/
- PDF 本地合并拆分水印提表工具：https://tools.romain-ai.com/tools/pdf-toolbox/
- 14 篇中文离线办公指南库：https://tools.romain-ai.com/guides/index.html
- 开源协议：MIT License（说明文档与规范）
