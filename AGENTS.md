# 项目维护笔记

## 项目概览

这是一个多平台招标/采购公告抓取项目，统一入口是根目录的 `run_all.py`。各平台 scraper 返回统一的 `list[dict]`，再由 `excel_export.py` 写入汇总 Excel。当前统一汇总工作簿固定包含 1-7 个平台 sheet。

当前 `run_all.py` 已注册平台 1、2、3、4、6、7；平台 5 铁建汇暂时处于注释状态。

## 常用命令

```powershell
python run_all.py --start-date 2026-05-15 --output 采购项目信息汇总.xlsx
python run_all.py --platform 6 --start-date 2026-05-15 --output 采购项目信息汇总_平台6.xlsx
python -m py_compile run_all.py excel_export.py scraper_common.py
```

如果不传 `--start-date`，`run_all.py` 会弹出 Tk 日期输入框。自动运行或远程排错时建议显式传入日期，避免流程卡住。

## 统一过滤规则

统一过滤集中在 `scraper_common.py`：

- `DATE_FILTER` 是默认起始日期，目前为 `2026-05-15`。
- 标题过滤遵循“排除词优先，再看物资纳入词/采购意图”的规则。
- `EXCLUDE_KEYWORDS` 命中工程、安装、施工、建设、改造、维修、服务、租赁、培训等非物资类关键词时应排除。
- `INCLUDE_KEYWORDS` 命中物资、备品、配件、零件、五金、耗材、设备、材料、电气、电缆、阀门、仪表、轴承、密封、开关、电机、泵、钢材、劳保、灯具等物资类关键词时才纳入。
- 明细行还会通过 `is_non_material_detail_name()` 做保守的行级过滤，避免工程/服务类明细混入。

维护过滤逻辑时，优先改 `scraper_common.py`，不要在各平台里复制一套不一致的关键词。

## 统一输出字段

`excel_export.py` 负责写 Excel。核心字段包括：

- 项目字段：`platform_no`、`platform_name`、`project_name`、`publish_time`、`deadline`、`contact_person`、`contact`
- 物资字段：`raw_seq`、`material_name`、`spec`、`quantity`、`unit`、`remark`、`extra_fields`
- 链接字段：`detail_url`

备注字段只应来自真实表头 `备注` / `备注说明`。单位字段只应来自 `单位` / `计量单位`。交货期、到货地点、使用单位、需求单位、物资编码等不要塞进备注或单位，保留在原始明细字段里，由导出逻辑放入 `extra_fields`。

## 平台注意事项

### 平台 3 国家电投

入口文件是 `3国家电投平台项目/scraper.py`，它是外层适配器，复用 `3国家电投平台项目/PythonProject` 内已有的详情提取逻辑。

维护原则：

- 不要随意重写 `scraper_utils.py` / `pdf_parser.py` 的核心解析算法。
- 进入列表应从首页 `https://ebid.espic.com.cn` 点击采购信息/采购公告，不应直接访问列表 URL。
- 平台可能出现弹窗、iframe、验证码或滑块；当前逻辑会尝试关闭弹窗、进入采购公告、处理验证码。
- 如果入口状态不对，应抛错停止，避免把脏页面解析成错误项目。
- 当前平台 3 在无明细时可能保留项目级空明细行，这是和平台 6/7 不同的历史兼容行为。

已知明细风险：

- PDF 续表、复杂表头、HTML/span 表头变体可能漏抓。
- 国家电投 PDF 可能带水印，`scraper_common.clean_material_value()` 已做部分清洗。

### 平台 6 冀中能源

入口文件是 `6冀中能源平台/scraper.py`。

维护原则：

- 直接使用采购公告列表页：`https://www.jzbidding.com/cms/jzny/webfile/zd20%3Djycggg/index.html`。
- 不要从首页模糊点击“更多”，页面上有多个栏目，容易进错入口。
- 明细优先解析 HTML 表格，再解析 PDF 附件。
- 支持动态表头和续表判断。
- 无物资明细时跳过，不写项目空行。
- 项目名称不要取到面包屑里的“当前位置/正文”等文本。

### 平台 7 中国有色

入口文件是 `7中国有色平台项目/scraper.py`。

维护原则：

- 先解析详情页 HTML 表格，再用 PDF 作为兜底。
- PDF 下载到 `7中国有色平台项目/pdfs` 仅作临时解析，正常流程会删除。
- 附件 URL `toolsDownload.html` 不是 PDF，应跳过。
- PDF 需要通过项目标题/key 过滤，避免把其他项目附件当成本项目明细。
- 已支持 PDF 续表，维护时不要破坏表头记忆逻辑。
- 无物资明细时跳过，不写项目空行。

### 平台 1/2

平台 1、2 的脚本在 `1_2scripts/` 下，属于较早期脚本接入统一入口。改动时先确认它们导出的 `scrape()` 返回是否仍符合统一行格式。

### 平台 4

平台 4 使用 Playwright 同步 API。它会设置日期并按关键词查询，最后通过统一过滤和字段映射输出。

## Excel 与文件占用

Windows 下如果汇总 Excel 正被打开，导出可能出现 `PermissionError`。排查时可以先关闭 Excel，或者用 `--output` 指定新的文件名。

## 浏览器与进程

部分平台使用 Selenium Edge。中断运行后可能残留 `msedge` / `msedgedriver` 进程，导致后续端口或窗口状态异常。排查长时间卡住、弹窗关闭失败、浏览器不响应时，先检查是否有残留浏览器进程。

## 修改建议

- 优先复用 `scraper_common.py` 的日期、标题、明细过滤和字段清洗工具。
- 新平台接入时提供 `scrape(start_date=...) -> list[dict]`，并让 `run_all.py` 统一调度。
- 不要把非备注字段写进 `remark`。
- 不要把没有物资明细的项目写入平台 6/7 的汇总。
- 修改爬虫后至少做一次 `py_compile`，能跑单平台时优先用 `--platform` 缩小验证范围。
