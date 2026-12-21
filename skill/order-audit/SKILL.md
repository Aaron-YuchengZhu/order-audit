---
name: order-audit
description: Audit optical lens orders from multiple customers via profiles by mapping product names across PO, internal task sheet (merge sheet) and PI/CI invoice, checking same product, quantity match and invoice price correctness. Use for 核价, 品名映射 or PI/PO/二维表 checks. Do not use to create invoices.
---

> 版本：2.7.2（运行前极简预检：`router.py` 启动即静默检查核心依赖，就绪零输出直接跑；核心依赖缺失才打印一句「当前环境暂无法执行核对，请联系管理员处理后重试。」并终止。**不检查、不提示 OCR**——普通核对只走 Excel/CSV，OCR 仅显式 `--preprocess` 时用，不打扰不懂技术的业务用户。skill 本体与 OCR 依赖拆包分发：企业版只发 skill 本体，OCR 依赖包由用户按需自放。）2.7.1 曾修泛化补丁：`filetokens.py` 的 HCT/HMC/PMC/EMI 正则去掉 `\b` 边界，中文品名紧邻膜层码如「高散HCT MR7」也能报出 PO 文件名 HCT 缺失（11 组定向用例全通过，28/泛化零漂移，32 状态分桶零漂移）。
>
> 2.7.0：光度写反纯 missing_extra 早退修复、Base 弯度数量档位核对、PO 文件名技术 token 核对；详见 CHANGELOG。
>
> 2.6.6：报告箭头化、位置区域化、对外措辞统一；详见 CHANGELOG。
>
> 2.6.3（双区矩阵逐格对照 + 箭头报位：① 新增 `parse_sph_cyl_matrix`——PO 的 SPH(行)×CYL(列) 矩阵（×100 整数、SUB 行、`(-/+)`/`(+/-)` 双区标记），与 parse_po_matrix 并存；② 二维表按 marker 建归一化 cell_map（双区 K 行头取绝对值按区加符号），PO 与二维表两侧矩阵都解析成功时逐格比对共有坐标，数量不等出硬 finding、单侧缺失只记 notes 弱证据；③ 报位统一箭头法 `格：sph=X cyl=Y：应为→实为`（≤8 格超出计数）——2611388 的 E9（sph=-0.50 cyl=-1.25：10→5）与 2611392 的 J18（30→15）、2611122 的 G19（26→50）、2611362 的 J29（10→50）全部定位到格且差值与总量/内部差精确吻合；小计方向反转文案（2.6.2）保持不动。28 单 28/28 零 diff、32 单 Issues 集合零漂移（3 单各新增 1 条真实格差箭头行）、泛化 24 单零 diff）
>
> 2.6.2（精度提升：① 直径应为值收敛单值——对照表为 65/70/75 系列口径时，优先取同 sheet 冲突另一派品名直径段定单一应为值，其次取客户PO 品名直径段，都缺保留集合并加「需人工确认本单直径」提示，收敛后实为即应得的直径段剔除不报；② 填位数量差定位到 SPH/CYL 具体格——单光矩阵读 K 列行头，差异明细格标签形如 `J18(SPH-2.75/CYL0.00)=15`（≤8 格全列、超出计数）；③ 报错方向修正——PO 合计确认时「小计实为X应为Y」反转为「明细合计实为Y应为X（原因：小计与来源合计一致）」，PI 合计或缺失保持原文案；2611392/2611388 验收通过，28 单零漂移、32 单 Issues 集合零漂移（3 单文本按需求变化）、泛化 24 单零漂移）
>
> 2.6.1（改数漏检修复：① fallback 分支（单二维表+单 PI 数量不符）不再绕过品名判定——判定段抽成公共函数 `_product_checks` 两条路径共用，并补数量硬 finding 写入 steps，报告不再全绿；② classify 新增 HKO 命名惯例识别（MXZ-单号+正负片后缀→PO_RAW 0.6），非 CONANT 客户原始订单不再被整文件丢弃；③ 品名四类判定的字段提取正则补「材质码」，材质 MR-8→MR-10 改动进报告；改数包 2611388 五项改动全部现形、2611392 补出材质行，28/32 与泛化 25 单逐单零漂移）
>
> 2.6.0（全 Python 迁移收口：PowerShell 路线退役——`app/scripts/*.ps1` 与 `run*.ps1/.cmd` 全部移入 `archive/deprecated/scripts/`，交付包不含任何 .ps1 运行依赖；统一入口 `app/router.py` 两路皆 Python——standard 路 `python/standard_audit.py`（standard-audit.ps1 786 行全量移植，与 ps1 双引擎在同样例 Summary 八项/Issues/Matches 逐项一致）、legacy 路 `python/run_audit.py`；Python 3.8+ 零 pip（`python/_vendor/` 随包），无 Excel COM、无 pwsh；全新目录解压 bootstrap --doctor 4/4，28/32 硬门槛 Issues 1/12 逐字节零漂移）
>
> 2.5.5（阶段 3 保真度补丁：镜像区位置列补文件名前缀、3.3/3.4 证据文案与 legacy 逐字节对齐、PO/PI 合计来源差异按 legacy 口径出条；28/32 逐字节零漂移，legacy 双门槛 1/12 复跑通过）
> 2.5.4（全 Python 迁移·阶段 3：三条 legacy 独有光度规则进 Python 线——3.2 PO 极性→镜像侧别（po_polarity：PO 全负=minus 片数应填左臂/全正=plus 填右臂，混合/无矩阵不硬判，实况 HKO PO 是 SPH 负×CYL 正交叉 mixed 不触发）；3.3 光度列符号异常（check_header_gradient 负→0→正梯度校验，默认镜像模板抑制，--strict-power-layout 审计所有表头并记入 manifest）；3.4 小计与明细光度错位（同列小计有值明细空+明细有值小计空，legacy 同文案同位置）。28/32 报告与 legacy 基线逐字节一致（正常数据零误报），构造副本三条规则验收全过，legacy 双门槛零漂移）
>
> 2.5.3（全 Python 迁移·阶段 2：数量/价格勾稽进 Python 线——新增 `qtycheck.py` 完整移植 legacy Get-SheetQty 三重校验（SUB 小计行/数量标签/明细矩阵逐列求和，含 5000 单列上限与镜像对配对）+ 双光矩阵 PO 逐格（ADD/Base 编码 202→200）+ Describe 数量文案正则；价格勾稽换 Convert-Num 数字解析（逗号小数 `2,50`）并出「PI发票金额实为X应为Y」硬判定；订单号回退二维表所在子文件夹名。32 单 12 行与 legacy 基线逐字节一致（含 4 条数量 issue），28 单逐字节一致，泛化 LA-722 金额 800/4665.5 复现，双门槛零漂移）
>
> 2.5.2（全 Python 迁移·阶段 1：品名映射体系进 Python 线——新增 `namecheck.py` 完整移植 legacy 六级匹配内核（精确/归一化/别名/去光度段/签名/相似度）与品名四类判定（品名复核/二维表品名/品名未核对/品名近似），有对照表时取代 fivestep 品名软判定；报告新增 ShortLoc 位置缩写（对照表/PO/PI发票/合并二维表 + sheet 名去「#」+ 超长截断）与 legacy 订单分桶 R2（硬问题行→有问题；软问题/待甄别/近似映射→需确认，缺资料附注）；待甄别只计数不渲染。28 单报告行与 legacy 逐字段一致，32 单 8 条品名 issue 逐单对齐，双门槛零漂移）
>
> 2.5.1（全 Python 迁移·阶段 0：Python 线补齐基线机制四规则——①文件基准比对（首次建基准，删除/SHA256 变化出「文件变动」，新增只记说明；`--baseline`/`--accept-baseline`）②对照表基准（换表跳过，`--accept-mapping-baseline`）③同一订单多张发票（单据重复）④缺 PI 豁免（无 PI 单不报价格错，软文案「缺 PI/CI 发票，数量和金额未核；请补发票或确认本单不出 PI」）。四类软问题挂 steps「需确认」进核对报告，两线同口径。28/32 硬门槛零漂移，光度符号篡改双机制检出（实时矩阵+基线））
>
> 2.5.0（结构性升级。① 光度矩阵实时核对：解析客户采购单 PO 的 SPH/CYL 光度矩阵（×100 整数）与二维表矩阵，逐项比对符号翻转，检出「列头 -2.00→+2.00」这类多版未修的篡改，不再只靠 baseline 哈希；② 统一入口 `app/router.py` 自动选路：标准表/规整 HKO 批量走 legacy、有原始 PO 的走 Python，两路都只交付同一份 6 列单页 `核对报告.xlsx`；③ 问题文案直观化：直径写「75→70」、缺失写「MR-8缺失/UV++缺失」、光度写「符号翻转：-2.00→+2.00」。继承 2.4.x 五步判定与报告规范；HKO 28/32 legacy 硬门槛零漂移）

# 订单三方核查（PO / 二维表 / 发票）

对同一订单的三份单据做核对：客户 PO、内部合并二维表、PI/CI 发票。只回答三件事——**是不是同一个产品、二维表数量是否等于来源单据、发票金额算得对不对**。

标准表是**可选中间层**，不强制、不替代默认流程。需要从已填写的标准表 D 页核对 PI 时，使用 `python/standard_audit.py`，见 [standard-table](references/standard-table.md)。

## 执行路线

**统一入口 = `app/router.py`（2.6.0，全 Python）**：按输入自动选路，两路都只交付同一份 6 列单页 `核对报告.xlsx`。

```bash
python app/router.py <订单包目录> -o <输出目录> [--mapping 对照表.xlsx]
```

选路规则：① 已填写标准表 → `python/standard_audit.py`（标准表 D 页 vs PI）；② 规整 HKO 批量（≥2 张合并二维表）→ `python/run_audit.py`（需 `--mapping` 指向客户品名对照表）；③ 有原始 PO 的单包 → `python/run_audit.py`。两路结果都转成同格式交付到 `out/` 根，交付位置统一。

旧入口 `run_audit.py <目录>` 仍可用（强制 legacy 判定线），默认输出 `核对报告.xlsx`，`--keep-intermediate` 才保留中间表。PowerShell 两条路线已于 2.6.0 退役，脚本存档在 `archive/deprecated/scripts/`（仅供考古，不再参与运行）；HKO 28/32 硬门槛回归由 Python 线承担。

基线机制（2.5.1 起 Python 线同口径）：首次运行在输出目录建 `audit_baseline.json`（逐文件 SHA256），此后每次比对——文件删除/SHA 变化出「文件变动」（需确认，带文件名+前后哈希），新增文件只记说明不计异常；确认改动预期后 `--accept-baseline` 重建。`--mapping <对照表>` 显式指定品名对照表并启用对照表基准比对（换表自动跳过，`--accept-mapping-baseline` 重建；默认指纹文件与 legacy 共用 `app/mapping.baseline.sha256`，测试可用 `--mapping-baseline <path>` 隔离）。同一订单多张 PI →「单据重复」；无 PI 单 → 不报价格错，报「缺 PI/CI 发票，数量和金额未核；请补发票或确认本单不出 PI」。

### Python 核对路线（统一入口）

读一个订单包目录（原始客户 PO + 二维表 + PI + 对照表），三段链式核对：

| 段 | 核对 | 说明 |
|---|---|---|
| A | 客户 PO → 二维表 | 按 Shipment 分组做数量指纹（一份 PO 多分单时按数量找对应组）；PO 是脏件/截图/矩阵时**不硬猜**，标「需人工核对」并附备注/图片线索，或跑 `--preprocess` OCR |
| B | 二维表 → PI | 分层对齐：一对一数量精确 + 剩余聚合，差额 0 即通过；逐行小计与票面合计核对（容差 0.02） |
| C | PO → PI | 前两跳的传递结果，A+B 通过即隐含通过，暂不单独执行 |

三段各自独立出状态（见 `audit_result.json` 的 `stages` 与中间表的「核对链」区），A 挂但 B 过能一眼分清是转单错还是出票错。

**PL（装箱单）不再顶替 PI**：没有正式 PI/CI 时价格不核对，PL 直接忽略。
原始 PO 读不了时才用业务员转写的 PO.C 兜底，结果明确标注「业务转写 PO.C，非原始 PO」。
输入契约见 [regular-doc-format](references/regular-doc-format.md)。脏输入（PDF/图片/截图）
先走**文档处理层**规整成 PO 行再核对，见 [document-processing](references/document-processing.md)：
PDF 文本层优先、无文本层才 OCR；OCR 按坐标还原行；微信聊天截图只作规格补充，不产出 PO 行。

**环境自检（业务电脑 workbuddy 用，零 pip）**：Excel 解析依赖随 skill 打包在 `python/_vendor/`，
无需安装、无需配 PYTHONPATH；只要一台装了 Python 3.8+ 的电脑即可。
OCR/PDF 依赖（RapidOCR + PyMuPDF，CPU 即可）为**独立包**，按下面「OCR 依赖安装」装到指定目录。
不装也能做 Excel 三方核对，只有 `--preprocess`（PDF/图片/截图规整）才需要。

**运行前预检（2.7.2，用户无感）**：经 `router.py` 入口核对时，启动即静默检查核心依赖——
就绪则零输出直接开跑；仅当核心依赖缺失才打印一句「当前环境暂无法执行核对，请联系管理员处理后重试。」并终止。
预检**不检查、不提示 OCR**：业务用户反复传包，只关心「现在能不能用」，不该被技术细节打扰。
管理员排查才用下面的 `bootstrap.py --doctor`（会打印 openpyxl/xlrd/OCR 全状态）。

```powershell
# 1) 检查环境（打印 openpyxl/xlrd/OCR 状态；缺依赖时给修复命令）
python python/bootstrap.py --doctor

# 2) 核对规整订单包（输出 audit_result.json + 核对中间表.xlsx）
python python/run_audit.py "C:\orders\EU" -o "C:\orders\输出\EU" --root "C:\orders"

# 3) 先跑文档处理层再核对（把包内 PDF/图片/截图规整成 PO 行）
python python/run_audit.py "C:\orders\GW000965 OPT-102" -o "C:\orders\输出\OPT102" --root "C:\orders" --preprocess

# 3b) 只单独规整文档（输出 规整文档/规整PO.csv + .json，业务可先人工过目）
python python/run_docproc.py "C:\orders\STAR-20" -o "C:\orders\输出\STAR20_规整"

# 4) 批量核对整个泛化集（同样支持 --preprocess）
python python/batch_audit.py "C:\orders\泛化测试集" -o "C:\orders\输出\批量" --preprocess
```

`核对中间表.xlsx` 是仿参考二维表格式的只读参考件（`--keep-intermediate` 才输出），**不修改原始二维表**。核对报告（两路统一出口）问题环节只写五个业务名称：直径归类/光度正负/二维表填位/数量金额/需确认；不显示旧编号、A/B 前缀或代码名。光度核对：`power_matrix.py` 解析客户 PO 的 SPH/CYL 矩阵（×100 整数）与二维表矩阵，检出符号翻转/标签异常，不硬判。
数量单位按原单不换算；价格核对「数量 + 每行小计 + 总价」，容差 0.02。
报错文本分两类：确定错误用「<对象><字段>实为「X」，应为「Y」」；缺资料/待确认类用「短句+动作」。问题文案直观化（2.5.0）：值不同写「直径 75→70」（前者应为、后者实为），缺失写「MR-8缺失/UV++缺失」，光度写「符号翻转：-2.00→+2.00」；不写「PI=xx/二维表=未写」这类内部字段名。报告列顺序为先「应为」后「实为」。客户要求/图片备注/降级备注一律写「客户要求/图片备注需人工查看；请人工查看备注图片后确认」，不得写成文件变动。内部类型映射见 `references/error-types.json`。
文档处理层的 OCR 能力边界：能认文字，但**矩阵光度表的行列关系**无法可靠还原（有二维表时优先用二维表核对，不必依赖 OCR）；无二维表的矩阵订单仍需规整模板或人工确认。

### OCR 依赖安装（可选，仅 --preprocess 需要）

OCR 依赖不随核心 skill 打包（体积大、且编译型包与 Python 小版本绑定）。装一次即可，所有入口通用：

```powershell
# 1) 把 ocr-deps-vX.Y.Z.zip 解压到某个固定目录，例如 C:\order-audit\ocr-deps
#    该目录下应能看到 numpy / cv2 / onnxruntime / rapidocr_onnxruntime / pymupdf 等文件夹

# 2) 告诉 skill 去哪找（会话级，或永久写进用户环境变量）
$env:ORDER_AUDIT_OCR_HOME = "C:\order-audit\ocr-deps"

# 3) 自检：应显示 [OCR] 4/4 可用
python python/bootstrap.py --doctor
```

**版本匹配**：OCR 包里的 numpy/onnxruntime/cv2 是编译型，按目标电脑的 Python 版本准备（当前包为 Python 3.13 / Windows 64 位）。换 Python 版本就重新解压对应版本的 OCR 包。设好环境变量后 `--preprocess` / `run_docproc.py` 即可用。

### 标准表路线（Python）

统一入口：`python/standard_audit.py`（2.6.0 起为 standard-audit.ps1 的全量 Python 移植，双引擎已逐项对齐）。

```bash
# 标准表 D 页 vs PI
python python/standard_audit.py "C:\orders\标准表.xlsx" -pi "C:\orders\PI.xlsx" -o "C:\orders\输出\标准表\standard_audit.json"

# router 自动选路（包内有标准表即走此路）
python router.py "C:\orders\EU" -o "C:\orders\输出"
```

## 运行纪律（优先级最高）

1. **每次必须现场重跑** `python/python/run_audit.py`（或统一入口 `router.py`）。禁止复用上次的 JSON / 报告 / "上次已经核对过"。
2. 即使文件名、订单号、修改时间都没变也要重跑，只有内容 hash 能证明文件没动。
3. 回答必须报本次 **RunId**（`Meta.RunId`）。RunId = 输入文件哈希 + 对照表哈希 + 脚本版本 + **脚本自身 SHA256** + **判定开关**（`--strict-power-layout` 等），改脚本或改口径都必变；订单筛选参数只是筛选范围，不进哈希。
4. **基准默认绝不自动更新**：`audit_baseline.json`（文件）与 `mapping.baseline.sha256`（对照表）只有显式 `--accept-baseline` / `--accept-mapping-baseline` 才重建，且必须先经业务确认。
5. **不改业务原始文件**，只读原件、另存结果。
6. **缺文件要报，但「本来就没有 PI」不算缺件**：manifest 里没写 `PI` = 本单不出 PI，价格记 `未核对（本单无 PI）`；写了 `PI` 却找不到才算缺件。PO / 二维表缺失照报。

## 快速开始

```bash
# legacy 判定线：PO + 合并二维表 + PI（批量 ≥2 张二维表自动选此路）
python router.py "C:\orders\EU" -o "C:\orders\输出" --mapping "C:\orders\客户信息汇总（中英文对照）.xlsx"

# 标准表路线：标准表 D 页 + PI
python python/standard_audit.py "C:\orders\标准表.xlsx" -pi "C:\orders\PI.xlsx" -o "C:\orders\输出\标准表\standard_audit.json"
```

（`-pi` 省略时只校验标准表、不核对 PI。）

**最简单用法（用户给测试文件或文件夹 → 直接出报告）**：把要核的 PO / 二维表 / PI 放进一个文件夹，然后
```bash
python router.py "C:\orders\这一批" -o "C:\orders\输出"
```
即可在该目录下得到 `核对报告.xlsx`（一页：运行情况 + 问题清单），无需手工分步。输入既可以是单文件所在目录，也可以是含多单的文件夹；缺对照表时本单品名记「待确认」，不影响其余核对。

批跑脚本属于工作区运维工具，不随本 skill 包发布；skill 包核心是统一入口 `router.py` 与两路引擎 `run_audit.py` / `standard_audit.py`（报告生成已内置，无需单独脚本）。

常用参数（`run_audit.py`）：`<目录>` 数据目录（含子目录自动递归）、`--mapping` 对照表、`--u8-mapping` + `--customer-code` 无专属对照表时用 U8 总表、`-o` 输出目录。
**默认不传订单筛选参数**；确需限定订单段时才传，且结果里会写明「本次仅检查了哪些段，其余文件未纳入核对」。

## 输入

一个目录 + 三类文件 + 一份品名对照表（`客户信息汇总（中英文对照）.xlsx`，文件名可不同，靠表头识别）。订单号默认 `<客户码2-8位>-<产品线2-4位>-<5-9位数字>`，三份文件靠订单号关联；`minus` / `plus` 只表示负片/正片区间，与价格无关。文件名不统一时**先写 manifest 再核对** → [manifest-guide](references/manifest-guide.md)。

PO 模板：SPH/CYL 矩阵型（行 SPH、列 CYL、底部 `SUB` 合计）、Diameter/Base/Order QTY 明细型（底部 `TOTAL`）、双光 BASE×ADD 矩阵型（表头 `ADD/Base + 202/402/602/802`）、CSV/EDI 列表型 → [quantity-matrix](references/quantity-matrix.md)、[csv-formats](references/csv-formats.md)。

## 判定口径（细则见 references）

- **品名**：精确 → 归一化 → 别名归一 → 去光度段 → 扩展签名 → 4 段签名 → 相似度。前 6 档算「已映射」，相似度档算「近似映射」（待确认）；无对照表/U8 记「未核对」。四方不一致报「品名复核」，只有二维表被改报「二维表品名」。→ [name-mapping](references/name-mapping.md)
- **数量**：老路线唯一跨单据比对是「二维表合计 vs 来源单据（有 PO 用 PO）」。二维表内部小计 vs 明细不等 → 不一致；双光矩阵**逐格**比对；「每套数量」辅助页按品名+数量去重，不累加。另含两项独立语义检查：`光度列符号异常`、`小计与明细光度错位`。HKO 历史镜像模板默认只在有跨列错位证据时升级；全表头审计可显式传 `--strict-power-layout`。→ [quantity-matrix](references/quantity-matrix.md)
- **Base（弯度）明细**：PO 的 `Diameter | Base | Order QTY` 与二维表 `Base | 数量` 按数量档位比较；Base 个位为 PO 编码位，统一抹除（501→500、707→700、59→50、1→0）。同数量档位 Base 不同 → 硬判定「Base（数量N）：应为 → 实为」，区域 `合并二维表 Base区`。→ [quantity-matrix](references/quantity-matrix.md)
- **PO 文件名技术 token**：UV++/UV400/HCT/PMC/EMI/MR-8 等高置信 token 参与核对；只有在二维表同直径品名格出现「有的写、有的不写」的冲突时才启用，避免把历史文件名 `UV` 简写误报。报告保留原文 `UV++`，区域 `客户PO文件名`。→ [name-mapping](references/name-mapping.md)
- **价格**：legacy 线 `run_audit.py` 会收取发票中的折扣、运费、税等“有金额、无数量、无单价”的调整行，按 `Σ行金额 + Σ调整 ≈ 票面总额` 勾稽，容差 `0.02`；折扣/调整行不参与单行“数量×单价”自检。标准表路线 `standard_audit.py` 同样核对 PI 内部算术，但不做标准表与 PI 的逐项单价比对。结论只用 `一致 / 待确认 / 不一致 / 无法核价 / 未核对`。
- **待甄别**不计入异常，只在「待甄别」小节列出。

## 输出

**对话窗口**：贴 `audit_summary.md` 的三段式（结论 / 每单一行需处理 / 请你反馈），再给 Excel。

- 报告「问题」列箭头化、`问题文件名`列区域化；D/E 列（应为/实为）保持原值。
- 第一段一句话结论（`共 N 单：X 通过 / Y 需处理 / Z 待确认`），第二段每单一行、只写最关键证据；硬错误用「实为X，应为Y」，软问题用短句+动作，第三段一行指引。
- 数量类异常固定三段式：第一句说明双光矩阵几格差几副或内部小计与明细不等；第二句最多 3 条按差额降序，每条也用「实为X，应为Y」（如「0.00 列小计实为「247」，应为「19」（J32）」）；第三句「需人工复核后重测；复核位置见问题文件名处」。完整格子清单进 Excel 证据页。
- 每条都能定位到 **文件 → 工作表 → 行/列/单元格**；品名异常给四方位置（对照表行/列、PO、PI、二维表）。
- 结尾固定「反馈引导 + 确认清单」（三段式，聊天窗口没有真勾选 UI，不要假装有）：
  1. 要补材料的订单 + 补什么；
  2. 需确认的订单，无异议回复「确认无误」，需改直接说明；
  3. 确认清单表（`# | 订单号 | 结论 | 处理选择：确认无误 / 需改单 / 需补材料`），业务复制编号回一句即可。

**Excel 1 页**（`run_audit.py` / `standard_audit.py` 内置报告生成）：R1 标题，R2 运行情况（共 N 单 / 有问题 N 单 / 需确认 N 单（其中缺资料 N 单）），紧接着问题清单，列＝订单号 / 问题环节 / 问题 / 应为 / 实为 / 问题文件名。问题环节只写五个业务名称（直径归类/光度正负/二维表填位/数量金额/需确认），不写旧编号、A/B 前缀或代码名；硬错误用「实为X，应为Y」，软问题用短句+动作。长文本自动换行，行高自适应。→ [report-output](references/report-output.md)

## 边界

- 只看单据，不做账务判断、不替业务改数；待确认项必须人工确认后才能对外开票。
- 缺对照表 / U8 码时品名记「未核对」并列入「请补充材料」，不要硬猜。
- HKO 老批次 17 单 / 28 单是零差异硬门槛：任何改动都不得让这两批结论变化。

## 参考文档

| 文档 | 什么时候看 |
|---|---|
| [audit-workflow](references/audit-workflow.md) | 全流程、目录约定、批跑与 A/B、验收清单 |
| [quantity-matrix](references/quantity-matrix.md) | 数量矩阵/双光 BASE×ADD/每套数量去重/三段式提示 |
| [name-mapping](references/name-mapping.md) | 品名分级匹配、别名表、证据链、U8、待甄别 |
| [csv-formats](references/csv-formats.md) | CSV/EDI 分隔符、编码、引号、数字标点、多份 PO 合并 |
| [manifest-guide](references/manifest-guide.md) | manifest 字段、PoKey 拆单、PI 豁免、订单段筛选 |
| [baseline](references/baseline.md) | 文件基准/对照表基准、--accept-* 纪律、文件变动 |
| [report-output](references/report-output.md) | 1 页结构（运行情况+问题清单）、业务员核对流程分组、应为/实际、位置简称、换行自适应、摘要模板、对话交付 |
| [standard-table](references/standard-table.md) | 可选标准表入口、D 页最低字段、数量口径与 PI 核验限制 |

## 关键坑

- 运行环境为 **Python 3.8+ 零 pip**：openpyxl/xlrd 等依赖随 skill 打包在 `python/_vendor/`，无 Excel COM、无 pwsh 依赖；OCR 依赖为独立包（见上文安装节）。
- 独立入口脚本（`standard_audit.py`、`router.py`）头部需 `try: import _bootstrap_path` 才能找到 `_vendor`；直接用系统 Python 跑会报 openpyxl 导入失败。
- 数字解析统一走 Convert-Num 口径：西语千分位/逗号小数（`2,50`→2.5），勿用 float() 直转。
- legacy 28 单 / 32 单是逐字节零差异硬门槛：任何判定口径改动后必须复跑两批，Issues 集合逐单一致才允许提交。
