# Container Packing Planner 集装箱装箱规划

A standalone web tool for planning how cartons and palletized goods fit into
shipping containers, with instant 3D packing plans and safety checks. When
one container fills up, planning automatically continues into the next
container until the whole packing list is loaded.

一个独立的网页工具，用于规划纸箱和托盘货物如何装入集装箱，
即时生成 3D 装箱方案并做安全检查。一个集装箱装满后，
会自动继续规划下一个集装箱，直到整张装箱单全部装完。

## Features 功能

- **Container selection 柜型选择** — 20GP / 40GP / 40HQ / 45HQ presets
  (internal dimensions, door opening, max payload) or custom dimensions.
  预设柜型（含内尺寸、柜门尺寸、最大载重）或自定义尺寸。
- **Cargo entry 货物录入** — cartons and pallets with size (cm), quantity,
  unit gross weight (kg), max top load and rotation option; add/edit/delete
  rows. A starter example load is included and can be edited or cleared.
  纸箱与托盘：尺寸（cm）、数量、单箱毛重（kg）、最大承重、是否可旋转；
  可增删改，内置示例货物可编辑或清空。
- **Multi-container planning 多柜规划** — the whole cargo list loads across
  as many containers of the chosen type as needed: container 1 fills first,
  leftover units continue into container 2, 3, … until everything is packed.
  A banner states how many containers are needed with shipment totals, and
  container tabs (#1, #2, … with unit count and utilisation %) switch the 3D
  view, legend, statistics and checks per container. Cargo rows show packed
  badges across all containers (e.g. 1500/1500). **Max containers** in
  Packing rules (default 20) caps the plan; units left over at the limit, and
  units that can never fit the chosen container type (door / oversize /
  single unit over payload), are reported as not packed in any container
  with the reason.
  整批货物会按所选柜型依次装入多个集装箱：第 1 柜装满后，
  剩余货物自动进入第 2、3…柜，直到全部装完。顶部横幅显示所需柜数与
  整批合计；集装箱标签页（#1、#2…，含件数与利用率）可切换查看每柜的
  3D 方案、图例、统计与检查。货物行显示跨柜已装徽章（如 1500/1500）。
  装箱规则中的**最多集装箱数**（默认 20）限制规划柜数；达到上限后
  剩余的货物，以及永远装不进所选柜型的货物（柜门/超尺寸/单件超重），
  会列明原因并报告为未装入任何集装箱。
- **Same item name together 同品名货物集中装载** — cartons/units sharing
  the same item name (case and extra spaces ignored, including the same
  name on several packing-list lines) load together as one consecutive
  block. A container is **not** limited to a single item name: after one
  name finishes, the balance space continues loading the next item name
  in the same container — whole if it fits, otherwise part of it loads
  there and its remainder loads first in the next container. So splits
  are always consecutive and at most one name continues across a
  container boundary. Example: three item names of 300 cartons each
  (60×40×40) in a 40HQ pack into 2 containers, not 3 single-name
  containers. The **Keep same item name together 同品名货物集中装载**
  toggle in Packing rules (on by default, remembered) can be turned off
  for maximum fill ignoring item names. The banner, the "Same item
  together" check and the Excel/PDF exports state the rule and name any
  item continuing into the next container.
  同品名的货物（忽略大小写与多余空格，包括装箱单中多行同品名）
  作为一整组连续装载。一个集装箱**不限于**只装一种品名：
  一种品名装完后，剩余空间继续在同一集装箱装入下一种品名货物——
  能整组装下则整组装入，否则先装入一部分，
  剩余部分在下一个集装箱优先装入。因此分装始终是连续的，
  且最多只有一种品名跨柜延续。例如三种品名各 300 箱（60×40×40）
  装 40HQ 只需 2 个集装箱，而不是 3 个单品名集装箱。
  装箱规则中的**同品名货物集中装载**开关（默认开启，自动记忆）
  可关闭，改为忽略品名按最大装载率装箱。
  横幅、「同品名集中」检查以及 Excel/PDF 导出都会说明该规则，
  并列明任何延续到下一个集装箱的品名。
- **3D packing plan 3D 装箱方案** — multi-strategy bin packing rendered with
  Three.js (orbit, Top/Side/Door views, walls and X-ray toggles). The packer
  respects door clearance, payload limit, minimum base support (65%) and
  per-unit top-load limits. Unpacked units are listed with reasons;
  utilisation % and centre of gravity are reported.
  多策略装箱算法 + Three.js 3D 显示（旋转、俯视/侧视/柜门视角、柜壁与透视开关），
  遵守柜门通过、载重、最小底部支撑（65%）和单件承重限制；
  未装入货物会列明原因，并显示体积利用率与重心。
- **Checks panel 检查面板** — per container: pass/warn/fail for door
  clearance, weight limit, base support, top load, same item together
  (names any item continuing into the next container after the balance
  space was filled) and completeness
  (completeness counts the whole shipment across all containers).
  每柜检查：柜门、重量、支撑、承重、同品名集中
  （列明填满剩余空间后延续到下一个集装箱的品名）、
  完整性六项通过/警告/不通过
  （完整性按全部集装箱的整批货物计算）。
- **Packing list upload 装箱单上传** — Excel (.xlsx) and CSV. Columns are
  auto-matched from English or Chinese headers, with cm/mm/m/inch and
  kg/g/lb/t unit detection, title/total-row skipping, and a preview where the
  column mapping, units and replace-vs-append can be corrected before loading.
  Legacy .xls files must be saved as .xlsx/CSV first.
  支持 Excel (.xlsx) 与 CSV；中英文表头自动匹配，自动识别
  cm/mm/m/inch 与 kg/g/lb/t 单位，跳过标题行与合计行，
  导入前可预览并修正列映射、单位和替换/追加方式。
  旧版 .xls 请先另存为 .xlsx 或 .csv。
- **Blank template 空白模板** — the header button
  "Packing list template 装箱单模板" downloads a blank bilingual packing
  list (.xlsx) whose headers match the upload.
  页眉按钮可下载空白双语装箱单模板（.xlsx），表头与上传格式一致。
- **Bilingual UI 双语界面** — EN / 中文 / EN+中文 toggle (bilingual by
  default, remembered in localStorage), applied to the UI and Excel export.
  The PDF load sheet is English-only because its built-in font cannot render
  Chinese.
  EN / 中文 / EN+中文 切换（默认双语，自动记忆），适用于界面与 Excel 导出；
  PDF 装箱单因字体限制仅提供英文。
- **Export 导出** — Excel workbook (Summary with per-container breakdown /
  Cargo with packed totals and per-container distribution / Placements with
  container number / Checks per container / Couriers) and a PDF load sheet
  covering every container, with a 3D snapshot of the selected container.
  Excel 工作簿（汇总含每柜明细/货物含已装合计与每柜分布/摆放含柜号/
  每柜检查/比价）与覆盖全部集装箱的 PDF 装箱单（附所选集装箱的 3D 截图）。
- **Courier comparison 快递/货代比价** — enter quotes you received
  (carrier, price, transit days); pricing uses the whole shipment totals
  across all containers. The tool ranks cheapest/fastest and shows
  cost per CBM and per chargeable kg
  (chargeable kg = max(actual kg, CBM × 167)). No live rates are fetched.
  填入收到的报价（承运商、价格、时效），按全部集装箱的整批合计计价，
  自动排名最便宜/最快，并计算每 CBM 与每计费公斤成本
  （计费重 = max(实际重, CBM × 167)）。不获取实时运价。

## Run locally 本地运行

No build step. Serve the folder with any static server (opening `index.html`
directly also works in most browsers, but a server is recommended):

无需构建，用任意静态服务器打开本目录即可
（直接打开 `index.html` 在多数浏览器也可用，但推荐用服务器）：

```bash
cd container-packing-planner
python3 -m http.server 8000
# open http://localhost:8000
```

Libraries (Three.js, SheetJS, jsPDF) load from CDN, so an internet
connection is needed on first load.
第三方库（Three.js、SheetJS、jsPDF）从 CDN 加载，首次打开需要联网。

## GitHub Pages

1. Push this folder to a GitHub repository (files at the repo root, or in a
   subfolder).
2. In the repository, open **Settings → Pages**, choose
   **Deploy from a branch**, select the branch and folder, and save.
3. The tool will be live at `https://<user>.github.io/<repo>/`.

1. 将本目录推送到 GitHub 仓库（文件放在仓库根目录或子目录）。
2. 打开仓库 **Settings → Pages**，选择 **Deploy from a branch**，
   选好分支与目录并保存。
3. 工具将上线于 `https://<user>.github.io/<repo>/`。

Note: GitHub Pages sites are public even if the repository is private
(on free plans), so only publish if you are comfortable with that.
注意：即使仓库是私有的，GitHub Pages 站点在免费计划下也是公开的，
发布前请确认可以接受。

## Packing list file format 装箱单文件格式

One row per cargo line. Headers may be English, Chinese, or both; the
uploader auto-matches them. Dimensions may be separate columns or one
combined size column such as `60x40x40`. Weight may be per unit
（单箱毛重） or total （总毛重， divided by quantity).

每行一种货物。表头可为英文、中文或双语，上传时自动匹配。
尺寸可分列（长/宽/高）或合并为一列（如 `60x40x40`）。
重量可为单箱毛重，或总毛重（自动除以箱数）。

| Item Name 品名 | Type 类型 | Length 长 (cm) | Width 宽 (cm) | Height 高 (cm) | Qty 箱数 | Unit Gross Weight 单箱毛重 (kg) | Max Top Load 最大承重 (kg) |
|---|---|---|---|---|---|---|---|
| Cartons A 纸箱A | Carton 纸箱 | 60 | 40 | 40 | 120 | 12 | 60 |
| Pallet goods 托盘货 | Pallet 托盘 | 120 | 100 | 150 | 4 | 450 | |

- Type 类型： `Carton 纸箱` or `Pallet 托盘` (blank = carton).
- Max Top Load 最大承重： weight allowed on top of one unit; blank/0 = no limit.
  单件上方允许的重量；空白/0 表示不限。
- Units 单位： put the unit in the header, e.g. `Length 长 (mm)` or
  `单箱毛重 (lb)`, and it is detected automatically; you can also correct
  units in the import preview.
  在表头标注单位（如 `Length 长 (mm)`、`单箱毛重 (lb)`）可自动识别，
  也可在导入预览中修正。
- Title rows and total rows （合计/总计/Total) are skipped automatically.
  标题行与合计行会自动跳过。
- Lines with the same Item Name load together as one block, and balance
  space in a container continues with the next item name (see
  "Same item name together" above).
  品名相同的行会作为一整组集中装载，集装箱剩余空间会继续装入
  下一种品名（见上文「同品名货物集中装载」）。
- For CSV, save with UTF-8 encoding so Chinese headers read correctly.
  CSV 请用 UTF-8 编码保存，以免中文表头乱码。

## Container specifications 集装箱规格

Internal dimensions and door opening in cm; max payload in kg.
Figures are the commonly published values — carriers vary slightly,
so confirm against your booking if a load is marginal.

内尺寸与柜门尺寸单位 cm，最大载重单位 kg。以下为常用公开数据，
各船公司略有差异；装载接近极限时请以订舱数据为准。

| Type 柜型 | Internal L×W×H 内尺寸 (cm) | Door W×H 柜门 (cm) | Max payload 最大载重 (kg) | Volume 体积 (CBM) |
|---|---|---|---|---|
| 20GP | 589.8 × 235.2 × 239.3 | 234 × 228 | 28,200 | 33.2 |
| 40GP | 1203.2 × 235.2 × 239.3 | 234 × 228 | 26,700 | 67.7 |
| 40HQ | 1203.2 × 235.2 × 269.8 | 234 × 258 | 26,500 | 76.3 |
| 45HQ | 1355.6 × 235.2 × 269.8 | 234 × 258 | 27,600 | 86.0 |

## Notes 说明

- The packer is a heuristic: it tries several orderings and keeps the best
  result, but a feasible load it fails to pack may still exist. Treat the
  plan as a strong starting point, and always confirm stability, weight
  distribution and carrier rules before loading.
  装箱算法为启发式：尝试多种排序取最优，但仍可能存在它没找到的可行装法。
  方案仅供参考，实际装柜前请确认稳定性、配重与承运商规定。
- Top-load accounting charges a unit's weight to the boxes directly beneath
  it (split by contact area); it does not propagate further down the stack.
  承重按接触面积分摊到正下方货物，不再向下传递。
- All data stays in your browser; nothing is uploaded anywhere.
  所有数据只留在你的浏览器中，不会上传到任何地方。
