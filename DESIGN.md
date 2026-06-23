# ExecuSheet Skills frameworkstructureset计Documentation

## 📊 integratesubstanceifroad流程

```
[Raw Data Excel]
    │
    ▼
Skill 1: Skeleton Detection (Skeleton Detection)
    ├─ Identifydata range（fromaction探measure有效rowcolumn）
    ├─ headerIdentify（第onerow/manyrowheader）
    └─ data typeseparate析（数字/text/date/percentage）
    │
    ▼
Skill 2: Theme Injection (Theme Injection)
    ├─ moveremoveweb格lineandmany余格model
    ├─ One-clickApplyconfigurationcolortheme（business blue/投rowgray）
    ├─ 斑马line/边frame/字substancestatisticsone
    └─ column宽from适应
    │
    ▼
Skill 3: 顶栏groupclassifier (KPI Header)
    ├─ fromactionaggregation关键指mark（SUM/AVG）
    ├─ generate 3  large font KPI 卡period
    ├─ insert入新rowand锁定actionmark题row
    └─ supportfrom定righteousness KPI Calculate公model
    │
    ▼
Skill 4: Chart Layout (Chart Layout)
    ├─ fromactiongenerate原生 Chart（柱condition/折line/pie chart）
    ├─ 智能putplace（right side/belowway，avoid免重stack）
    ├─ mapexpressstyle匹configurationthemecolor
    └─ integratedatamarksignatureandmap例
    │
    ▼
[Executive Dashboard.xlsx]
```

---

## 🏗️ 推荐oferacoderesultstructure

### 选item A：函数model流水line（推荐，易维护）
```
ExecuSheet/
├── standard.py (main entry point)
├── skills/
│   ├── __init__.py
│   ├── skill_1_skeleton.py      # Skeleton Detection
│   ├── skill_2_theme.py         # Theme Injection
│   ├── skill_3_kpi_header.py    # 顶栏groupclassifier
│   └── skill_4_charts.py        # Chart Layout
├── themes/
│   ├── blue_executive.py        # business bluetheme
│   └── gray_investment.py       # 投rowgraytheme
└── config.py                     # 全bureauconfiguration
```

### 选item B：surfacetoto象（if需more复杂扩display）
```
ExecuSheet/
├── standard.py (main entry point)
├── executor.py                   # 主executerow器class
└── skills/
    ├── base_skill.py            # 基class
    ├── skeleton_detection.py
    ├── theme_injection.py
    ├── kpi_header.py
    └── chart_layout.py
```

---

## 🔧 核心set计wantpoint

### Skill 1: Skeleton Detection (Skeleton Detection)

**feature**：separate析原始data structure
- fromaction探measuredata range（vs emptywhiteregiondomain）
- Identifyheaderrow数
- Categorydata type（integer/浮point/date/text）
- bringfetch关键statisticsinformation（字stage名、sampledata）

**输出data structure**：
```python
SkeletonInfo = {
    'data_range': ('A1', 'F50'),      # dataplaceatrange
    'header_row': 1,
    'data_start_row': 2,
    'columns': {
        'A': {'name': 'date', 'type': 'date'},
        'B': {'name': 'Sales Amount', 'type': 'float'},
        'C': {'name': 'Product', 'type': 'text'},
        ...
    },
    'row_count': 49,
    'col_count': 6
}
```

---

### Skill 2: Theme Injection (Theme Injection)

**feature**：statisticsone视觉风格
- Hide gridlines
- Applyconfigurationcolortheme（headercolor、datarowcolor、边framecolor）
- statisticsone字substanceandto齐
- 数字Format（千separateposition、percentage）

**theme定righteousness**（can扩display）：
```python
class Theme:
    name: str
    color_header: str        # header背景color
    color_header_text: str   # header文字color
    color_zebra: str         # 斑马linecolor
    color_border: str        # 边framecolor
    font_name: str
    font_size: int
```

---

### Skill 3: 顶栏groupclassifier (KPI Header)

**feature**：fromactiongenerateexecuterow摘want卡period

**work作流**：
1. **aggregation关键指mark**：
   - Identify"Sales Amount"、"Growth Rate" etcnumeric columns
   - Calculate SUM、AVG、MAX、MIN etcstatisticsvalue

2. **generate KPI 卡period**：
   - at原dataaboveinsert入 5 rowemptywhiterow
   - create 3  卡period（格suffix排column）
   - large fontShow指markvalue + unit

3. **Example**：
```
┌─────────────────────────────────────────────────────┐
│  总Sales Amount       average客alone价       同thanGrowth Rate          │
│   ¥2.5M          ¥18,500         +23.5%           │
│                                                     │
│  [header]                                             │
│  [datarow...]                                         │
```

**关键Args**：
- `kpi_metrics`: ['SUM', 'AVG', 'MAX'] 选择statisticswaymodel
- `card_columns`: 哪somecolumn作action KPI（fromaction选numeric columns）
- `card_style`: 卡period背景color、字sign、边frame

---

### Skill 4: Chart Layout (Chart Layout)

**feature**：fromactioncreateandputplacemapexpress

**智能策略**：
1. **Detectcombine适ofmapexpresstype**：
   - timeintervalordercolumn count据 → line chart
   - Categorytothandata → bar chart
   - 占thandata → pie chart

2. **智能positionplaceputplace**：
   ```
   ifresultdataof the highest qualitydegree < 30 row ✓ right sideputplace（No重stack）
   ifresultdataof the highest qualitydegree > 30 row ✓ belowwayputplace
   ```

3. **mapexpress美化**：
   - 匹configurationthemeconfigurationcolor
   - 添adddatamarksignature
   - Hide默认map例（ifresultNoneed）

**configuration**：
```python
ChartConfig = {
    'type': 'line',              # 'line', 'bar', 'pie'
    'columns_for_chart': ['Sales Amount', 'Cost'],
    'position': 'right',         # 'right', 'below', 'auto'
    'width': 15,                 # column count
    'height': 12,                # row数
}
```

---

## 🔗 integratewaymodel

### waypattern 1：concatenatemodeladjustuse（推荐）
```python
from skills.skill_1_skeleton import detect_skeleton
from skills.skill_2_theme import inject_theme
from skills.skill_3_kpi_header import add_kpi_header
from skills.skill_4_charts import add_charts

pipeline = ExecutiveSheetPipeline(input_file="raw_data.xlsx")
pipeline.skill_1_detect()        # separate析resultstructure
pipeline.skill_2_inject_theme()  # Applytheme
pipeline.skill_3_add_kpi()       # 添add KPI
pipeline.skill_4_add_charts()    # generatemapexpress
pipeline.export("executive_dashboard.xlsx")
```

### waypattern 2：aloneonlyadjustuse（灵activity）
```python
skeleton = detect_skeleton(workbook)
inject_theme(workbook, skeleton, theme='blue_executive')
add_kpi_header(workbook, skeleton, metrics=['Sales Amount', 'Growth Rate'])
add_charts(workbook, skeleton, chart_type='auto')
```

---

## ✅ 实appeargood先level

| good先level | Skill | 难degree | 预计work作量 |
|--------|--------|------|----------|
| 1️⃣ | Skill 1: Skeleton Detection | middle | 1-2 sky |
| 2️⃣ | Skill 2: Theme Injection | 低 | 0.5-1 sky |
| 3️⃣ | Skill 3: 顶栏groupclassifier | middle | 1-2 sky |
| 4️⃣ | Skill 4: Chart Layout | of the highest quality | 2-3 sky |

---

## 📋 each  Skill of关键问题

### Skill 1 问题
- [ ] if何processmanyheader？
- [ ] if何IdentifyHidecolumn？
- [ ] if何processcombineandcell？

### Skill 2 问题
- [ ] themecolorwaypatternhow manyclassifier？（当first：business blue、投rowgray）
- [ ] is否needruleclassifier格model（if热力map）？

### Skill 3 问题
- [ ] KPI 卡period数量固定 3  stilliscanconfiguration？
- [ ] statisticswaymodelif何选择？（fromaction vs 手action指定）
- [ ] is否supportfrom定righteousness公model？

### Skill 4 问题
- [ ] is否needsupportmany mapexpress？
- [ ] mapexpress大小if何certain？
- [ ] is否need添add趋势line/预measureline？

---

## 🎯 build议belowone步

1. **certain认 Skill 3 of KPI aggregation策略**：
   - 固定fetchfirst 3  numeric columns？
   - stillisuse户手action指定？

2. **certain认 Skill 4 ofmapexpresstype**：
   - is否allfromactionDetect？
   - stillisbring供选择菜alone？

3. **考虑扩display性**：
   - is否预留 Skill 5（For example：manyexpresscombineand、钻fetchfeature）？

