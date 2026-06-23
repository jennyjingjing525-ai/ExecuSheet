# 🎓 Skill 1 快速参考卡

## 基础usepattern

```python
from skills.skill_1_skeleton import detect_skeleton

# onerowcode autoDetectdata structure
skeleton = detect_skeleton("raw_data.xlsx")

# strike印complete summary
print(skeleton.summary())
```

## alwaysuse属性

```python
skeleton.data_range              # ('A1', 'F50')
skeleton.header_row              # 1
skeleton.data_start_row          # 2
skeleton.data_end_row            # 50
skeleton.row_count               # 49
skeleton.col_count               # 6

# columnCategory
skeleton.numeric_columns         # ['C', 'D', 'E']
skeleton.text_columns            # ['B', 'F']
skeleton.date_columns            # ['A']

# allColumn information
skeleton.columns                 # {'A': ColumnInfo, 'B': ColumnInfo, ...}
```

## 访问Column information

```python
# Get指定column
col_a = skeleton.columns['A']

# column属性
col_a.header_name                # 'date'
col_a.data_type                  # DataType.DATE
col_a.non_empty_count            # 10
col_a.sample_values              # [datetime(...), datetime(...), ...]

# strike印Column information
print(col_a)
# 输出: Column(A: date [date], count=10)
```

## time历allcolumn

```python
# presscolumn letter顺ordertime历
for col_letter in sorted(skeleton.columns.keys()):
    col = skeleton.columns[col_letter]
    print(f"{col.column_letter}: {col.header_name} [{col.data_type.value}]")
```

## data typecheck查

```python
from skills.skill_1_skeleton import DataType

if DataType.INTEGER in [col.data_type for col in skeleton.columns.values()]:
    print("storeatintegercolumn")

# columnexpressallnumeric columns
numeric_columns = skeleton.numeric_columns  # ['C', 'D', 'E']
```

## alwayssee场景

### 场景 1: Getfirst N  numeric columns

```python
# Getfirst 3  numeric columnsuse于 KPI
kpi_columns = skeleton.numeric_columns[:3]
# ['C', 'D', 'E']
```

### 场景 2: finddatecolumnuse于 X 轴

```python
date_column = skeleton.date_columns[0] if skeleton.date_columns else None
if date_column:
    print(f"use {date_column} columnas timeline")
```

### 场景 3: check查data完integrate性

```python
# find有缺失valueofcolumn
for col_letter, col_info in skeleton.columns.items():
    if col_info.non_empty_count < skeleton.row_count:
        missing = skeleton.row_count - col_info.non_empty_count
        print(f"column {col_letter} 有 {missing}  缺失value")
```

### 场景 4: generatecolumn映射

```python
# createcolumn名 -> column letter映射
column_mapping = {
    col_info.header_name: col_letter
    for col_letter, col_info in skeleton.columns.items()
}
# {'date': 'A', 'Product': 'B', 'Sales Amount': 'C', ...}

# 快速查找column
col_letter = column_mapping['Sales Amount']  # 'C'
```

## measure试 Skill 1

```bash
# 运rowTest scripts
python test_skill_1.py

# 输出Exampledata和separate析resultresult
```

## supportofdate格model

✅ YYYY-MM-DD (2024-01-15)
✅ YYYY/MM/DD (2024/01/15)
✅ MM-DD-YYYY (01-15-2024)
✅ DD-MM-YYYY (15-01-2024)
✅ YYYY-MM-DD HH:MM:SS (2024-01-15 14:30:00)
✅ YYYYyearMMmonthDDday (2024year1month15day)
✅ MMmonthDDday (1month15day)

## supportofdata type

| type | 枚supportvalue | Example |
|------|--------|------|
| integer | `DataType.INTEGER` | 50000 |
| float | `DataType.FLOAT` | 30000.5 |
| percentage | `DataType.PERCENTAGE` | 0.05 (5%) |
| text | `DataType.TEXT` | "ProductA" |
| date | `DataType.DATE` | datetime(2024, 1, 15) |
| currency | `DataType.CURRENCY` | （预留） |
| unknown | `DataType.UNKNOWN` | None, "" |

## Skill 1 输出Example

```
============================================================
📊 Data skeleton information - Sales Report
============================================================
📍 data range: A1 → F11
📏 data row count: 10 (row)
📊 column count: 6
📋 headerrow: 第 1 row

📌 Column information:
  A: date                   | date         | count:10
  B: Product                   | text         | count:10
  C: Sales Amount                  | integer      | count:10
  D: Cost                   | float        | count:10
  E: Growth Rate                  | percentage   | count:10
  F: Notes                   | text         | count:10

🔢 numeric columns: C, D, E
📝 textcolumn: B, F
📅 datecolumn: A
============================================================
```

## 故障排remove

### 问题：data typeIdentify错误

**原因**：cellFormatordata混combine
**解决**：check查 `sample_values` certain认datavalue

```python
col = skeleton.columns['C']
print(f"sample: {col.sample_values}")
```

### 问题：data range错误

**原因**：Excel exists inHiderow/columnorFormatemptywhite
**解决**：check查实际data range

```python
print(f"range: {skeleton.data_range}")
print(f"row: {skeleton.data_start_row} - {skeleton.data_end_row}")
```

### 问题：headernot正certainIdentify

**原因**：datafrom 2 row开始while非第 1 row
**change进waypattern**：not来cansupportmanyheader，oruseArgs指定

```python
# 当first版本总is假set第 1 rowisheader
skeleton.header_row  # 始终action 1
```

---

## 💡 bringshow

- ✨ use `skeleton.summary()` 快速查lookdata概览
- 🔍 use `skeleton.columns` 访问columnof详meticulousinformation
- 📊 throughexperience `numeric_columns` 快速findnumeric columnsuse于mapexpress
- 📝 `sample_values` canuse于校verifydatamaterial量

---

**版本**: v1.0.0-alpha
**mostlastmore新**: 2026-06-22
