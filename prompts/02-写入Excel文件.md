# 提示词② —— 把数据写入 Excel 文件

- **提示词名称（Prompt name）**：`把收据数据写入 Excel`（Write Receipts Data To An Excel File）
- **职责**：接收上一步输出的 JSON，调用**代码解释器**用 pandas 生成一个真正的 `.xlsx` 文件。
- **输入**：一个**文本型**变量 `收据数据`（Receipts Data），即提示词①的 JSON 字符串。
- **输出**：一个 Excel 文件（在 Agent Flow 里以 base64 形式取出）。
- **前置**：**必须开启代码解释器（Code Interpreter）**，否则这一步只会返回文字而不会产出文件。

> 这一步只负责「把已经整理好的数据写成 Excel」，不负责识别 PDF。

---

## 提示词正文（可直接复制粘贴）

```
你将收到一段 JSON 文本，它是一组差旅报销记录。请使用代码解释器（Python + pandas）把这些数据写入一个 Excel 文件（.xlsx），并把文件返回。

输入数据（JSON）：
{{收据数据}}

请按以下要求生成 Excel：

1. 把 JSON 解析为表格，每条记录一行。
2. 列的顺序固定为（使用中文表头）：
   日期 | 商家名称 | 费用科目代码 | 费用科目名称 | 金额 | 备注
   - "备注"列留空，供人工后续填写。
3. "金额"列保留两位小数。
4. 表格放在名为 "报销明细" 的工作表（sheet）中。
5. 自动调整每一列的列宽，使内容完整显示（autofit）。
6. 文件名使用 "report.xlsx" 即可（后续流程会重命名）。

代码实现注意事项：
- 使用现代的 pandas 写法，不要调用已废弃的 writer.save()；
  请使用 with pd.ExcelWriter(...) as writer: 的上下文管理器写法，并安全地处理输出缓冲区（BytesIO），避免不同 pandas 版本下报错。
- 不要在最终回复里输出大段代码或解释，只需生成并返回这个 Excel 文件。
```

---

## 参考实现（代码解释器大致会生成的等价 Python）

> 这段代码是**代码解释器在后台自动生成**的，列在这里仅供理解原理与排错，无需手动运行。

```python
import json
import pandas as pd
from io import BytesIO

data = json.loads(receipts_data_json)  # 上游传入的 JSON 字符串

df = pd.DataFrame(data)

# 规范列名与顺序（中文表头）
df = df.rename(columns={
    "date": "日期",
    "vendorName": "商家名称",
    "expenseAccountCode": "费用科目代码",
    "expenseAccountName": "费用科目名称",
    "totalAmount": "金额",
})
df["备注"] = ""
df = df[["日期", "商家名称", "费用科目代码", "费用科目名称", "金额", "备注"]]
df["金额"] = df["金额"].round(2)

buffer = BytesIO()
# 现代写法：用上下文管理器，退出时自动保存，无需 writer.save()
with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="报销明细")
    ws = writer.sheets["报销明细"]
    # 自适应列宽
    for col_cells in ws.columns:
        length = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = length + 2

buffer.seek(0)
# buffer 即最终 .xlsx 的二进制内容
```

---

## 设计要点（面试可讲）

- **为什么要单独一个提示词来写 Excel**：因为文件生成依赖代码解释器，而代码解释器不擅长读 PDF。拆开后，每个提示词只做一件最擅长的事。
- **现代 pandas 写法**：博客特别强调避免 `writer.save()`，改用 `with pd.ExcelWriter(...) as writer:` 上下文管理器，并用 `BytesIO` 安全处理缓冲区——这是不同 pandas 版本兼容性的常见坑。
- **列顺序与表头固定**：在提示词里写死列顺序和表头，保证每次产出的 Excel 结构一致，方便后续对接审批/财务系统。
- **文件名后改**：这里先用占位名，真正的带时间戳文件名在 Power Automate 里用表达式生成（见 `docs/02-Power-Automate表达式.md`）。
