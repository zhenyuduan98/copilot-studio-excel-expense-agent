# Power Automate 表达式速查

本方案在 Agent Flow（Power Automate）里用到的所有公式/表达式集中在这里，方便复制和理解。使用时请把动作名（如 `Run_a_prompt:_...`、`Create_file`、`Filter_array:_...`）替换成你环境里的**实际动作名**。

---

## 1. 把上传的文件传入 Agent Flow

在主题里调用 Flow 时，传入的文件内容：

```
{
  contentBytes: Topic.varReceiptsFile.Content,
  name:         Topic.varReceiptsFile.Name
}
```

- `Topic.varReceiptsFile` 是第 2 步提问节点产出的文件变量；
- `.Content` 是文件二进制内容，`.Name` 是文件名。

---

## 2. 生成带时间戳的 Excel 文件名

用于 OneDrive「创建文件」的文件名字段：

```
concat('receipts_', formatDateTime(utcNow(), 'yyyymmddhhMMss'), '.xlsx')
```

- `utcNow()` 取当前时间；
- `formatDateTime(..., 'yyyymmddhhMMss')` 格式化为时间戳；
- `concat(...)` 拼成形如 `receipts_20240605103012.xlsx` 的文件名，避免重名覆盖。

---

## 3. 把提示词输出的 base64 转成文件二进制

用于 OneDrive「创建文件」的文件内容字段：

```
base64toBinary(first(outputs('Run_a_prompt:_Create_Travel_Expense_Report')?['body/responsev2/predictionOutput']?['files'])['base64_content'])
```

拆解理解：

| 片段 | 含义 |
|------|------|
| `outputs('Run_a_prompt:_...')` | 取「写入 Excel」那个提示词动作的输出 |
| `?['body/responsev2/predictionOutput']?['files']` | 进入预测结果里的文件数组 |
| `first(...)` | 取第一个文件（本方案只产出一个 Excel）|
| `['base64_content']` | 拿到该文件的 base64 字符串 |
| `base64toBinary(...)` | 把 base64 还原成二进制，写入 OneDrive |

> `Run_a_prompt:_Create_Travel_Expense_Report` 要替换成你自己第 5 步动作的实际名称。

---

## 4. 调用 Microsoft Graph 获取 OneDrive 盘信息

「Office 365 用户 – 发送 HTTP 请求」动作：

- **URI**：`https://graph.microsoft.com/v1.0/me/drives`
- **方法**：`GET`
- **Content-Type**：`application/json`

返回的 `value` 是当前用户的所有盘（drive）列表。

---

## 5. 从盘列表里筛出 OneDrive

「筛选数组（Filter array）」动作，对上一步的 `value` 过滤：

```
item()?['name']   等于(eq)   "OneDrive"
```

- `item()` 代表数组里的每个盘对象；
- 留下 `name` 等于 `"OneDrive"` 的那个盘。

---

## 6. 拼出文件的完整下载 URL

「撰写（Compose）」动作里组合两个动态值：

```
first(body('Filter_array:_Name_Eq_OneDrive'))?['webUrl']
```
```
outputs('Create_file')?['body/Path']
```

- 第一行：筛选结果里 OneDrive 盘的根 `webUrl`；
- 第二行：第 6 步「创建文件」返回的文件相对路径 `Path`；
- 两者拼接（按你环境实际格式用 `concat` 连接）即得到可点击的完整下载地址，最终通过 `varFilePath` 返回主题。

---

## 7. 在主题里返回 HTML 下载链接

消息节点内容：

```html
你的差旅报销表已生成，请点击下方链接下载：<br /><br />
<a href="varFilePath">打开 Excel 文件</a>
```

- `varFilePath` 是 Flow 输出的完整 URL 变量。

---

## 动作名对照（按需替换）

| 文档里写的动作名 | 替换成你环境里的 |
|------------------|------------------|
| `Run_a_prompt:_Create_Travel_Expense_Report` | 第 5 步「写入 Excel」提示词动作的实际名 |
| `Create_file` | OneDrive「创建文件」动作的实际名 |
| `Filter_array:_Name_Eq_OneDrive` | 第 7 步「筛选数组」动作的实际名 |
