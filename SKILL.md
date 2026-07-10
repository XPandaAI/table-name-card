---
name: table-name-card
description: 根据人员名单批量生成左右对称折叠式会议桌牌（桌签）Word 文档。适用于：(1) 用户上传 .docx / .xlsx / .txt 格式的名单文件并要求生成桌牌，(2) 用户需要打印后裁剪折叠即可使用的会议桌牌，(3) 要求 A4 横向，每页一人，正反两面分别显示人名和职务，折叠后两面文字均正立可读。
---

# 会议桌牌（桌签）批量生成

## 使用流程

### 第 1 步：读取用户提供的名单文件

支持三种格式：

| 格式 | 说明 |
|------|------|
| `.docx` | 从表格或段落文本读取。两列（人名 / 职务）时正面=人名、反面=职务；一列时正反面相同 |
| `.xlsx` | 从工作表读取，跳过首行表头。列规则同上 |
| `.txt` | 每行一条记录。可用 `Tab` / `,` / `，` / `|` 分隔两列；无分隔符时正反面相同 |

### 第 2 步：调用脚本生成文档

使用 `scripts/generate_cards.py` 生成桌牌 Word 文档：

```python
import sys, os
sys.path.insert(0, os.path.join(os.getenv('SKILL_PATH'), 'table-name-card', 'scripts'))
from generate_cards import read_data, generate_cards

# 读取数据
data = read_data("用户提供的文件路径")

# 生成桌牌（默认：微软雅黑 42pt 加粗，A4横向，每页1人）
result = generate_cards(
    data,
    output_path="输出文件路径.docx",
    font_size=42,           # 字号（点）
    font_name="微软雅黑",    # 字体名称
    bold=True,              # 是否加粗
    margin_cm=1.0,          # 页边距（厘米）
)
```

**生成规则：**

- 页面：**A4 横向**（297×210mm），页边距 1cm
- 每页 **1 个桌牌**，左右两格对称：`[ 正面 ] [ 反面 ]`
- **正面（左格）**：人名，文字 **顺时针旋转 90°**（`tbRl`）
- **反面（右格）**：职务，文字 **逆时针旋转 90°**（`btLr`）
- 字体：**微软雅黑**，42号，加粗，单元格居中
- 边框：外框实线（裁切线），**中心竖线虚线**（折叠线）

### 第 3 步：交付结果

- 文件保存到**桌面**或用户指定的位置
- 告知用户打印后沿中心虚线山折、裁剪使用

## 工作原理

```
      折叠后正面朝左观看 → 人名正立
      ← 左 | 右 →
      折叠后反面朝右观看 → 职务正立

折叠方式：山折（像帐篷一样立起，两面朝外）
```

## 脚本参考

`scripts/generate_cards.py` 包含：

| 函数 | 说明 |
|------|------|
| `read_data(filepath)` | 读取名单文件，返回 `[(front, back), ...]` |
| `generate_cards(data, output_path, ...)` | 生成桌牌 Word 文档 |

### 命令行直接使用

```bash
python generate_cards.py 名单.docx 输出_桌牌.docx --font-size 42 --font-name "微软雅黑"
```

如果只提供输入文件，自动在同目录生成 `原文件名_桌牌.docx`。