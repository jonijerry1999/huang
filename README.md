# 批量文档生成工具

将Word模版中的 `XXX` 和 `OOO` 占位符批量替换为CSV中的名字，自动生成多份文档。

## 安装依赖

```bash
pip install -r requirements.txt
```

## 使用方法

### 1. 准备模版文件

在你的两个Word文档中，用 `XXX` 标记第一个名字，用 `OOO` 标记第二个名字。

### 2. 准备名字列表（names.csv）

```csv
XXX,OOO
张三,总经理
李四,技术总监
王五,市场经理
```

### 3. 运行生成命令

```bash
python batch_generator.py \
  --template1 你的模版1.docx \
  --template2 你的模版2.docx \
  --names names.csv
```

生成的文件默认保存在 `output/` 目录下。

## 参数说明

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `--template1` | 必填 | 第一个Word模版路径 |
| `--template2` | 必填 | 第二个Word模版路径 |
| `--names` | 必填 | CSV名字列表路径 |
| `--output` | `output` | 输出目录 |
| `--xxx-col` | `XXX` | CSV中XXX列的列名 |
| `--ooo-col` | `OOO` | CSV中OOO列的列名 |
| `--placeholder-xxx` | `XXX` | 模版中XXX占位符的实际文字 |
| `--placeholder-ooo` | `OOO` | 模版中OOO占位符的实际文字 |

## 示例

如果你的CSV列名是"姓名"和"职位"，模版中用的是`【姓名】`和`【职位】`：

```bash
python batch_generator.py \
  --template1 通知书模版.docx \
  --template2 证明模版.docx \
  --names names.csv \
  --xxx-col 姓名 \
  --ooo-col 职位 \
  --placeholder-xxx 【姓名】 \
  --placeholder-ooo 【职位】
```

## 生成示例模版（测试用）

```bash
python create_sample_templates.py
python batch_generator.py \
  --template1 模版1_通知书.docx \
  --template2 模版2_工作证明.docx \
  --names names.csv
```
