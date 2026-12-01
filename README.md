# 老照片配对评分

用 8 个百炼视觉模型比较同一张老照片的黑白版和彩色版。每个模型一次看两张图，回答十道题。每题 1–3 分偏向黑白版，4 分表示相当，5–7 分偏向彩色版。

## 快速开始

使用 Python 3.10 或更新版本。在项目目录安装依赖：

```powershell
python -m pip install -r requirements.txt
```

把配对照片放到 `photos/`，在 `pairs.csv` 中每对填一行，`pair_id` 保持唯一。题目可在 `questionnaire.json` 修改，模型在 `models.json` 配置。

```csv
pair_id,bw_path,color_path
P001,photos/P001-bw.jpg,photos/P001-color.jpg
```

先用模拟模式检查流程，无需 Key，也不会调用 API：

```powershell
python run_study.py --mock
```

正式评分时，在项目根目录新建 `.env`，填入自己的北京地域百炼 Key。Git 会忽略 `.env` 和本地照片。

```dotenv
DASHSCOPE_API_KEY=你的百炼密钥
```

```powershell
python run_study.py
```

## 结果

正式评分在 `results/results.xlsx`，模拟评分在 `mock-results/results.xlsx`。**Charts** 有对比图和热力图，**Question Scores** 有逐题评分，**Run Status** 有调用状态和 Token 用量。脚本也会导出 CSV 和 JSONL。

用每个模型的剩余 Token 除以首轮每对照片的实测用量，即可估算还能跑多少对。只想用赠额时，在百炼控制台为各模型开启 **免费额度用完即停**。
