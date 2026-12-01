# 老照片配对评分

用 8 个百炼视觉模型比较同一张老照片的黑白版和彩色版。每个模型一次看两张图，回答十道题。每题 1–3 分偏向黑白版，4 分表示相当，5–7 分偏向彩色版。

## 下载后试跑

从 GitHub 下载 ZIP 并解压，或用 Git 克隆仓库。在项目目录打开终端，使用 Python 3.10 或更新版本运行：

```powershell
python -m pip install -r requirements.txt
python run_study.py --mock
```

仓库自带一对示例照片，`pairs.csv` 已经配好。模拟模式无需 API Key，结果在 `mock-results/results.xlsx`。

## 正式评分

在项目根目录新建 `.env`，填入自己的北京地域百炼 API Key：

```dotenv
DASHSCOPE_API_KEY=你的百炼密钥
```

```powershell
python run_study.py
```

正式结果在 `results/results.xlsx`，包含对比图、逐题评分和 Token 用量。只想使用免费额度时，在百炼控制台开启 **免费额度用完即停**。

要测试自己的照片，把黑白版和彩色版放入 `photos/`，在 `pairs.csv` 中新增或替换对应行。每对照片使用独立的 `pair_id`。题目在 `questionnaire.json`，模型在 `models.json`。

`.env`、新加入的个人照片和默认结果目录会被 Git 忽略。
