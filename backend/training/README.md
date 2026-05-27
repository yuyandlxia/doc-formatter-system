# 文档结构识别模型训练

该目录保留本项目的离线训练脚本与轻量模型产物。主流程运行不依赖重新训练；后端默认会从 `training/checkpoints/doc-structure-classifier` 读取本地结构分类器。

## 段落级结构分类

训练流程：

```powershell
backend\venv\Scripts\python.exe backend\training\scripts\export_labeled_data.py --include-weak --include-heuristic-bootstrap
backend\venv\Scripts\python.exe backend\training\scripts\prepare_dataset.py
backend\venv\Scripts\python.exe backend\training\scripts\train_classifier.py
backend\venv\Scripts\python.exe backend\training\scripts\evaluate.py
```

训练产物保存到：

```text
backend/training/checkpoints/doc-structure-classifier/
  model.json
  label_map.json
  metrics.json
  training_config.json
```

## 数据说明

为避免提交个人文档内容、运行数据库导出的样本和外部数据集，`backend/training/data/` 不纳入 Git。需要重新训练时，可在本地通过脚本从自己的数据重新导出样本。

CDLA 等外部版面数据集也不放入仓库，如需实验请单独下载并放到本地 `CDLA_DATASET/`。
