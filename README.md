# CSV 拟合参数服务

本项目支持两种使用方式：

- 命令行：直接处理 CSV，生成拟合参数 Excel 和拟合曲线 PDF。
- API：通过 FastAPI 上传 CSV，在 Swagger 页面调用接口并下载 Excel/PDF。

## Linux 部署

推荐继续使用已有 conda 环境：

```bash
conda activate csv
python -m pip install uv
uv pip install -e .
uvicorn api:app --host 0.0.0.0 --port 8000
```

如果不用 conda，也可以使用 uv 创建虚拟环境：

```bash
uv venv --python 3.11
source .venv/bin/activate
uv pip install -e .
uvicorn api:app --host 0.0.0.0 --port 8000
```

不要在没有激活 `.venv` 或 `csv` 环境的情况下启动服务，避免依赖装到错误环境。

启动后访问：

- Swagger 文档：http://服务器IP:8000/docs
- 健康检查：http://服务器IP:8000/health

## API

### 自动 IGV 分段

接口：`POST /api/v1/fit/auto`

默认按 `[60,61) ... [99,100)` 分段。主要参数：

- `file`：上传 CSV 文件。
- `power_threshold`：功率阈值，默认 `20`。
- `igv_min`、`igv_max`、`igv_step`：自动分段参数。
- `fit_degree`：拟合阶数，默认 `1`。
- `equation_digits`：方程系数保留小数位数，默认 `8`。
- 5 个字段名参数可按需要覆盖。

示例：

```bash
curl -X POST "http://127.0.0.1:8000/api/v1/fit/auto" \
  -F "file=@高要1.csv" \
  -F "power_threshold=20" \
  -F "igv_min=60" \
  -F "igv_max=100" \
  -F "igv_step=1" \
  -F "equation_digits=4"
```

### 自定义 IGV 开闭区间

接口：`POST /api/v1/fit/custom-ranges`

`igv_ranges` 支持开闭区间：

- `[60,62]`：`60 <= igv <= 62`
- `(62,64]`：`62 < igv <= 64`
- `[70,75)`：`70 <= igv < 75`
- `(75,80)`：`75 < igv < 80`

示例：

```bash
curl -X POST "http://127.0.0.1:8000/api/v1/fit/custom-ranges" \
  -F "file=@高要1.csv" \
  -F "igv_ranges=[60,62],(62,64],[70,75)" \
  -F "power_threshold=20" \
  -F "equation_digits=4"
```

两个处理接口都会返回：

- `job_id`
- `excel_url`
- `pdf_url`
- `metadata_url`
- `bin_count`
- `ok_count`
- `total_rows`

可在 Swagger 中直接打开下载接口查看 Excel 和 PDF。

## 运行产物

每次 API 请求会创建一个独立目录：

```text
runs/{YYYYMMDD_HHMMSS}_{上传文件名}_{uuid8}/
  input/
    原始上传文件.csv
  output/
    fit_parameters.xlsx
    fit_curves.pdf
  logs/
    api.log
  metadata.json
```

`runs/` 目录用于后期溯源和清理，已加入 `.gitignore`。

## 命令行用法

```bash
conda activate csv
python process_csv_fit.py --input 高要1.csv --output 高要1_拟合参数.xlsx --plot-output 高要1_拟合曲线.pdf
```

自定义区间：

```bash
python process_csv_fit.py \
  --input 高要1.csv \
  --output 高要1_开闭区间_拟合参数.xlsx \
  --plot-output 高要1_开闭区间_拟合曲线.pdf \
  --igv-ranges "[60,62],(62,64],[70,75)" \
  --equation-digits 4
```
