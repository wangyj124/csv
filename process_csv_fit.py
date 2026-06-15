from __future__ import annotations

import argparse
import math
import re
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd


DEFAULT_INPUT = "高要1.csv"
DEFAULT_OUTPUT = "高要1_拟合参数.xlsx"
DEFAULT_PLOT_OUTPUT = "高要1_拟合曲线.pdf"

POWER_COLUMN = "SGC.GAOYAO_1.10MBY10CE901XQ01"
IGV_COLUMN = "SGC.GAOYAO_1.10MBY10DT040ZQ01"
OUTLET_PRESSURE_COLUMN = "SGC.GAOYAO_1.10MBA12CP101XQ01"
INLET_TEMPERATURE_COLUMN = "SGC.GAOYAO_1.10MBA11CT901ZQ01"
INLET_PRESSURE_COLUMN = "SGC.GAOYAO_1.10MBA11CP901ZQ01"

DEFAULT_POWER_THRESHOLD = 20.0
DEFAULT_IGV_MIN = 60.0
DEFAULT_IGV_MAX = 100.0
DEFAULT_IGV_STEP = 1.0
DEFAULT_FIT_DEGREE = 1
DEFAULT_EQUATION_DIGITS = 8


@dataclass(frozen=True)
class IgVRange:
    lower: float
    upper: float
    include_lower: bool
    include_upper: bool

    @property
    def label(self) -> str:
        left_bracket = "[" if self.include_lower else "("
        right_bracket = "]" if self.include_upper else ")"
        return (
            f"{left_bracket}{format_float(self.lower)}, "
            f"{format_float(self.upper)}{right_bracket}"
        )


@dataclass(frozen=True)
class Config:
    input_path: Path
    output_path: Path
    plot_output_path: Path | None
    power_column: str
    igv_column: str
    outlet_pressure_column: str
    inlet_temperature_column: str
    inlet_pressure_column: str
    power_threshold: float
    igv_min: float
    igv_max: float
    igv_step: float
    igv_ranges: tuple[IgVRange, ...] | None
    fit_degree: int
    equation_digits: int


@dataclass(frozen=True)
class FitSummary:
    output_path: Path
    plot_output_path: Path | None
    bin_count: int
    ok_count: int
    total_rows: int


def parse_args() -> Config:
    parser = argparse.ArgumentParser(
        description="按 IGV 分段拟合压比与进口温度关系，并输出拟合参数。"
    )
    parser.add_argument("--input", default=DEFAULT_INPUT, help="输入 CSV 文件路径。")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="输出 Excel 文件路径。")
    parser.add_argument(
        "--plot-output",
        default=DEFAULT_PLOT_OUTPUT,
        help="输出汇总拟合图 PDF 路径；传入空字符串可跳过绘图。",
    )
    parser.add_argument("--power-column", default=POWER_COLUMN, help="功率字段名。")
    parser.add_argument("--igv-column", default=IGV_COLUMN, help="IGV 字段名。")
    parser.add_argument(
        "--outlet-pressure-column",
        default=OUTLET_PRESSURE_COLUMN,
        help="出口压力字段名。",
    )
    parser.add_argument(
        "--inlet-temperature-column",
        default=INLET_TEMPERATURE_COLUMN,
        help="进口温度字段名。",
    )
    parser.add_argument(
        "--inlet-pressure-column",
        default=INLET_PRESSURE_COLUMN,
        help="进口压力字段名。",
    )
    parser.add_argument(
        "--power-threshold",
        type=float,
        default=DEFAULT_POWER_THRESHOLD,
        help="功率过滤阈值，只保留功率大于该值的数据。",
    )
    parser.add_argument("--igv-min", type=float, default=DEFAULT_IGV_MIN, help="IGV 起点。")
    parser.add_argument("--igv-max", type=float, default=DEFAULT_IGV_MAX, help="IGV 终点。")
    parser.add_argument(
        "--igv-step",
        type=float,
        default=DEFAULT_IGV_STEP,
        help="IGV 分段步长。",
    )
    parser.add_argument(
        "--igv-ranges",
        default="",
        help=(
            "自定义 IGV 区间，格式如 \"[60,62],(70,75]\"；"
            "也兼容旧写法 \"60-62,70-75\"，旧写法按闭区间处理。"
            "提供后不再使用 --igv-min/--igv-max/--igv-step 自动分段。"
        ),
    )
    parser.add_argument(
        "--fit-degree",
        type=int,
        default=DEFAULT_FIT_DEGREE,
        help="拟合多项式阶数；默认 1 表示一次线性拟合。",
    )
    parser.add_argument(
        "--equation-digits",
        type=int,
        default=DEFAULT_EQUATION_DIGITS,
        help="方程字符串中系数保留的小数位数。",
    )
    args = parser.parse_args()

    if args.igv_step <= 0:
        raise ValueError("--igv-step 必须大于 0。")
    if args.igv_max <= args.igv_min:
        raise ValueError("--igv-max 必须大于 --igv-min。")
    if args.fit_degree < 1:
        raise ValueError("--fit-degree 必须大于等于 1。")
    if args.equation_digits < 0:
        raise ValueError("--equation-digits 必须大于等于 0。")

    igv_ranges = parse_custom_igv_ranges(args.igv_ranges)

    return Config(
        input_path=Path(args.input),
        output_path=Path(args.output),
        plot_output_path=Path(args.plot_output) if args.plot_output else None,
        power_column=args.power_column,
        igv_column=args.igv_column,
        outlet_pressure_column=args.outlet_pressure_column,
        inlet_temperature_column=args.inlet_temperature_column,
        inlet_pressure_column=args.inlet_pressure_column,
        power_threshold=args.power_threshold,
        igv_min=args.igv_min,
        igv_max=args.igv_max,
        igv_step=args.igv_step,
        igv_ranges=igv_ranges,
        fit_degree=args.fit_degree,
        equation_digits=args.equation_digits,
    )


def parse_custom_igv_ranges(raw_ranges: str) -> tuple[IgVRange, ...] | None:
    raw_ranges = raw_ranges.strip()
    if not raw_ranges:
        return None

    if any(char in raw_ranges for char in "[]()"):
        return parse_bracketed_igv_ranges(raw_ranges)
    return parse_legacy_igv_ranges(raw_ranges)


def parse_bracketed_igv_ranges(raw_ranges: str) -> tuple[IgVRange, ...]:
    number_pattern = r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?"
    range_pattern = re.compile(
        rf"([\[\(])\s*({number_pattern})\s*(?:,|，|~|:|：|-)\s*"
        rf"({number_pattern})\s*([\]\)])"
    )

    ranges: list[IgVRange] = []
    last_end = 0
    for match in range_pattern.finditer(raw_ranges):
        separator = raw_ranges[last_end : match.start()]
        if separator.strip(" ,，;；"):
            raise ValueError(
                f"无法解析 IGV 区间 {separator.strip()!r}，"
                '请使用类似 "[60,62],(70,75]" 的格式。'
            )

        lower = float(match.group(2))
        upper = float(match.group(3))
        if upper < lower:
            raise ValueError(f"IGV 区间上限不能小于下限: {match.group(0)!r}")

        ranges.append(
            IgVRange(
                lower=lower,
                upper=upper,
                include_lower=match.group(1) == "[",
                include_upper=match.group(4) == "]",
            )
        )
        last_end = match.end()

    tail = raw_ranges[last_end:]
    if tail.strip(" ,，;；"):
        raise ValueError(
            f"无法解析 IGV 区间 {tail.strip()!r}，"
            '请使用类似 "[60,62],(70,75]" 的格式。'
        )
    if not ranges:
        raise ValueError(
            '--igv-ranges 已提供但没有解析到有效区间，请使用类似 "[60,62]" 的格式。'
        )
    return tuple(ranges)


def parse_legacy_igv_ranges(raw_ranges: str) -> tuple[IgVRange, ...]:
    ranges: list[IgVRange] = []
    normalized_ranges = raw_ranges.replace("，", ",").replace("；", ",").replace(";", ",")
    for item in normalized_ranges.split(","):
        raw_item = item.strip()
        if not raw_item:
            continue

        normalized = raw_item.replace("~", "-").replace("：", ":")
        if "-" in normalized:
            parts = normalized.split("-", 1)
        elif ":" in normalized:
            parts = normalized.split(":", 1)
        else:
            raise ValueError(
                f"无法解析 IGV 区间 {raw_item!r}，"
                '请使用类似 60-62,70-75 或 "[60,62],(70,75]" 的格式。'
            )

        if len(parts) != 2:
            raise ValueError(
                f"无法解析 IGV 区间 {raw_item!r}，"
                '请使用类似 60-62,70-75 或 "[60,62],(70,75]" 的格式。'
            )

        lower = float(parts[0].strip())
        upper = float(parts[1].strip())
        if upper < lower:
            raise ValueError(f"IGV 区间上限不能小于下限: {raw_item!r}")
        ranges.append(
            IgVRange(lower=lower, upper=upper, include_lower=True, include_upper=True)
        )

    if not ranges:
        raise ValueError("--igv-ranges 已提供但没有解析到有效区间。")
    return tuple(ranges)


def igv_range_mask(igv: pd.Series, igv_range: IgVRange) -> pd.Series:
    if igv_range.include_lower:
        lower_mask = igv >= igv_range.lower
    else:
        lower_mask = igv > igv_range.lower

    if igv_range.include_upper:
        upper_mask = igv <= igv_range.upper
    else:
        upper_mask = igv < igv_range.upper

    return lower_mask & upper_mask


def required_columns(config: Config) -> list[str]:
    return [
        config.power_column,
        config.igv_column,
        config.outlet_pressure_column,
        config.inlet_temperature_column,
        config.inlet_pressure_column,
    ]


def read_and_prepare_data(config: Config) -> pd.DataFrame:
    columns = required_columns(config)
    df = pd.read_csv(config.input_path, usecols=columns, low_memory=False)

    missing_columns = [column for column in columns if column not in df.columns]
    if missing_columns:
        raise ValueError(f"输入文件缺少字段: {', '.join(missing_columns)}")

    numeric = pd.DataFrame()
    numeric["power"] = pd.to_numeric(df[config.power_column], errors="coerce")
    numeric["igv"] = pd.to_numeric(df[config.igv_column], errors="coerce")
    numeric["outlet_pressure"] = pd.to_numeric(
        df[config.outlet_pressure_column], errors="coerce"
    )
    numeric["inlet_temperature"] = pd.to_numeric(
        df[config.inlet_temperature_column], errors="coerce"
    )
    numeric["inlet_pressure"] = pd.to_numeric(
        df[config.inlet_pressure_column], errors="coerce"
    )

    numeric = numeric.replace([np.inf, -np.inf], np.nan)
    numeric = numeric.dropna()
    numeric = numeric[numeric["inlet_pressure"] != 0].copy()
    numeric["pressure_ratio"] = (
        numeric["outlet_pressure"] * 1000.0 / numeric["inlet_pressure"]
    )

    mask = numeric["power"] > config.power_threshold
    if config.igv_ranges is None:
        mask &= (numeric["igv"] >= config.igv_min) & (numeric["igv"] < config.igv_max)
    else:
        range_mask = pd.Series(False, index=numeric.index)
        for igv_range in config.igv_ranges:
            range_mask |= igv_range_mask(numeric["igv"], igv_range)
        mask &= range_mask
    return numeric.loc[mask].copy()


def build_igv_bins(config: Config) -> list[IgVRange]:
    if config.igv_ranges is not None:
        return list(config.igv_ranges)

    bins: list[IgVRange] = []
    current = config.igv_min
    tolerance = config.igv_step / 1_000_000.0
    while current + config.igv_step <= config.igv_max + tolerance:
        upper = min(current + config.igv_step, config.igv_max)
        bins.append(
            IgVRange(
                lower=round(current, 10),
                upper=round(upper, 10),
                include_lower=True,
                include_upper=False,
            )
        )
        current = upper
    return bins


def fit_polynomial(x: pd.Series, y: pd.Series, degree: int) -> tuple[np.ndarray, float]:
    coefficients = np.polyfit(x.to_numpy(dtype=float), y.to_numpy(dtype=float), degree)
    predicted = np.polyval(coefficients, x.to_numpy(dtype=float))
    residual_sum = float(np.sum((y.to_numpy(dtype=float) - predicted) ** 2))
    total_sum = float(np.sum((y.to_numpy(dtype=float) - y.mean()) ** 2))
    r_squared = float("nan") if total_sum == 0 else 1.0 - residual_sum / total_sum
    return coefficients, r_squared


def format_float(value: float, digits: int = 8) -> str:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    return f"{value:.{digits}g}"


def format_equation(coefficients: np.ndarray, decimal_places: int) -> str:
    degree = len(coefficients) - 1
    terms: list[str] = []
    for index, coefficient in enumerate(coefficients):
        power = degree - index
        coefficient_text = f"{float(coefficient):.{decimal_places}f}"
        if power == 0:
            term = coefficient_text
        elif power == 1:
            term = f"{coefficient_text}*x"
        else:
            term = f"{coefficient_text}*x^{power}"
        terms.append(term)
    return "y = " + " + ".join(terms).replace("+ -", "- ")


def analyze_bins(config: Config, data: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    min_required = config.fit_degree + 1

    for igv_range in build_igv_bins(config):
        lower = igv_range.lower
        upper = igv_range.upper
        group = data[igv_range_mask(data["igv"], igv_range)]

        row: dict[str, object] = {
            "igv_lower": lower,
            "igv_upper": upper,
            "igv_include_lower": igv_range.include_lower,
            "igv_include_upper": igv_range.include_upper,
            "igv_range": igv_range.label,
            "sample_count": int(len(group)),
            "status": "ok",
            "fit_degree": config.fit_degree,
            "equation_digits": config.equation_digits,
            "equation": "",
            "r_squared": np.nan,
            "temperature_min": np.nan,
            "temperature_max": np.nan,
            "pressure_ratio_min": np.nan,
            "pressure_ratio_max": np.nan,
        }

        if len(group) > 0:
            row["temperature_min"] = float(group["inlet_temperature"].min())
            row["temperature_max"] = float(group["inlet_temperature"].max())
            row["pressure_ratio_min"] = float(group["pressure_ratio"].min())
            row["pressure_ratio_max"] = float(group["pressure_ratio"].max())

        if len(group) < min_required:
            row["status"] = f"样本不足，至少需要 {min_required} 个点"
            rows.append(row)
            continue

        coefficients, r_squared = fit_polynomial(
            group["inlet_temperature"], group["pressure_ratio"], config.fit_degree
        )
        row["equation"] = format_equation(coefficients, config.equation_digits)
        row["r_squared"] = r_squared
        for index, coefficient in enumerate(coefficients):
            power = config.fit_degree - index
            column = "intercept" if power == 0 else f"coef_x{power}"
            row[column] = float(coefficient)
        rows.append(row)

    return pd.DataFrame(rows)


def write_excel(results: pd.DataFrame, config: Config) -> None:
    config.output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(config.output_path, engine="openpyxl") as writer:
        results.to_excel(writer, index=False, sheet_name="fit_parameters")


def plot_results(results: pd.DataFrame, config: Config, data: pd.DataFrame) -> None:
    if config.plot_output_path is None:
        return

    try:
        import matplotlib.pyplot as plt
        from matplotlib.backends.backend_pdf import PdfPages
    except ModuleNotFoundError as exc:
        raise RuntimeError(
            "缺少 matplotlib，无法生成 PDF 图。请在 csv 环境执行: "
            "conda install -n csv matplotlib -y"
        ) from exc

    config.plot_output_path.parent.mkdir(parents=True, exist_ok=True)
    bins_per_page = 8
    usable_results = results[results["sample_count"] > 0].reset_index(drop=True)

    with PdfPages(config.plot_output_path) as pdf:
        if usable_results.empty:
            fig, ax = plt.subplots(figsize=(11.69, 8.27))
            ax.text(0.5, 0.5, "No data after filtering", ha="center", va="center")
            ax.axis("off")
            pdf.savefig(fig)
            plt.close(fig)
            return

        for start in range(0, len(usable_results), bins_per_page):
            page = usable_results.iloc[start : start + bins_per_page]
            fig, axes = plt.subplots(4, 2, figsize=(11.69, 16.54))
            axes_flat = axes.flatten()

            for axis_index, (_, result) in enumerate(page.iterrows()):
                ax = axes_flat[axis_index]
                lower = float(result["igv_lower"])
                upper = float(result["igv_upper"])
                include_lower = bool(result["igv_include_lower"])
                include_upper = bool(result["igv_include_upper"])
                igv_range = IgVRange(
                    lower=lower,
                    upper=upper,
                    include_lower=include_lower,
                    include_upper=include_upper,
                )
                group = data[igv_range_mask(data["igv"], igv_range)]

                ax.scatter(
                    group["inlet_temperature"],
                    group["pressure_ratio"],
                    s=6,
                    alpha=0.35,
                    linewidths=0,
                    label="data",
                )
                if result["status"] == "ok":
                    coefficients = []
                    for power in range(config.fit_degree, -1, -1):
                        column = "intercept" if power == 0 else f"coef_x{power}"
                        coefficients.append(float(result[column]))
                    x_min = float(group["inlet_temperature"].min())
                    x_max = float(group["inlet_temperature"].max())
                    x_line = np.linspace(x_min, x_max, 100)
                    y_line = np.polyval(np.array(coefficients), x_line)
                    ax.plot(x_line, y_line, color="#d62728", linewidth=1.5, label="fit")

                ax.set_title(
                    f"IGV {result['igv_range']} n={int(result['sample_count'])}",
                    fontsize=10,
                )
                ax.set_xlabel("Inlet temperature")
                ax.set_ylabel("Pressure ratio")
                ax.grid(True, alpha=0.25)
                ax.legend(loc="best", fontsize=8)

            for ax in axes_flat[len(page) :]:
                ax.axis("off")

            fig.tight_layout()
            pdf.savefig(fig)
            plt.close(fig)


def run_fit(config: Config) -> FitSummary:
    data = read_and_prepare_data(config)
    results = analyze_bins(config, data)
    write_excel(results, config)
    plot_results(results, config, data)

    ok_count = int((results["status"] == "ok").sum())
    total_rows = int(results["sample_count"].sum())
    return FitSummary(
        output_path=config.output_path,
        plot_output_path=config.plot_output_path,
        bin_count=len(results),
        ok_count=ok_count,
        total_rows=total_rows,
    )


def main() -> None:
    config = parse_args()
    summary = run_fit(config)
    print(f"完成: {summary.output_path}")
    if config.plot_output_path is not None:
        print(f"完成: {summary.plot_output_path}")
    print(f"IGV 分段数: {summary.bin_count}")
    print(f"成功拟合分段数: {summary.ok_count}")
    print(f"过滤后参与分段样本数: {summary.total_rows}")


if __name__ == "__main__":
    main()
