"""Read data from an Excel workbook and draw a Matplotlib chart."""

from __future__ import annotations

import argparse
from pathlib import Path

try:
    import matplotlib.pyplot as plt
    import pandas as pd
except ModuleNotFoundError as error:
    raise SystemExit(
        "Missing dependency. Install it with: "
        "python3 -m pip install pandas matplotlib openpyxl"
    ) from error


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read an .xlsx file and plot one or more numeric columns."
    )
    parser.add_argument("xlsx", type=Path, help="Path to the .xlsx file")
    parser.add_argument("--sheet", default=0, help="Sheet name or zero-based index")
    parser.add_argument("--x", help="Column to use as the x-axis")
    parser.add_argument(
        "--y",
        nargs="+",
        help="Columns to plot; defaults to all numeric columns except --x",
    )
    parser.add_argument("--title", help="Chart title")
    parser.add_argument("--output", type=Path, help="Save the chart instead of showing it")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if not args.xlsx.is_file() or args.xlsx.suffix.lower() != ".xlsx":
        raise SystemExit(f"Not a valid .xlsx file: {args.xlsx}")

    sheet = int(args.sheet) if str(args.sheet).isdigit() else args.sheet
    data = pd.read_excel(args.xlsx, sheet_name=sheet)
    if data.empty:
        raise SystemExit("The selected worksheet contains no data.")

    x_column = args.x
    if x_column and x_column not in data.columns:
        raise SystemExit(f"Unknown x-axis column: {x_column}")

    y_columns = args.y or data.select_dtypes(include="number").columns.tolist()
    if x_column in y_columns:
        y_columns.remove(x_column)
    missing = [column for column in y_columns if column not in data.columns]
    if missing:
        raise SystemExit(f"Unknown y-axis column(s): {', '.join(missing)}")
    if not y_columns:
        raise SystemExit("No numeric columns are available to plot. Use --y to select columns.")

    axis = data.plot(x=x_column, y=y_columns, marker="o", figsize=(10, 6))
    axis.set_title(args.title or args.xlsx.stem)
    axis.set_xlabel(x_column or "Row")
    axis.set_ylabel("Value")
    axis.grid(True, alpha=0.3)
    plt.tight_layout()

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        plt.savefig(args.output, dpi=150, bbox_inches="tight")
        print(f"Chart saved to: {args.output}")
    else:
        plt.show()


if __name__ == "__main__":
    main()
