from __future__ import annotations

import argparse
from pathlib import Path

from .spec_builder import generate_all


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="dataset-spec",
        description="Generate dataset spec outputs (CSV/HTML/XLSX) from an input CSV",
    )
    parser.add_argument("--input", required=True, help="Input CSV file path")
    parser.add_argument("--outdir", default="output", help="Output directory (default: output)")
    parser.add_argument("--name", default="dataset_spec", help="Output file prefix")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    input_csv = Path(args.input).expanduser().resolve()
    out_dir = Path(args.outdir).expanduser().resolve()

    if not input_csv.exists():
        raise FileNotFoundError(f"Input CSV not found: {input_csv}")

    outputs = generate_all(input_csv=input_csv, out_dir=out_dir, output_prefix=args.name)
    print("Generated files:")
    for k, v in outputs.items():
        print(f"- {k}: {v}")


if __name__ == "__main__":
    main()
