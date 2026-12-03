import argparse
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font
from sdv.io.local import ExcelHandler
from sdv.metadata import Metadata
from sdv.single_table import GaussianCopulaSynthesizer

FILEPATH = Path("data/rawdata.xlsx")
SHEET_NAMES = ["Sheet1"]
OUTPUTFILEPATH = Path("data/rawdata_synthetic.xlsx")
METADATA_FILEPATH = Path("data/_metadata.json")
NUM_ROWS = 100

PII_OPTIONS = {
    "1": ("保类别脱敏（保留分布，替换为脱敏标签）", "preserve_category", None),
    "2": ("公司/机构名称", "company", {"pii": True}),
    "3": ("个人姓名", "name", {"pii": True}),
    "4": ("银行账号/卡号", "iban", {"pii": True}),
    "5": ("电话号码", "phone_number", {"pii": True}),
    "6": ("电子邮箱", "email", {"pii": True}),
    "7": ("地址", "address", {"pii": True}),
    "8": ("通用编号/凭证号（唯一ID）", "id", None),
    "9": ("自定义前缀编号", "custom_id", None),
}

NON_PII_OPTIONS = {
    "1": ("类别型 (categorical)", "categorical"),
    "2": ("数值型 (numerical)", "numerical"),
    "3": ("日期时间型 (datetime)", "datetime"),
    "4": ("布尔型 (boolean)", "boolean"),
}

KEYWORD_HINTS = [
    (["账户", "户名", "公司", "单位", "供应商", "客户", "收款方", "付款方", "机构", "部门"], "2"),
    (["姓名", "经办", "审批", "制单", "联系人", "法人", "员工"], "3"),
    (["账号", "卡号", "银行卡", "iban"], "4"),
    (["电话", "手机", "座机", "联系方式"], "5"),
    (["邮箱", "邮件", "email"], "6"),
    (["地址", "住址", "所在地"], "7"),
    (["凭证", "发票", "单号", "编号", "索引", "流水号", "id"], "8"),
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--filepath", type=Path, default=FILEPATH)
    parser.add_argument("--sheet-names", nargs="+", default=SHEET_NAMES)
    parser.add_argument("--outputfilepath", type=Path, default=OUTPUTFILEPATH)
    parser.add_argument("--metadata-filepath", type=Path, default=METADATA_FILEPATH)
    parser.add_argument("--num-rows", type=int, default=NUM_ROWS)
    parser.add_argument("--no-review", action="store_true")
    return parser.parse_args()


def recommend_option(column_name: str, unique_count: int, total_rows: int) -> str:
    if total_rows > 0 and unique_count <= 20 and unique_count / total_rows <= 0.3:
        return "1"
    lower_name = column_name.lower()
    for keywords, option_key in KEYWORD_HINTS:
        if any(kw in lower_name for kw in keywords):
            return option_key
    return "8"


def display_columns(metadata: Metadata, table_name: str, table_data: pd.DataFrame) -> list[str]:
    table_meta = metadata.to_dict()["tables"][table_name]
    total_rows = len(table_data)
    columns = list(table_data.columns)

    print(f"\n工作表「{table_name}」共 {total_rows} 行，字段如下：")
    print("-" * 72)
    for idx, col in enumerate(columns, start=1):
        col_meta = table_meta["columns"].get(col, {})
        sdtype = col_meta.get("sdtype", "未配置")
        series = table_data[col]
        missing = int(series.isna().sum())
        unique = int(series.nunique(dropna=True))
        print(f"{idx}. {col} | 当前类型: {sdtype} | 唯一值: {unique} | 空值: {missing}")
    print("-" * 72)
    return columns


def select_columns(columns: list[str], prompt: str, allow_empty: bool = True) -> list[str]:
    while True:
        raw = input(prompt).strip()
        if not raw:
            if allow_empty:
                return []
            print("请至少输入一个字段序号。")
            continue
        tokens = raw.replace("，", ",").replace(",", " ").split()
        try:
            indices = [int(t) for t in tokens]
            if any(i < 1 or i > len(columns) for i in indices):
                raise ValueError
            seen = []
            for i in indices:
                col = columns[i - 1]
                if col not in seen:
                    seen.append(col)
            return seen
        except ValueError:
            print(f"输入无效，请输入 1 到 {len(columns)} 之间的数字。")


def configure_single_pii_rule(col: str, table_data: pd.DataFrame) -> tuple[dict, bool]:
    total_rows = len(table_data)
    unique_count = int(table_data[col].nunique(dropna=True))
    rec_key = recommend_option(col, unique_count, total_rows)
    rec_label = PII_OPTIONS[rec_key][0]

    print(f"\n字段「{col}」（唯一值: {unique_count}），请选择脱敏方式：")
    for key, (label, _, _) in PII_OPTIONS.items():
        mark = " [推荐]" if key == rec_key else ""
        print(f"  {key}. {label}{mark}")

    while True:
        choice = input(f"请输入选项编号（直接回车采用推荐 {rec_key}. {rec_label}）：").strip()
        if not choice:
            choice = rec_key
        if choice not in PII_OPTIONS:
            print("选项无效，请重新输入。")
            continue

        _, mode, extra = PII_OPTIONS[choice]
        if mode == "preserve_category":
            return {"sdtype": "categorical"}, True
        if mode == "custom_id":
            prefix = input(f"请输入字段「{col}」的前缀（默认 {col}_）：").strip() or f"{col}_"
            return {"sdtype": "id", "regex_format": f"{prefix}[0-9]{{6}}"}, False

        config = {"sdtype": mode}
        if extra:
            config.update(extra)
        return config, False


def configure_single_non_pii_rule(col: str) -> dict:
    print(f"\n字段「{col}」，请选择常规合成类型：")
    for key, (label, _) in NON_PII_OPTIONS.items():
        print(f"  {key}. {label}")

    while True:
        choice = input("请输入选项编号：").strip()
        if choice in NON_PII_OPTIONS:
            _, sdtype = NON_PII_OPTIONS[choice]
            return {"sdtype": sdtype}
        print("选项无效，请重新输入。")


def configure_pii_rules(
    pii_columns: list[str],
    table_data: pd.DataFrame,
) -> tuple[dict[str, dict], set[str]]:
    column_updates: dict[str, dict] = {}
    preserve_category_cols: set[str] = set()

    for col in pii_columns:
        config, is_preserve = configure_single_pii_rule(col, table_data)
        column_updates[col] = config
        if is_preserve:
            preserve_category_cols.add(col)

    return column_updates, preserve_category_cols


def edit_columns(
    columns: list[str],
    table_data: pd.DataFrame,
    preserve_category_cols: set[str],
) -> tuple[dict[str, dict], set[str]]:
    target_cols = select_columns(
        columns,
        "\n请输入要修改的字段序号，用逗号或空格分隔：",
        allow_empty=False,
    )
    column_updates: dict[str, dict] = {}
    updated_preserve = set(preserve_category_cols)

    for col in target_cols:
        print(f"\n正在修改字段「{col}」，请选择要修改的要素：")
        print("  1. 脱敏方式（设为/修改 PII 脱敏或保类别脱敏）")
        print("  2. 常规合成类型（取消脱敏，按普通字段合成）")
        while True:
            mode = input("请输入选项编号 [1/2]：").strip()
            if mode == "1":
                config, is_preserve = configure_single_pii_rule(col, table_data)
                column_updates[col] = config
                if is_preserve:
                    updated_preserve.add(col)
                else:
                    updated_preserve.discard(col)
                break
            if mode == "2":
                column_updates[col] = configure_single_non_pii_rule(col)
                updated_preserve.discard(col)
                break
            print("输入无效，请输入 1 或 2。")

    return column_updates, updated_preserve


def apply_column_updates(
    metadata: Metadata,
    table_name: str,
    column_updates: dict[str, dict],
) -> Metadata:
    meta_dict = metadata.to_dict()
    table_meta = meta_dict["tables"][table_name]
    primary_key = table_meta.get("primary_key")

    for col, new_config in column_updates.items():
        if primary_key == col and new_config.get("sdtype") != "id":
            table_meta.pop("primary_key", None)
        table_meta["columns"][col] = new_config

    updated_metadata = Metadata.load_from_dict(meta_dict)
    updated_metadata.validate()
    return updated_metadata


def display_final_summary(
    metadata: Metadata,
    table_name: str,
    table_data: pd.DataFrame,
    preserve_category_cols: set[str],
) -> None:
    table_meta = metadata.to_dict()["tables"][table_name]
    print(f"\n最终脱敏方案确认（工作表：{table_name}）：")
    print("-" * 72)
    for idx, col in enumerate(table_data.columns, start=1):
        col_meta = table_meta["columns"].get(col, {})
        sdtype = col_meta.get("sdtype", "未配置")
        if col in preserve_category_cols:
            tag = "保类别脱敏"
        elif col_meta.get("pii") or sdtype == "id":
            tag = "PII替换"
        else:
            tag = "常规合成"
        print(f"{idx}. {col} | 类型: {sdtype} | 方式: {tag}")
    print("-" * 72)


def save_metadata(metadata: Metadata, filepath: Path) -> None:
    filepath.parent.mkdir(parents=True, exist_ok=True)
    metadata.save_to_json(str(filepath), mode="overwrite")
    print(f"\n元数据已保存到：{filepath}")


def mask_preserved_categories(
    synthetic_df: pd.DataFrame,
    real_df: pd.DataFrame,
    preserve_category_cols: set[str],
) -> pd.DataFrame:
    result = synthetic_df.copy()
    for col in preserve_category_cols:
        real_values = pd.Series(real_df[col].dropna().unique()).tolist()
        mapping = {val: f"{col}_{i}" for i, val in enumerate(real_values, start=1)}
        result[col] = result[col].map(lambda x: mapping.get(x, x) if pd.notna(x) else x)
    return result


def save_to_excel(df: pd.DataFrame, filepath: Path, sheet_name: str) -> None:
    filepath.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        worksheet = writer.sheets[sheet_name]
        font = Font(name="Segoe UI", size=10)
        for row in worksheet.iter_rows():
            for cell in row:
                cell.font = font


def main() -> None:
    args = parse_args()
    if args.num_rows <= 0:
        raise ValueError("--num-rows 必须大于 0。")

    real_data = ExcelHandler().read(
        filepath=str(args.filepath),
        sheet_names=args.sheet_names,
    )
    if len(real_data) != 1:
        raise ValueError("当前流程只支持单个工作表。")

    table_name, table_data = next(iter(real_data.items()))
    metadata = Metadata.detect_from_dataframes(real_data)
    preserve_category_cols: set[str] = set()
    columns = list(table_data.columns)

    if not args.no_review:
        display_columns(metadata, table_name, table_data)
        pii_columns = select_columns(
            columns,
            "\n请输入需要脱敏(PII)的字段序号，用逗号或空格分隔（直接回车表示无）：",
            allow_empty=True,
        )
        if pii_columns:
            column_updates, preserve_category_cols = configure_pii_rules(pii_columns, table_data)
            metadata = apply_column_updates(metadata, table_name, column_updates)

    save_metadata(metadata, args.metadata_filepath)

    if not args.no_review:
        while True:
            display_final_summary(metadata, table_name, table_data, preserve_category_cols)
            confirm = input("\n输入 Y 确认并继续，输入 E 修改字段方案 [Y/E]: ").strip().lower()
            if confirm == "y":
                break
            if confirm == "e":
                column_updates, preserve_category_cols = edit_columns(
                    columns,
                    table_data,
                    preserve_category_cols,
                )
                metadata = apply_column_updates(metadata, table_name, column_updates)
                save_metadata(metadata, args.metadata_filepath)
                continue
            print("输入无效，请输入 Y 或 E。")

    synthesizer = GaussianCopulaSynthesizer(metadata)
    synthesizer.fit(real_data)
    synthetic_data = synthesizer.sample(num_rows=args.num_rows)

    output_df = mask_preserved_categories(
        synthetic_data[table_name],
        table_data,
        preserve_category_cols,
    )

    save_to_excel(output_df, args.outputfilepath, table_name)
    print(f"合成数据已保存到：{args.outputfilepath}")


if __name__ == "__main__":
    main()
