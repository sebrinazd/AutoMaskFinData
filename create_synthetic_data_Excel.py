"""使用 SDV 基于单个 Excel 工作表生成脱敏（合成）数据。

这个脚本把一份真实的 Excel 表格当作“样本”，先由 SDV 自动推断每个字段的
数据类型与统计特征，再用 GaussianCopulaSynthesizer（高斯copula合成器）学习
这些特征，最后生成一批结构相同、但每行都是虚构的新数据，可直接对外使用。

整体流程一共六步，与 ``main()`` 中的编号注释一一对应：
    1. 读取运行参数，并检查要生成的行数是否有效；
    2. 读取指定的 Excel 工作表（本流程一次只处理一个工作表）；
    3. 自动检测字段元数据，修正已知字段类型，并保存成 JSON 供人工核对；
    4. 在终端打印字段分析摘要，等待运行者确认，或打开 JSON 手工修改；
    5. 训练合成器并生成指定行数的合成数据；
    6. 创建输出目录，把合成数据写入 Excel 文件。

使用前的准备：
    先运行 ``pip install -r requirements.txt`` 安装依赖，再从项目目录运行本脚本。

默认行为：
    元数据会先保存到 ``data/_metadata.json``，并在终端展示字段类型与基础统计，
    供运行者检查确认；只有确认通过后才会真正开始训练和生成数据。
    如果是在无人值守的批处理环境里跑，可以加 ``--no-review`` 跳过这一步。

用法示例：
    python sdv_single_sheet_synthesize.py --num-rows 500
    python sdv_single_sheet_synthesize.py --filepath data/客户表.xlsx \
        --sheet-names Sheet1 --num-rows 200 --no-review

注意：
    合成数据只保留原表的字段结构和统计规律，不会复制任何一行的真实取值，
    因此可以放心用于演示、测试或对外共享；但它不适合作为真实业务的统计
    依据，因为它只是“看起来像”原始数据。
"""

import argparse
import os
import subprocess
import sys
from pathlib import Path

import pandas as pd
from sdv.io.local import ExcelHandler
from sdv.metadata import Metadata
from sdv.single_table import GaussianCopulaSynthesizer


# ---------------------------------------------------------------------------
# 默认配置：命令行未指定时，全部回退到这里定义的值。
# 这些常量集中放在文件顶部，方便一次性调整项目内的常用路径和行数。
# ---------------------------------------------------------------------------

# 待脱敏的原始 Excel 文件；脚本假定它放在项目的 data 目录下。
FILEPATH = Path("data/rawdata.xlsx")

# 要读取的工作表名称列表；本流程只处理一个工作表，所以列表长度为 1。
SHEET_NAMES = ["Sheet1"]

# 合成数据的输出路径；文件不存在时会自动创建。
OUTPUTFILEPATH = Path("data/rawdata_synthetic.xlsx")

# 元数据 JSON 的保存路径；这是人工核对字段类型的中间产物。
METADATA_FILEPATH = Path("data/_metadata.json")

# 默认生成的合成数据行数；可通过 --num-rows 覆盖。
NUM_ROWS = 100


def parse_args() -> argparse.Namespace:
    """读取命令行参数；未指定时使用脚本顶部的默认配置。

    所有参数的默认值都来自上面的模块级常量，因此只需改常量即可改变
    整个项目的默认行为，不必逐个修改命令行。

    返回:
        argparse.Namespace: 包含 filepath、sheet_names、outputfilepath、
        metadata_filepath、num_rows、no_review 六个属性。
    """
    # description 会出现在 --help 输出顶部，用一句话说明脚本用途。
    parser = argparse.ArgumentParser(description="从 Excel 工作表生成合成数据。")
    parser.add_argument(
        "--filepath",
        type=Path,
        default=FILEPATH,
        help=f"输入的 Excel 文件路径（默认：{FILEPATH}）；应当包含真实数据，只读不写。",
    )
    parser.add_argument(
        "--sheet-names",
        nargs="+",
        default=SHEET_NAMES,
        help=(
            "要读取的工作表名称（默认："
            f"{'、'.join(SHEET_NAMES)}）；可以写多个，但当前流程要求只指定一个，"
            "否则会在读取后被拒绝。"
        ),
    )
    parser.add_argument(
        "--outputfilepath",
        type=Path,
        default=OUTPUTFILEPATH,
        help=f"合成数据的输出路径（默认：{OUTPUTFILEPATH}）；已存在时会被覆盖。",
    )
    parser.add_argument(
        "--metadata-filepath",
        type=Path,
        default=METADATA_FILEPATH,
        help=(
            f"元数据 JSON 的保存路径（默认：{METADATA_FILEPATH}）；"
            "该文件记录每个字段被推断出的类型，可手工编辑。"
        ),
    )
    parser.add_argument(
        "--num-rows",
        type=int,
        default=NUM_ROWS,
        help=f"要生成的合成数据行数（默认：{NUM_ROWS}）；必须为正整数。",
    )
    parser.add_argument(
        "--no-review",
        action="store_true",
        help="跳过交互式元数据检查；适合脚本自动运行，但请先确认字段类型推断正确。",
    )
    return parser.parse_args()


def correct_metadata(metadata: Metadata, table_name: str, column_names: set[str]) -> None:
    """修正已知列的 SDV 类型，并验证元数据结构。

    SDV 自动推断出的类型并不总是符合业务意图，这里针对本项目已知的两列
    做保守修正，其余字段保持自动推断结果不变：

    * ``索引``：改标为 ``id``，让合成器把它当标识符处理，
      避免它被当成数值参与拟合而生成出无意义的序号。
    * ``摘要``：改标为 ``categorical``，把长文本当作类别来采样，
      比按自由文本生成更稳定，也不会凭空编造内容。

    另外，若自动检测把主键安在了上述任一列上，会先移除主键标记，
    否则后续把该列改成 id / categorical 时会与主键约束冲突。

    参数:
        metadata: SDV 的元数据对象，函数会就地修改它。
        table_name: 当前工作表的表名，用于定位元数据中的对应条目。
        column_names: 工作表的全部列名，用于判断需要修正的列是否存在。
    """
    # 取出该工作表的元数据字典，里面记录 primary_key 和 columns 等信息。
    table_metadata = metadata.to_dict()["tables"][table_name]

    # 只关心这两列；取交集可以兼容缺少某列的工作表，避免 KeyError。
    corrected_columns = {"索引", "摘要"}.intersection(column_names)

    # 这些列若被推断成主键，会和下面要设置的类型冲突，所以先移除主键标记。
    if corrected_columns and table_metadata.get("primary_key") is not None:
        metadata.remove_primary_key(table_name=table_name)

    # 「索引」按标识符处理：只保证唯一性，不参与数值分布拟合。
    if "索引" in column_names:
        metadata.update_column(
            table_name=table_name,
            column_name="索引",
            sdtype="id",
        )

    # 「摘要」按类别处理：从已有取值中采样，而不是自由生成新文本。
    if "摘要" in column_names:
        metadata.update_column(
            table_name=table_name,
            column_name="摘要",
            sdtype="categorical",
        )

    # 校验元数据的结构是否自洽（例如类型名合法、主键存在等），
    # 校验不通过会在这里直接报错，避免带着错误配置进入训练阶段。
    metadata.validate()


def open_with_default_app(filepath: Path) -> None:
    """使用操作系统默认程序打开元数据 JSON 文件。

    用于 ``review_metadata`` 中的高级修改流程：让运行者在自己熟悉的
    编辑器里改 JSON，脚本这边等到按 Enter 后重新加载并校验。

    参数:
        filepath: 要打开的元数据 JSON 路径。
    """
    if sys.platform == "win32":
        # Windows 用 os.startfile，等价于在资源管理器里双击。
        os.startfile(str(filepath))
    elif sys.platform == "darwin":
        # macOS 用 open 命令交给系统默认应用处理。
        subprocess.Popen(["open", str(filepath)])
    else:
        # 其余平台（主要是 Linux）用 xdg-open 走桌面默认关联。
        subprocess.Popen(["xdg-open", str(filepath)])


def display_metadata_summary(
    metadata: Metadata,
    table_name: str,
    table_data: pd.DataFrame,
) -> None:
    """显示字段类型和基础统计信息，不展示字段的实际取值。

    这一步的目的只是让运行者确认“字段被理解成什么类型”，因此刻意只打印
    类型、空值数量、唯一值数量等汇总指标，不会输出任何真实内容，
    既避免刷屏，也避免把原始数据打印到终端日志里。

    每个字段会打印四行：
        1. 序号与字段名；
        2. SDV 类型与 pandas 读取后的类型；
        3. 空值数量与占比、唯一值数量、元数据里的空值设置；
        4. 标记信息（是否主键、是否可能包含个人信息）。

    参数:
        metadata: 当前生效的元数据对象。
        table_name: 工作表名称，用于在标题和元数据中定位。
        table_data: 该工作表的原始数据，用于统计行数、空值和唯一值。
    """
    table_metadata = metadata.to_dict()["tables"][table_name]
    primary_key = table_metadata.get("primary_key")
    total_rows = len(table_data)

    print(f"\n字段分析结果：工作表「{table_name}」，共 {total_rows} 行")
    print("-" * 72)

    # 逐个字段输出，序号从 1 开始，便于运行者对照 JSON 手工修改。
    for index, column_name in enumerate(table_data.columns, start=1):
        column_metadata = table_metadata["columns"].get(column_name, {})
        series = table_data[column_name]

        # 空值数量与占比：占比用总行数做分母，便于判断该字段是否稀疏。
        missing_count = int(series.isna().sum())
        missing_rate = missing_count / total_rows if total_rows else 0

        # 唯一值数量（忽略空值），可粗略判断是类别型还是高基数型字段。
        unique_count = int(series.nunique(dropna=True))

        # 元数据里的空值设置可能为空（未指定），此时显示“未指定”。
        nullable = column_metadata.get("range_is_nullable")
        nullable_label = {True: "允许", False: "不允许"}.get(nullable, "未指定")

        # 汇总需要提醒运行者注意的标记，正常情况下显示“无”。
        flags = []
        if column_name == primary_key:
            flags.append("主键")
        if column_metadata.get("pii"):
            flags.append("可能包含个人信息")
        flags_label = "、".join(flags) if flags else "无"
        sdtype = column_metadata.get("sdtype", "未配置")

        print(f"{index}. {column_name}")
        print(f"   SDV 类型：{sdtype} | 读取后类型：{series.dtype}")
        print(
            f"   空值：{missing_count} ({missing_rate:.1%}) | "
            f"唯一值：{unique_count} | 元数据空值设置：{nullable_label}"
        )
        print(f"   标记：{flags_label}")

    print("-" * 72)


def review_metadata(
    metadata_filepath: Path,
    table_name: str,
    table_data: pd.DataFrame,
) -> Metadata:
    """让运行者确认元数据，或编辑 JSON 后重新加载并校验。

    交互循环有三种出口：

    * 输入 ``Y``：校验通过后返回元数据，脚本继续训练并生成数据；
    * 输入 ``E``：用系统默认程序打开 JSON，保存后按 Enter，
      脚本重新加载并校验，然后回到本摘要界面继续确认（可反复修改）；
    * 输入 ``N``：直接终止运行，不产生任何合成数据。

    参数:
        metadata_filepath: 元数据 JSON 的路径，用于加载和打开编辑。
        table_name: 工作表名称，用于打印摘要。
        table_data: 该工作表的原始数据，用于打印摘要中的统计信息。

    返回:
        Metadata: 已通过校验、可以交给合成器使用的元数据对象。
    """
    metadata = Metadata.load_from_json(str(metadata_filepath))

    # 无限循环，直到用户明确选择 Y 或 N 才退出。
    while True:
        display_metadata_summary(metadata, table_name, table_data)

        # 统一转成小写并去掉首尾空格，避免大小写或误敲空格导致判断失败。
        choice = input(
            "\n输入 Y 确认并继续，输入 E 打开 JSON 高级修改，输入 N 取消运行 [Y/E/N]: "
        ).strip().lower()

        if choice == "y":
            # 确认前再校验一次，防止文件在展示之后被外部改动。
            metadata.validate()
            return metadata

        if choice == "e":
            # 打开编辑器后阻塞等待，运行者保存并回车，再重新加载校验。
            open_with_default_app(metadata_filepath)
            input("请保存 JSON 修改后按 Enter 继续校验...")
            metadata = Metadata.load_from_json(str(metadata_filepath))
            # 这里若校验失败会抛出异常，提示修改有问题，需重新运行脚本修正。
            metadata.validate()
            print("元数据校验通过。")
            continue

        if choice == "n":
            # 用 SystemExit 明确表示“用户主动取消”，不产生任何输出文件。
            raise SystemExit("已取消运行。")

        # 输入不在预期范围内时提示重试，不改变当前状态。
        print("输入无效，请输入 Y、E 或 N。")


def main() -> None:
    """按六步流程执行：读参数、读数据、建元数据、人工确认、训练、落盘。"""
    # 步骤 1：读取运行参数，并检查生成行数是否有效。
    # 这里先做参数校验，是为了在读取整份 Excel 之前就快速失败，
    # 避免用户等了很久才因为一个笔误（比如 --num-rows 0）而报错。
    args = parse_args()
    if args.num_rows <= 0:
        raise ValueError("--num-rows 必须大于 0。")

    # 步骤 2：读取指定的 Excel 工作表；当前模型流程只支持单个工作表。
    # ExcelHandler 会把每个工作表读成一个 DataFrame，并放进「表名 -> 数据」字典。
    # 之所以只允许一个工作表，是因为下面的 GaussianCopulaSynthesizer 实例
    # 只绑定一份元数据，多表场景需要换用多表合成器。
    real_data = ExcelHandler().read(
        filepath=str(args.filepath),
        sheet_names=args.sheet_names,
    )
    if len(real_data) != 1:
        raise ValueError(
            "GaussianCopulaSynthesizer 在此脚本中只处理一个工作表；"
            "请在 --sheet-names 中指定一个工作表。"
        )

    # 从字典中取出唯一的表名和对应的数据，后续步骤都围绕这一张表展开。
    table_name, table_data = next(iter(real_data.items()))

    # 步骤 3：自动检测字段元数据，修正已知字段类型并保存 JSON。
    # detect_from_dataframes 会根据每列的取值推断 sdtype（如数值、类别、日期），
    # 但推断结果不一定符合业务意图，因此紧接着调用 correct_metadata 做定向修正。
    # 保存成 JSON 有两个作用：一是留下可复查、可版本管理的记录，
    # 二是让运行者能在下一步直接用编辑器修改，而不必改代码。
    metadata = Metadata.detect_from_dataframes(real_data)
    correct_metadata(metadata, table_name, set(table_data.columns))

    # 确保输出目录存在，否则保存 JSON 时会因为目录缺失而报错。
    args.metadata_filepath.parent.mkdir(parents=True, exist_ok=True)

    # mode="overwrite" 表示每次运行都覆盖旧文件，避免残留上一次的过期配置。
    metadata.save_to_json(str(args.metadata_filepath), mode="overwrite")
    print(f"元数据已保存到：{args.metadata_filepath}")

    # 步骤 4：展示字段分析摘要，等待确认或编辑后再继续。
    # 加 --no-review 时跳过这段交互，直接使用上一步自动生成的元数据；
    # 交互流程里若用户选择取消（N），脚本会在这里终止，不会训练模型。
    if not args.no_review:
        metadata = review_metadata(args.metadata_filepath, table_name, table_data)

    # 步骤 5：训练合成器并生成指定行数的合成数据。
    # fit 阶段学习各字段的边缘分布以及字段之间的相关性；
    # sample 阶段按学到的规律重新采样，因此每行都是新造的，
    # 不会与原始数据的任何一行完全相同。
    synthesizer = GaussianCopulaSynthesizer(metadata)
    synthesizer.fit(real_data)
    synthetic_data = synthesizer.sample(num_rows=args.num_rows)

    # 步骤 6：创建输出目录，并将合成数据写入 Excel 文件。
    # sample 返回的同样是「表名 -> 数据」字典，这里按表名取出后写入；
    # index=False 表示不写 pandas 的行号，让输出文件保持干净的表格结构。
    args.outputfilepath.parent.mkdir(parents=True, exist_ok=True)
    synthetic_data[table_name].to_excel(args.outputfilepath, index=False)
    print(f"合成数据已保存到：{args.outputfilepath}")


if __name__ == "__main__":
    # 仅在直接运行脚本时执行主流程；被其他模块 import 时不会自动跑一遍。
    main()
