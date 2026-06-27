"""
账单管理
"""

from pathlib import Path
import pandas
from typing import Dict, List
import math
import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter
from copy import copy

# 映射
POSSIBLE_CUSTOMER_COLUMNS = ["寄件客户", "归属"]
HJL_LIST = ["辽宁省", "吉林省", "黑龙江省"]


class BillManager:
    """
    账单管理器类，负责读取总表数据，筛选客户数据，并保存客户账单
    """

    def __init__(self, file_path: Path):
        self.file_path = file_path
        self.all_data: Dict[str, pandas.DataFrame] = {}
        self.sheet_styles = {}  # 存储每一页样式
        self.load_all_sheets()

    def load_all_sheets(self):
        """
        读取Excel文件中的所有表格并清洗列名,并且读取表格的样式
        """
        raw_dict = pandas.read_excel(io=self.file_path, sheet_name=None)

        # 读取原文件样式
        from openpyxl import load_workbook

        wb_template = load_workbook(self.file_path, data_only=True)

        for name, dataframe in raw_dict.items():
            dataframe.columns = [str(col).strip() for col in dataframe.columns]
            target_id_cols = ["运单号", "大包号", "单号", "结算单号"]
            for col in target_id_cols:
                if col in dataframe.columns:
                    dataframe[col] = (
                        dataframe[col].astype(str).str.replace(r"\.0$", "", regex=True)
                    )

            self.all_data[name] = dataframe

            # 读取样式
            ws_template = wb_template[name]  # 读取模板中的样式
            col_widths = {}
            for col_letter, col_dim in ws_template.column_dimensions.items():
                col_widths[col_letter] = col_dim.width

            # 抓取第一行（表头）的完整样式
            header_styles = []
            for cell in ws_template[1]:
                header_styles.append(
                    {
                        "fill": copy(cell.fill),
                        "font": copy(cell.font),
                        "border": copy(cell.border),
                        "alignment": copy(cell.alignment),
                    }
                )

            self.sheet_styles[name] = {"widths": col_widths, "header": header_styles}
        wb_template.close()

    def get_customer_list(self) -> List[str]:
        """
        获取不重复的寄件客户名称
        """
        if "运费" not in self.all_data:
            raise ValueError("运费表格不存在")
        customers_list = self.all_data["运费"]["寄件客户"].dropna().unique().tolist()

        return list(customers_list)

    def get_month_from_data(self, dataframe: pandas.DataFrame) -> str:
        """从‘业务时间’列提取月份字符串"""
        if "业务时间" not in dataframe.columns:
            return "X"  # 如果没读到，返回一个占位符防止报错

        first_time = dataframe["业务时间"].iloc[0]
        if pandas.isna(first_time):
            clean_df = dataframe.dropna(subset=["业务时间"])
            if clean_df.empty:
                return "X"
            first_time = clean_df["业务时间"].iloc[0]

        date_obj = pandas.to_datetime(first_time)
        return str(date_obj.month)

    def filter_data_for_customer(
        self, customer_name: str
    ) -> Dict[str, pandas.DataFrame]:
        """
        筛选出指定客户的运费，综合费等数据
        返回一个结构和all_data相同的字典，但只包含指定客户的数据
        """
        customer_sheets = {}

        for sheet_name, dataframe in self.all_data.items():
            target = None
            for col in POSSIBLE_CUSTOMER_COLUMNS:
                if col in dataframe.columns:
                    target = col
                    break
            if target:
                filter_dataframe = dataframe[dataframe[target] == customer_name]
                filter_dataframe = filter_dataframe.dropna(how="all")
                customer_sheets[sheet_name] = filter_dataframe.copy()
            else:
                customer_sheets[sheet_name] = dataframe.dropna(how="all").copy()
        return customer_sheets

    def calculate_summary(
        self,
        customer_sheets: Dict[str, pandas.DataFrame],
        month: int,
        use_hjl_charge: bool,
    ) -> pandas.DataFrame:
        """
        根据客户的各个表格数据计算汇总信息
        """
        # 运费模块
        freight_data = customer_sheets["运费"]
        total_count = len(freight_data)
        total_freight_final_payment = freight_data["运费尾款"].sum()
        total_face_single_model = freight_data["面单款"].sum()

        # 运费合计：
        total_freight = freight_data["运费合计"].sum()

        # 综合费模块
        comprehensive_fee_data = customer_sheets["综合费"]
        total_comprehensive_fee = comprehensive_fee_data["支出(元)"].sum()

        # 中心异形件加收模块
        alien_fee_data = customer_sheets["中心异形件加收"]
        total_alien_count = len(alien_fee_data)
        alien_fee = 0
        if not alien_fee_data.empty and "金额" in alien_fee_data.columns:
            alien_fee = alien_fee_data["金额"].sum()
        else:
            # 如果没表或者没这列，日志打印一下方便调试，界面不报错
            # print("提示：未发现‘中心异形件加收’数据或‘金额’列")
            alien_fee = 0
            total_alien_count = 0

        summary_data = [
            {"类目": "发件量", "件数": total_count, "金额": None},
            {"类目": "运费合计", "件数": None, "金额": total_freight},
            {"类目": "面单款", "件数": None, "金额": total_face_single_model},
            {
                "类目": f"{month}月运费尾款",
                "件数": None,
                "金额": total_freight_final_payment,
            },
            {"类目": "综合费", "件数": None, "金额": total_comprehensive_fee},
            {"类目": "中心异形件加收", "件数": total_alien_count, "金额": alien_fee},
        ]
        # 黑吉辽6%限量
        extra_charge = 0
        if use_hjl_charge:
            hjl_dataframe = freight_data[
                freight_data["目的省份"].str.strip().isin(HJL_LIST)
            ]
            actual_hjl_count = len(hjl_dataframe)

            hjl_limit = math.floor(total_count * 0.06)
            over_count = max(actual_hjl_count - hjl_limit, 0)
            extra_charge = over_count * 1
            summary_data.extend(
                [
                    {"类目": "黑吉辽6%限量", "件数": hjl_limit, "金额": None},
                    {"类目": "黑吉辽发件量", "件数": actual_hjl_count, "金额": None},
                    {
                        "类目": "黑吉辽超量加收1元/票",
                        "件数": None,
                        "金额": extra_charge,
                    },
                ]
            )
        summary_data.extend(
            [
                {"类目": "其他费用（待定）", "件数": None, "金额": None},
                {
                    "类目": f"{month}月应结费用",
                    "件数": None,
                    "金额": total_comprehensive_fee
                    + alien_fee
                    + extra_charge
                    + total_freight_final_payment,
                },
            ]
        )
        return pandas.DataFrame(summary_data)

    def _apply_excel_style(self, writer, sheet_name):
        """
        美化函数：实现样式精准克隆，并杜绝下方出现空白行（格式残留）
        """

        workbook = writer.book
        worksheet = workbook[sheet_name]

        max_r = worksheet.max_row
        max_c = worksheet.max_column

        # 汇总页特殊处理（手动设样式，同样限制边界）
        if sheet_name == "汇总":
            thin_side = Side(style="thin")
            border = Border(
                left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
            )
            alignment = Alignment(horizontal="center", vertical="center")
            # 限制在 max_r 和 max_c 范围内
            for row in worksheet.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
                for cell in row:
                    cell.border = border
                    cell.alignment = alignment
            worksheet.column_dimensions["A"].width = 25
            worksheet.column_dimensions["C"].width = 15
            return

        # --- 明细页：从 self.sheet_styles 中精准克隆格式 ---
        style_info = self.sheet_styles.get(sheet_name)
        if not style_info:
            return

        # 1. 还原列宽（只还原存在的列）
        for col_letter, width in style_info["widths"].items():
            if width:
                worksheet.column_dimensions[col_letter].width = width

        # 2. 还原表头样式（第一行）并使用 copy
        # 这样可以完整复刻原表表头的颜色、字体和粗细
        for col_idx, style in enumerate(style_info["header"], 1):
            if col_idx <= max_c:  # 防止原表列数比新表多导致报错
                cell = worksheet.cell(row=1, column=col_idx)
                cell.fill = copy(style["fill"])
                cell.font = copy(style["font"])
                cell.border = copy(style["border"])
                cell.alignment = copy(style["alignment"])

        # 3. 数据行样式设置（只针对有数据的区域）
        thin_side = Side(style="thin")
        common_border = Border(
            left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
        )
        common_align = Alignment(horizontal="center", vertical="center")

        # 获取表头文字清单
        header_names = [cell.value for cell in worksheet[1]]

        # 使用 max_row 严格控制循环范围，解决客户说的“删除下面空白行”问题
        for row in worksheet.iter_rows(min_row=2, max_row=max_r, max_col=max_c):
            for cell in row:
                cell.border = common_border
                cell.alignment = common_align

                # 获取该列对应的表头名
                col_name = header_names[cell.column - 1]

                # 4. 修复单号和日期显示
                if col_name in ["运单号", "大包号", "单号", "结算单号"]:
                    cell.number_format = "@"
                elif col_name in ["业务时间", "日期"]:
                    # 你要求的格式：4月1号
                    cell.number_format = 'm"月"d"号"'

    def save_customer_bill(
        self, customer_name, customer_sheets, summary_dataframe, output_path, month
    ):
        output_path.mkdir(exist_ok=True)
        file_path = output_path / f"{customer_name}{month}月运费账单.xlsx"

        with pandas.ExcelWriter(file_path, engine="openpyxl") as writer:
            summary_dataframe.to_excel(writer, sheet_name="汇总", index=False)
            self._apply_excel_style(writer, "汇总")

            for sheet_name, dataframe in customer_sheets.items():
                dataframe.to_excel(writer, sheet_name=sheet_name, index=False)
                self._apply_excel_style(writer, sheet_name)
