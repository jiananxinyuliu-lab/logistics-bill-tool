"""
账单管理
"""

from ast import List
from pathlib import Path
import pandas
from typing import Dict, List
import math
import openpyxl
from openpyxl.styles import Alignment, Border, Side, Font
from openpyxl.utils import get_column_letter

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
        self.load_all_sheets()

    def load_all_sheets(self):
        """
        读取Excel文件中的所有表格并清洗列名
        """
        raw_dict = pandas.read_excel(io=self.file_path, sheet_name=None)

        for name, dataframe in raw_dict.items():
            dataframe.columns = [str(col).strip() for col in dataframe.columns]
            target_id_cols = ["运单号", "大包号", "单号"]
            for col in target_id_cols:
                if col in dataframe.columns:
                    dataframe[col] = (
                        dataframe[col].astype(str).str.replace(r"\.0$", "", regex=True)
                    )

            self.all_data[name] = dataframe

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
                customer_sheets[sheet_name] = filter_dataframe.copy()
            else:
                customer_sheets[sheet_name] = dataframe.copy()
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
        alien_fee = alien_fee_data["金额"].sum()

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
        美化函数：处理单号格式、日期格式、对齐、边框和列宽
        """
        workbook = writer.book
        worksheet = workbook[sheet_name]

        thin_side = Side(style="thin")
        border = Border(
            left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
        )
        alignment = Alignment(horizontal="center", vertical="center")

        for row in worksheet.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = alignment

        header = [cell.value for cell in worksheet[1]]

        for col_idx, col_name in enumerate(header, 1):
            letter = get_column_letter(col_idx)

            if col_name in ["运单号", "大包号", "单号"]:
                for cell in worksheet[letter]:
                    if cell.row > 1:
                        cell.number_format = "@"
                worksheet.column_dimensions[letter].width = 25

            elif col_name in ["业务时间", "日期"]:
                for cell in worksheet[letter]:
                    if cell.row > 1:
                        cell.number_format = 'm"月"d"号"'
                worksheet.column_dimensions[letter].width = 22

            elif col_name == "类目":
                worksheet.column_dimensions[letter].width = 25

    def save_customer_bill(
        self, customer_name, customer_sheets, summary_dataframe, output_path, month
    ):
        output_path.mkdir(exist_ok=True)
        file_path = output_path / f"{customer_name}+{month}月运费账单.xlsx"

        with pandas.ExcelWriter(file_path, engine="openpyxl") as writer:
            summary_dataframe.to_excel(writer, sheet_name="汇总", index=False)
            self._apply_excel_style(writer, "汇总")

            for sheet_name, dataframe in customer_sheets.items():
                dataframe.to_excel(writer, sheet_name=sheet_name, index=False)
                self._apply_excel_style(writer, sheet_name)
