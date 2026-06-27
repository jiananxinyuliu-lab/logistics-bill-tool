import tkinter
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import threading
from new_table import BillManager


class BillApp:
    def __init__(self, root):
        self.root = root
        self.root.title("账单自动化系统")
        self.root.geometry("700x800")

        # 字体配置
        self.font_main = ("微软雅黑", 10)
        self.font_btn = ("微软雅黑", 10, "bold")

        # 数据变量
        self.input_path = tkinter.StringVar()
        self.output_path = tkinter.StringVar()
        self.customer_vars = {}
        self.manager = None

        self._create_widgets()

    def _create_widgets(self):
        """创建美观的界面布局"""
        # --- 第一步：文件与路径 ---
        frame_path = tkinter.LabelFrame(
            self.root, text=" 1. 路径设置 ", font=self.font_btn, padx=10, pady=10
        )
        frame_path.pack(fill="x", padx=20, pady=10)

        # 选择总表
        tkinter.Button(
            frame_path, text=" 选择总表Excel ", command=self.select_file, width=12
        ).grid(row=0, column=0, pady=5)
        tkinter.Entry(
            frame_path, textvariable=self.input_path, width=60, state="readonly"
        ).grid(row=0, column=1, padx=10)

        # 选择输出文件夹
        tkinter.Button(
            frame_path, text=" 选择保存位置 ", command=self.select_dir, width=12
        ).grid(row=1, column=0, pady=5)
        tkinter.Entry(
            frame_path, textvariable=self.output_path, width=60, state="readonly"
        ).grid(row=1, column=1, padx=10)

        # --- 第二步：客户勾选 ---
        frame_cust = tkinter.LabelFrame(
            self.root,
            text=" 2. 黑吉辽加收配置 (勾选的客户将计算加收费) ",
            font=self.font_btn,
            padx=10,
            pady=10,
        )
        frame_cust.pack(fill="both", expand=True, padx=20, pady=10)

        # 全选/取消全选按钮
        tool_bar = tkinter.Frame(frame_cust)
        tool_bar.pack(fill="x", pady=2)
        tkinter.Button(
            tool_bar, text="全选", command=lambda: self.toggle_all(True)
        ).pack(side="left", padx=2)
        tkinter.Button(
            tool_bar, text="清空", command=lambda: self.toggle_all(False)
        ).pack(side="left", padx=2)

        # 滚动列表区域
        self.canvas = tkinter.Canvas(frame_cust, bg="white")
        self.scrollbar = ttk.Scrollbar(
            frame_cust, orient="vertical", command=self.canvas.yview
        )
        self.scroll_frame = ttk.Frame(self.canvas)

        self.scroll_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        # --- 第三步：运行与进度 ---
        frame_run = tkinter.Frame(self.root, pady=10)
        frame_run.pack(fill="x", padx=20)

        self.progress = ttk.Progressbar(
            frame_run, orient="horizontal", mode="determinate"
        )
        self.progress.pack(fill="x", pady=5)

        self.btn_run = tkinter.Button(
            frame_run,
            text="一键生成所有客户账单",
            command=self.start_thread,
            bg="#007bff",
            fg="white",
            font=("微软雅黑", 12, "bold"),
            height=2,
            state="disabled",
        )
        self.btn_run.pack(fill="x", pady=10)

        # 日志区
        self.log_box = tkinter.Text(
            self.root, height=10, bg="#222", fg="#00ff00", font=("Consolas", 9)
        )
        self.log_box.pack(fill="x", padx=20, pady=10)

    def log(self, msg):
        self.log_box.insert(tkinter.END, f"{msg}\n")
        self.log_box.see(tkinter.END)
        self.root.update()

    def select_file(self):
        path = filedialog.askopenfilename(
            title="请选择物流总明细表", filetypes=[("Excel文件", "*.xlsx *.xls")]
        )
        if path:
            self.input_path.set(path)
            self.log(f"正在分析总表，请稍候...")
            self.load_data(path)

    def load_data(self, path):
        """后台加载数据"""
        try:
            self.manager = BillManager(Path(path))
            customers = self.manager.get_customer_list()

            # 清理界面
            for w in self.scroll_frame.winfo_children():
                w.destroy()
            self.customer_vars = {}

            # 创建勾选框
            for name in customers:
                var = tkinter.BooleanVar(value=True)
                self.customer_vars[name] = var
                tkinter.Checkbutton(
                    self.scroll_frame, text=name, variable=var, bg="white"
                ).pack(anchor="w", padx=5)

            self.btn_run.config(state="normal")
            self.log(f"总表读取成功！找到 {len(customers)} 位客户。")
        except Exception as e:
            messagebox.showerror(
                "读取失败",
                f"无法读取Excel文件，请检查文件是否被其他程序打开。\n错误内容: {e}",
            )

    def select_dir(self):
        path = filedialog.askdirectory(title="请选择账单保存的文件夹")
        if path:
            self.output_path.set(path)

    def toggle_all(self, state):
        for var in self.customer_vars.values():
            var.set(state)

    def start_thread(self):
        """开启新线程运行，防止界面卡死"""
        if not self.output_path.get():
            messagebox.showwarning("提示", "请选择保存位置！")
            return
        # 禁用按钮防止重复点击
        self.btn_run.config(state="disabled", text="正在处理中...")
        threading.Thread(target=self.run_task, daemon=True).start()

    def run_task(self):
        """
        界面‘一键生成’按钮的点击逻辑
        """
        try:
            # 1. 获取界面上的输出路径并转为 Path 对象
            output_directory_str = self.output_path.get()
            if not output_directory_str:
                messagebox.showwarning("提示", "请先选择保存账单的文件夹！")
                return

            output_path_obj = Path(output_directory_str)
            output_path_obj.mkdir(exist_ok=True)

            # 2. 获取客户名单
            customer_name_list = self.manager.get_customer_list()
            total_count = len(customer_name_list)

            self.progress["maximum"] = total_count
            self.log("--- 任务开始执行 ---")

            # 3. 循环处理
            for index, customer_name in enumerate(customer_name_list, 1):
                # A. 获取该客户是否需要计算黑吉辽 (来自界面勾选)
                is_hjl_checked = self.customer_vars[customer_name].get()

                # B. 筛选客户数据 (调用你的 filter_data_for_customer
                personal_data_dict = self.manager.filter_data_for_customer(
                    customer_name
                )

                # C. 获取月份 (调用你的 get_month_from_data)
                freight_dataframe = personal_data_dict.get("运费")
                if freight_dataframe is not None:
                    month_value = self.manager.get_month_from_data(freight_dataframe)
                else:
                    month_value = "未知"

                # D. 计算汇总 (调用你的 calculate_summary)
                summary_dataframe = self.manager.calculate_summary(
                    personal_data_dict, month_value, is_hjl_checked
                )

                # E. 保存文件 (调用你的 save_customer_bill)
                self.manager.save_customer_bill(
                    customer_name,
                    personal_data_dict,
                    summary_dataframe,
                    output_path_obj,
                    month_value,
                )

                # 4. 更新界面
                self.progress["value"] = index
                status_text = " (计算加收)" if is_hjl_checked else " (不计加收)"
                self.log(
                    f"[{index}/{total_count}] 处理完成: {customer_name}{status_text}"
                )

            messagebox.showinfo("成功", f"已成功生成 {total_count} 份客户账单。")
            self.log("--- 所有任务已完成 ---")

        except Exception as e:
            # 捕获异常并弹出错误提示
            messagebox.showerror("运行错误", f"处理过程中出错: {str(e)}")
            self.log(f"错误详情: {e}")
        finally:
            # 恢复按钮状态
            self.btn_run.config(state="normal", text="一键生成所有客户账单")
            self.progress["value"] = 0


if __name__ == "__main__":
    root = tkinter.Tk()
    app = BillApp(root)
    root.mainloop()
