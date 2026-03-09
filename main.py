import os
from datetime import date, datetime, timedelta
import tkinter as tk
from tkinter import filedialog, scrolledtext
from tkcalendar import DateEntry
from calendar import monthrange
import pandas as pd
import numpy as np
from core.reader import read_file_auto
from core.preprocess import preprocess_base1, preprocess_base2, preprocess_base3, preprocess_base4, preprocess_base5, build_unhandled_list

from core.filters import filter_today_kuanmo, filter_range_kuanmo, filter_big_amount, add_interest_columns
from core.enrich import add_reminder_column
from core.exporter import export_to_excel, export_by_city_and_county, export_excel_by_city, split_by_city_and_county, export_by_city_and_county2
from core.specialerrors import special_errors_torenew, highlight_match
from core.transfer_summary import transfer_summary
from core.waituo_range import waituo_range



uselessCOLUMNS_CONFIG_PATH = "config/uselesscolumns.yaml" #无用列名配置文件路径
uselessCOLUMNS_CONFIG_PATH2 = "config/uselesscolumns2.yaml" #无用列名配置文件路径2
privateCOLUMNS_CONFIG_PATH = "config/privatecolumns.yaml" #隐私列名配置文件路径

prevEXCEL_CONFIG_PATH = "config/prev_errors.xlsx" #前一日特殊原因失败清单路径

AREA_MAP_PATH = "config/area_map.xlsx" #机构对应表配置文件路径
MANAGER_MAP_PATH = "config/manager_map.xlsx" #理财经理对应表配置文件路径
TOTAL_POLICY_MAP_PATH = "config/total_policy_map.xlsx" #总表配置文件路径
COMPLETION_TEMPLATE_PATH = "config/completion.xlsx" #保单服务完成率表配置文件路径
OUTPUT_DIR = "output"
OUTPUT_SPERR = "config"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("应收状态清单处理工具")
        self.geometry("550x500")  #界面尺寸
        self.minsize(300, 250)
        self.configure(bg="#F8F8F8")

        # 定义按钮和背景颜色
        self.GREEN_BG = "#E8F5E9"
        self.BLUE_BG = "#E3F2FD"

        self.csv_path = tk.StringVar()
        self.var_today_kuanmo = tk.IntVar(value=1)
        self.var_range_kuanmo = tk.IntVar(value=1)
        self.var_big_amount = tk.IntVar(value=1)
        self.var_special_errors = tk.IntVar(value=1)
        self.var_transfersucess_rates = tk.IntVar(value=1)
        self.var_waituo_kuanmo = tk.IntVar(value=1)
        self.var_gongdan_completion = tk.IntVar(value=1)
        self.var_gongdan_list=tk.IntVar(value=1)
        self.var_waituo_failure = tk.IntVar(value=1)
        self.var_phonecall_list =tk.IntVar(value=1)



        # 统一管理所有勾选变量
        self.all_vars = [
            self.var_today_kuanmo,
            self.var_range_kuanmo,
            self.var_big_amount,
            self.var_special_errors,
            self.var_transfersucess_rates,
            self.var_waituo_kuanmo,
            self.var_gongdan_completion,
            self.var_gongdan_list,
            self.var_waituo_failure,
            self.var_phonecall_list
        ]

        
        today = date.today()
        first_day_of_month = today.replace(day=1)
        yesterday = today - timedelta(days=1)

        self.start_date_var = tk.StringVar(
        value=first_day_of_month.strftime("%Y-%m-%d")
        )
        self.end_date_var = tk.StringVar(
        value=yesterday.strftime("%Y-%m-%d")
        )
        
        self.create_csv_selector()
        self.create_table_selector()
        self.create_date_input()
        self.create_log_area()
        self.create_run_button()

        self.grid_rowconfigure(3, weight=1)
        self.grid_columnconfigure(0, weight=1)

    # 文件选择
    def create_csv_selector(self):
        tk.Label(self, text="请选择需要处理的原始数据文件：", bg="#F8F8F8", font=("Arial", 12, "bold")).grid(row=0, column=0, sticky="w", padx=10, pady=(10,2))
        frame = tk.Frame(self, bg="#F8F8F8")
        frame.grid(row=1, column=0, sticky="ew", padx=10)
        frame.grid_columnconfigure(0, weight=1)
        tk.Entry(frame, textvariable=self.csv_path, font=("Arial", 11), relief='solid', bd=1).grid(row=0, column=0, sticky="ew")
        tk.Button(frame, text="选择文件", command=self.browse_csv, bg="#4CAF50", fg="white",
                  font=("Arial", 11, "bold"), relief='flat', activebackground="#45a049").grid(row=0, column=1, padx=5)

    # 创建日历选择
    def open_calendar(self, target_var):
        """
        打开日历选择器，并把选中的日期写入 target_var
        """
        top = tk.Toplevel(self)
        top.title("选择日期")
        top.grab_set()  # 模态窗口，必须选完才能回到主界面

        cal = Calendar(
            top,
            selectmode="day",
            date_pattern="yyyy-mm-dd"
        )
        cal.pack(padx=10, pady=10)

    def confirm():
        target_var.set(cal.get_date())
        top.destroy()

        tk.Button(
            top,
            text="确定",
            command=confirm,
            width=10
        ).pack(pady=5)


    # 创建勾选
    def create_table_selector(self):
        
        tk.Label(
            self,
            text="请选择生成表格：",
            bg="#F8F8F8",
            font=("Arial", 12, "bold")
        ).grid(row=2, column=0, sticky="w", padx=10, pady=(5, 2))

        container = tk.Frame(self, bg="#F8F8F8")
        container.grid(row=3, column=0, sticky="w", padx=150)

        # ===== 浅绿色模块 =====
        green_frame = tk.Frame(container, bg="#E8F5E9")
        green_frame.pack(fill="x", pady=2)

        tk.Checkbutton(
            green_frame, text="今日宽末提醒单",
            variable=self.var_today_kuanmo,
            bg="#E8F5E9", font=("微软雅黑", 12)
        ).pack(anchor='w')

        tk.Checkbutton(
            green_frame, text="宽末应收未收清单",
            variable=self.var_range_kuanmo,
            bg="#E8F5E9", font=("微软雅黑", 12)
        ).pack(anchor='w')

        # ===== 浅蓝色模块 =====
        blue_frame = tk.Frame(container, bg="#E3F2FD")
        blue_frame.pack(fill="x", pady=2)

        tk.Checkbutton(
            blue_frame, text="今日大单交费提醒",
            variable=self.var_big_amount,
            bg="#E3F2FD", font=("微软雅黑", 12)
        ).pack(anchor='w')

        tk.Checkbutton(
            blue_frame, text="特殊原因交费失败清单",
            variable=self.var_special_errors,
            bg="#E3F2FD", font=("微软雅黑", 12)
        ).pack(anchor='w')

        tk.Checkbutton(
            blue_frame, text="每日及当月转账成功率报表",
            variable=self.var_transfersucess_rates,
            bg="#E3F2FD", font=("微软雅黑", 12)
        ).pack(anchor='w')

        # ===== 浅黄色模块 =====
        yellow_frame = tk.Frame(container, bg="#FFF9C4")
        yellow_frame.pack(fill="x", pady=2)

        tk.Checkbutton(
            yellow_frame, text="外拓渠道应收未收清单",
            variable=self.var_waituo_kuanmo,
            bg="#FFF9C4", font=("微软雅黑", 12)
        ).pack(anchor='w')

        # ===== 青色模块 =====
        cyan_frame = tk.Frame(container, bg="#D2F4F2")
        cyan_frame.pack(fill="x", pady=2)

        tk.Checkbutton(
            cyan_frame, text="工单处理清单",
            variable=self.var_gongdan_list,
            bg="#D2F4F2", font=("微软雅黑", 12)
        ).pack(anchor='w')

        tk.Checkbutton(
            cyan_frame, text="保单服务完成率",
            variable=self.var_gongdan_completion,
            bg="#D2F4F2", font=("微软雅黑", 12)
        ).pack(anchor='w')

        tk.Checkbutton(
            cyan_frame, text="电访结果为“保费已存入”清单",
            variable=self.var_phonecall_list,
            bg="#D2F4F2", font=("微软雅黑",12)
        ).pack(anchor='w')

        # ===== 数分模块 =====
        cyan_frame = tk.Frame(container, bg="#E4BCFD")
        cyan_frame.pack(fill="x", pady=2)
        
        tk.Checkbutton(
            cyan_frame, text="外拓渠道失效清单",
            variable=self.var_phonecall_list,
            bg="#E4BCFD", font=("微软雅黑",12)
        ).pack(anchor='w')        

        # ===== 操作按钮区域 =====
        btn_frame = tk.Frame(container, bg="#F8F8F8")
        btn_frame.pack(pady=6)

        tk.Button(btn_frame, text="全选", width=6,
                  command=self.select_all).grid(row=0, column=0, padx=5)

        tk.Button(btn_frame, text="全不选", width=6,
                  command=self.deselect_all).grid(row=0, column=1, padx=5)

        tk.Button(btn_frame, text="反选", width=6,
                  command=self.invert_select).grid(row=0, column=2, padx=5)

    # 创建区间日期输入
    def create_date_input(self):
        frame = tk.Frame(self, bg="#F8F8F8")
        frame.grid(row=2, column=0, sticky="e", padx=10)
        
        tk.Label(frame, text="交费对应日起期：", bg="#F8F8F8", font=("Arial", 12)).grid(row=0, column=0)
        start_cal = DateEntry(frame, textvariable=self.start_date_var, width=12, font=("Arial",12), 
                              background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        start_cal.grid(row=0, column=1, padx=5)
        
        tk.Label(frame, text="交费对应日止期：", bg="#F8F8F8", font=("Arial", 12)).grid(row=0, column=2)
        end_cal = DateEntry(frame, textvariable=self.end_date_var, width=12, font=("Arial",12),
                            background='darkblue', foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
        end_cal.grid(row=0, column=3, padx=5)



    # 创建日志区
    def create_log_area(self):
        tk.Label(self, text="输出日志：", bg="#F8F8F8", font=("Arial", 12, "bold")).grid(row=7, column=0, sticky="w", padx=10)
        self.log_text = scrolledtext.ScrolledText(self, font=("Arial", 11), state='disabled',
                                                  bg="#ffffff", relief='solid', bd=1, height = 5)
        self.log_text.grid(row=8, column=0, sticky="nsew", padx=10, pady=(0,5))

    # 开始生成按钮
    def create_run_button(self):
        tk.Button(self, text="开始生成", command=self.run_all, bg="#1552D1", fg="white",
                  font=("Arial", 12, "bold"), relief='flat', activebackground="#6ED1FF").grid(row=10, column=0, padx=10, pady=5, sticky="ew")

    def log(self, msg: str):
        self.log_text.config(state='normal')
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        self.update()

    def browse_csv(self):
        file_path = filedialog.askopenfilename(
            title = "选择原始数据文件",
            filetypes=[("数据文件", "*.csv *.xlsx *.xls"),
                       ("csv文件","*.csv"),
                       ("Excel文件","*.xlsx *.xls"),
                       ("所有文件","*.*")
                       ]
        )
        if file_path:
            self.csv_path.set(file_path)

    def run_all(self):
        today = date.today()
        today_str = today.strftime("%m.%d")
        csv_path = self.csv_path.get()
        if not csv_path or not os.path.isfile(csv_path):
            self.log("错误：请选择有效格式的文件！")
            return
        
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        self.log("开始处理原始文件...")

        try:
            df_original = read_file_auto(self.csv_path.get())
            self.log("原始文件读取完成")

            # 表格 1 宽末提醒单
            if self.var_today_kuanmo.get():
                self.log("========正在生成今日宽末提醒……========")
                df1 = df_original.copy()
                df1 = preprocess_base1(df1, uselessCOLUMNS_CONFIG_PATH, AREA_MAP_PATH)
                
                df1 = preprocess_base2(df1, privateCOLUMNS_CONFIG_PATH)
                df1 = filter_today_kuanmo(df1)

                output_path1 = os.path.join(OUTPUT_DIR, f"{today_str}宽末提醒单.xlsx")

                if df1.shape[0] < 1:
                    self.log("未筛出今日宽末的保单数据！请检查原文件或手动筛查。")
                else:
                    export_excel_by_city(df1, output_path1)
                    self.log(f"已保存：{output_path1}")

            #表格 2 宽末应收未收清单
            if self.var_range_kuanmo.get():
                try:
                    start_date = datetime.strptime(self.start_date_var.get(), "%Y-%m-%d").date()
                    end_date = datetime.strptime(self.end_date_var.get(), "%Y-%m-%d").date()
                except Exception as e:
                    self.log(f"日期格式错误，请输入 YYYY/MM/DD：{e}")
                    return
                self.log(f"========正在生成区间宽末应收未收清单，日期：{start_date}至{end_date}=========")

                #前置清洗
                df2 = df_original.copy()
                df2 = preprocess_base3(df2, uselessCOLUMNS_CONFIG_PATH2, AREA_MAP_PATH)

                # 筛选区间
                df2 = filter_range_kuanmo(df2, start_date, end_date)

                #新列赋值
                df2 = add_interest_columns(df2)

                #转换日期格式
                if '交费对应日' in df2.columns:
                    df2['交费对应日'] = (
                        pd.to_datetime(df2['交费对应日'],errors='coerce')
                        .dt.strftime('%Y/%m/%d')
                        .str.replace(r'/0','/',regex=True)
                    )

                if '宽限期截止日' in df2.columns:
                    df2['宽限期截止日'] = (
                        pd.to_datetime(df2['宽限期截止日'],errors='coerce')
                        .dt.strftime('%Y/%m/%d')
                        .str.replace(r'/0','/',regex=True)
                    )

                df2 = df2.drop(
                    columns=[
                        '收费状态',
                        '管理机构'
                    ],
                    errors= 'ignore'
                )

                # 新建输出文件夹
                output_dir2 = os.path.join(OUTPUT_DIR, f"{start_date.month}{'.'}{start_date.day}至{end_date.month}{'.'}{end_date.day}宽末应收未收清单")
                os.makedirs(output_dir2, exist_ok=True)

                #  export_by_city_and_county，美化表格
                export_by_city_and_county(df2, output_dir2, start_date, end_date, beautify=True)

                self.log(f"已生成拆分Excel文件夹：{output_dir2}")



            # 表格 3 新大单交费期提醒
            if self.var_big_amount.get():
                self.log("========正在生成今日大单交费提醒...========")
                
                df3 = df_original.copy()
                df3 = preprocess_base1(df3, uselessCOLUMNS_CONFIG_PATH, AREA_MAP_PATH)
                df3 = preprocess_base2(df3, privateCOLUMNS_CONFIG_PATH)   
                df3 = filter_big_amount(df3)
                
                #生成安全的日期字符串
                today_str_safe = today_str.replace("/",".")

                # 拆分输出
                month = date.today().month
                day = date.today().day
                output_path3 = os.path.join(OUTPUT_DIR, f"{today_str}大单进入交费期提醒.xlsx")
                export_excel_by_city(df3, output_path3)  
                self.log(f"已保存：{output_path3}")


            # 表格 4 特殊原因收费失败
            if self.var_special_errors.get():
                self.log("========正在生成特殊原因交费失败清单...========")

                df4 = df_original.copy()
                df4 = preprocess_base3(df4, uselessCOLUMNS_CONFIG_PATH2,AREA_MAP_PATH)
                df4 = special_errors_torenew(df4, prevEXCEL_CONFIG_PATH)
                df4 = df4.drop(
                    columns=['收费状态','管理机构'],
                    errors= 'ignore'
                )

                
                #转换日期格式
                if '交费对应日' in df4.columns:
                    df4['交费对应日'] = (
                        pd.to_datetime(df4['交费对应日'],errors='coerce')
                        .dt.strftime('%Y/%m/%d')
                        .str.replace(r'/0','/',regex=True)
                    )

                if '宽限期截止日' in df4.columns:
                    df4['宽限期截止日'] = (
                        pd.to_datetime(df4['宽限期截止日'],errors='coerce')
                        .dt.strftime('%Y/%m/%d')
                        .str.replace(r'/0','/',regex=True)
                    )

                # 保存到配置文件
                output_path4 = os.path.join(OUTPUT_SPERR, "prev_errors.xlsx")
                export_to_excel(df4, output_path4)
                highlight_match(output_path4,df4)

                
                # 新建输出文件夹
                output_dir4 = os.path.join(OUTPUT_DIR,f"截至{today_str}特殊原因交费失败")
                os.makedirs(output_dir4, exist_ok=True)

                split_by_city_and_county(output_path4,output_dir4,today_str)



            # 表格 5 每日一次转账成功率及当月转账成功率报表
            if self.var_transfersucess_rates.get():
                self.log("========每日一次转账成功率及当月转账成功率报表...========")
                df5 = df_original.copy()
                df_source = preprocess_base4(df5, AREA_MAP_PATH)

                # 获取昨日日期
                yesterday = date.today() - timedelta(days=1)

                # 获取当月区间（从 UI 输入框获取）
                try:
                    month_start = datetime.strptime(self.start_date_var.get(), "%Y-%m-%d").date()
                    month_end = datetime.strptime(self.end_date_var.get(), "%Y-%m-%d").date()
                except Exception as e:
                    self.log(f"日期格式错误，请输入 YYYY-MM-DD：{e}")
                    return

                # ---------- 当日报表 ----------
                df_day_report = transfer_summary(
                    df_source.copy(),
                    start_date=yesterday,
                    end_date=yesterday
                )

                # ---------- 当月报表 ----------
                df_month_report = transfer_summary(
                    df_source.copy(),
                    start_date=month_start,
                    end_date=month_end
                )

                # ---------- 输出 Excel ----------
                month = date.today().month
                day = date.today().day
                file_name = f"{today_str}当日及当月转账成功率.xlsx"
                output_path = os.path.join(
                    OUTPUT_DIR,
                    file_name
                )
                os.makedirs(OUTPUT_DIR, exist_ok=True)

                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    df_day_report.to_excel(writer, sheet_name='当日转账成功率', index=False)
                    df_month_report.to_excel(writer, sheet_name='当月转账成功率', index=False)

                self.log(f"已生成转账成功率报表：{output_path}")



            # 表格 6  外拓渠道应收未收清单
            if self.var_waituo_kuanmo.get():
                self.log("========外拓渠道应收未收清单...========")
                df6 = df_original.copy()
                df6 = waituo_range(df6, MANAGER_MAP_PATH)

                # ------------- 输出 Excel ------------
                file_name = f"{date.month}.{date.day}外拓渠道应收未收清单.xlsx"
                output_path = os.path.join(OUTPUT_DIR,file_name)
                os.makedirs(OUTPUT_DIR, exist_ok = True)

                # 定义两个日期列
                DATE_COLUMNS = ["交费对应日", "宽限期截止日"]
                for col_name in DATE_COLUMNS:
                    if col_name in df6.columns:
                        df6[col_name] = pd.to_datetime(df6[col_name], errors='coerce').dt.date


                # 用ExcelWriter写入并设置格式
                with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                    df6.to_excel(writer, sheet_name='Sheet1', index=False)
                    ws = writer.sheets['Sheet1']
                    
                    # 遍历两个日期列设置格式
                    for col_name in DATE_COLUMNS:
                        if col_name in df6.columns:
                            col_idx = df6.columns.get_loc(col_name) + 1  # 列号从1开始
                            for row in range(2, ws.max_row + 1):
                                ws.cell(row=row, column=col_idx).number_format = "yyyy/m/d"
                
                self.log(f"已生成外拓渠道应收未收清单：{output_path}")

            # ==============================
            # 表格 7 工单处理清单 & 完成率报表
            # ==============================
            if self.var_gongdan_completion.get() or self.var_gongdan_list.get():

                self.log("========正在处理工单业务模块...========")

                # ------------------------------
                # 读取外部数据
                # ------------------------------
                df_total = pd.read_excel(TOTAL_POLICY_MAP_PATH)
                df_area = pd.read_excel(AREA_MAP_PATH)

                # ------------------------------
                # 按第三行作为列名
                # ------------------------------
                real_columns = df_original.iloc[1]
                df_gongdan = df_original.iloc[2:].copy()
                df_gongdan.columns = real_columns

                df_gongdan.reset_index(drop=True, inplace=True)

                # 清洗列名
                df_gongdan.columns = (
                    df_gongdan.columns
                    .astype(str)
                    .str.replace("\n", "")
                    .str.strip()
                )

                # 构建最终待处理数据
                df_final = build_unhandled_list(
                    df_original=df_gongdan,
                    df_total=df_total,
                    df_area=df_area
                )
                
                print("====== df_final 基本信息 ======")
                print("行数:", df_final.shape[0])
                print("列数:", df_final.shape[1])
                print("列名:", df_final.columns.tolist())

                print("\n前5行：")
                print(df_final.head())


                                
                # ==============================
                # 生成工单处理清单
                # ==============================
                if self.var_gongdan_list.get():

                    self.log("正在生成工单处理清单...")
                    df = df_final.copy()
                    df_levels = (
                        df.groupby('保单号')['处理层级']
                        .unique()
                        .reset_index()
                    )
                    
                    df_target = df_levels[
                        df_levels['处理层级'].apply(
                            lambda x: ('市县' not in x) and ('网点' not in x)
                        )
                    ]

                    df_filtered = df[df['保单号'].isin(df_target['保单号'])]

                    df_filtered = (
                        df_filtered
                        .sort_values(by='缴费对应日')
                        .drop_duplicates(subset='保单号', keep='first')
                    )
                    
                    if "处理层级" in df_filtered:
                        df_filtered = df_filtered.drop(columns=["处理层级"])

                    #转换日期格式
                    if '缴费对应日' in df_filtered.columns:
                        df_filtered['缴费对应日'] = (
                            pd.to_datetime(df_filtered['缴费对应日'],errors='coerce')
                            .dt.strftime('%Y/%m/%d')
                            .str.replace(r'/0','/',regex=True)
                        )
                        
                    output_path_list = os.path.join(
                        OUTPUT_DIR,
                        f"{today_str}工单处理清单.xlsx")
                    os.makedirs(OUTPUT_DIR, exist_ok = True)

                    df_filtered.to_excel(output_path_list, index=False)

                    # 新建输出文件夹
                    output_dir = os.path.join(OUTPUT_DIR,f"{today_str}工单处理清单")
                    os.makedirs(output_dir, exist_ok=True)

                    export_by_city_and_county2(df_filtered,output_dir,today_str)
                
                # ==============================
                # 生成保单服务完成率报表
                # ==============================
                if self.var_gongdan_completion.get():

                    self.log("正在生成保单服务完成率报表...")

                    df = df_final.copy()

                    df['保单号'] = df['保单号'].astype(str).str.strip()
                    df['处理层级'] = df['处理层级'].astype(str).str.strip()
                    df['县市'] = df['县市'].astype(str).str.strip()

                    df_levels = (
                        df.groupby('保单号')['处理层级']
                        .unique()
                        .reset_index()
                    )

                    df_target = df_levels[
                        df_levels['处理层级'].apply(
                            lambda x: ('市县' not in x) and ('网点' not in x)
                        )
                    ]

                    df_filtered = df[df['保单号'].isin(df_target['保单号'])]

                    df_filtered = (
                        df_filtered
                        .sort_values(by='缴费对应日')
                        .drop_duplicates(subset='保单号', keep='first')
                    )

                    self.log(f"去重后保单数：{df_filtered.shape[0]}")


                    df_count = (
                        df_filtered
                        .groupby('县市')['保单号']
                        .count()
                        .reset_index(name='待处理')
                    )

                    template_df = pd.read_excel(COMPLETION_TEMPLATE_PATH)

                    template_df['机构名称'] = template_df['机构名称'].astype(str).str.strip()

                    count_dict = dict(zip(df_count['县市'], df_count['待处理']))

                    template_df['待处理'] = (
                        template_df['机构名称']
                        .map(count_dict)
                        .fillna(0)
                        .astype(int)
                    )

                    output_path_report = os.path.join(
                        OUTPUT_DIR,
                        f"{today_str}保单服务完成率.xlsx"
                    )

                    template_df.to_excel(output_path_report, index=False)

                    with pd.ExcelWriter(output_path_report, engine="openpyxl") as writer:
                        # 写标题行
                        title_df = pd.DataFrame([["保单服务处理完成率报表"]])
                        title_df.to_excel(writer, index=False, header=False)

                        # 从第二行开始写数据
                        template_df.to_excel(writer, index=False, startrow=1)

                    self.log("保单服务完成率报表生成完成")


            # ==============================
            # 表格 电访结果为“保费已存入”清单
            # ==============================
            if self.var_phonecall_list.get():
                self.log("========电访结果为“保费已存入”清单...========")
                df = df_original.copy()
                
                

                output_path = os.path.join(
                    OUTPUT_DIR,
                    f"{today_str}电访结果为“保费已存入”清单.xlsx")
                os.makedirs(OUTPUT_DIR, exist_ok = True)

                df.to_excel(output_path, index=False)


            # ==============================
            # 表格 外拓渠道失效清单
            # ==============================
            if self.var_waituo_failure.get():
                self.log("========外拓渠道失效清单...========")
                df = df_original.copy()

                
                output_path = os.path.join(
                    OUTPUT_DIR,
                    f"{today_str}外拓渠道失效清单.xlsx")
                os.makedirs(OUTPUT_DIR, exist_ok = True)
                df.to_excel(output_path, index=False)



            self.log("所有选中的表格处理已完成！")

        except Exception as e:
            self.log(f"运行出错：{str(e)}")



    def select_all(self):
        for var in self.all_vars:
            var.set(1)

    def deselect_all(self):
        for var in self.all_vars:
            var.set(0)

    def invert_select(self):
        for var in self.all_vars:
            var.set(0 if var.get() == 1 else 1)
            

if __name__ == "__main__":
    app = App()
    app.mainloop()
