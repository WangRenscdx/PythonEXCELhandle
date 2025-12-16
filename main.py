# ========== 修复Python 3.x tkinter兼容性 ==========
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import numpy as np
from scipy import stats
import warnings
import openpyxl

warnings.filterwarnings('ignore')

# 全局配置
CONFIG = {
    "SN_COL": "SN",
    "HOSTNAME_COL": "HostName",
    "CABINET_COL": "CabinetName",
    "RECORD_TEMP_COL": "Record_Temp",
    "FIBERNO_COL": "FiberNo",
    "CUSTOMERSN_COL": "CustomerSN",
    "FAILCODE_COL": "FailCode",
    "TESTLOG_COL": "TestLog",
    "TESTFAILLOG_COL": "TestFailLog",
    "PROCESSED_FAILCODE": "ProcessedFailCode",
    "STATUS_COL": "Status",
    "KEYWORDS": ["故障", "异常", "错误", "失效", "Timeout", "Error", "FAIL"],
}

# 强制设置Matplotlib后端
plt.switch_backend('TkAgg')


class PivotAnalysisApp:
    def __init__(self, root):
        self.root = root
        self.root.title("多维度数据透视分析工具")
        self.root.geometry("1920x1080")
        self.root.minsize(1200, 800)

        # ========== 修复1：简化样式配置，移除无效的TLabelframe配置 ==========
        self.style = ttk.Style(root)
        # 移除Custom.TLabelframe配置（未使用且导致错误）
        self.style.configure("Custom.TButton", font=("微软雅黑", 9))
        self.style.configure("Custom.TLabel", font=("微软雅黑", 9))
        self.style.configure("Custom.TCombobox", font=("微软雅黑", 9))

        # 数据存储
        self.raw_df = None
        self.processed_df = None

        # 顶部操作栏
        frame_top = ttk.Frame(root)
        frame_top.pack(fill=tk.X, padx=10, pady=8)

        ttk.Button(frame_top, text="导入原始测试数据", command=self.load_raw_data,
                   width=20, style="Custom.TButton").grid(row=0, column=0, padx=5)

        ttk.Label(frame_top, text="图表类型：", style="Custom.TLabel").grid(row=0, column=1, padx=5)
        self.chart_type = ttk.Combobox(frame_top,
                                       values=["堆叠柱状图", "横向条形图", "饼图", "分组柱状图"],
                                       width=12, style="Custom.TCombobox")
        self.chart_type.grid(row=0, column=2, padx=5)
        self.chart_type.set("堆叠柱状图")

        ttk.Button(frame_top, text="刷新分布图表", command=self.plot_pivot_dist,
                   width=12, style="Custom.TButton").grid(row=0, column=3, padx=5)

        # Tab分页容器
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        # Tab1：多维度FailCode分布
        frame_pivot = ttk.Frame(self.notebook)
        self.notebook.add(frame_pivot, text="多维度&ProcessedFailCode分布")

        # 增大画布尺寸+调整边距
        self.fig_pivot = plt.Figure(figsize=(20, 10), dpi=100)
        self.axes_pivot = [
            self.fig_pivot.add_subplot(2, 3, 1),
            self.fig_pivot.add_subplot(2, 3, 2),
            self.fig_pivot.add_subplot(2, 3, 3),
            self.fig_pivot.add_subplot(2, 3, 4),
            self.fig_pivot.add_subplot(2, 3, 5),
            self.fig_pivot.add_subplot(2, 3, 6)
        ]
        # 增大子图间距，优化标签显示
        self.fig_pivot.subplots_adjust(left=0.06, right=0.96, top=0.92, bottom=0.12,
                                       hspace=0.45, wspace=0.5)
        self.canvas_pivot = FigureCanvasTkAgg(self.fig_pivot, master=frame_pivot)
        self.canvas_widget_pivot = self.canvas_pivot.get_tk_widget()
        self.canvas_widget_pivot.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Tab2：测试值正态分布
        frame_normal = ttk.Frame(self.notebook)
        self.notebook.add(frame_normal, text="测试值正态分布分析（原始数据）")

        # 正态分布控制区
        frame_normal_ctrl = ttk.Frame(frame_normal)
        frame_normal_ctrl.pack(fill=tk.X, padx=10, pady=8)

        ttk.Label(frame_normal_ctrl, text="测试列：", style="Custom.TLabel").grid(row=0, column=0, padx=5)
        self.test_col = ttk.Combobox(frame_normal_ctrl, width=20, style="Custom.TCombobox")
        self.test_col.grid(row=0, column=1, padx=5)

        ttk.Label(frame_normal_ctrl, text="分组条件：", style="Custom.TLabel").grid(row=0, column=2, padx=5)
        self.group_col = ttk.Combobox(frame_normal_ctrl,
                                      values=["整体数据", CONFIG["PROCESSED_FAILCODE"], CONFIG["SN_COL"],
                                              CONFIG["HOSTNAME_COL"], CONFIG["CUSTOMERSN_COL"]],
                                      width=15, style="Custom.TCombobox")
        self.group_col.grid(row=0, column=3, padx=5)
        self.group_col.set("整体数据")

        ttk.Button(frame_normal_ctrl, text="计算正态分布", command=self.plot_normal_dist,
                   width=15, style="Custom.TButton").grid(row=0, column=4, padx=10)

        # 正态分布画布初始化
        self.fig_normal = plt.Figure(figsize=(19, 7), dpi=100)
        self.ax_normal = self.fig_normal.add_subplot(111)
        self.canvas_normal = FigureCanvasTkAgg(self.fig_normal, master=frame_normal)
        self.canvas_widget_normal = self.canvas_normal.get_tk_widget()
        self.canvas_widget_normal.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 初始化图表
        self._init_pivot_plots()
        self._init_normal_plot()

    def _init_pivot_plots(self):
        """初始化多维度分布图表"""
        titles = [
            "SN & ProcessedFailCode",
            "HostName & ProcessedFailCode",
            "CabinetName & ProcessedFailCode",
            "Record_Temp & ProcessedFailCode",
            "FiberNo & ProcessedFailCode",
            "CustomerSN & ProcessedFailCode"
        ]

        for i, ax in enumerate(self.axes_pivot):
            ax.clear()
            self._set_ax_thin_lines(ax)
            ax.text(0.5, 0.5, "未加载数据", ha="center", va="center", fontsize=11)
            ax.set_title(titles[i], fontsize=11, fontweight="bold", pad=15)
            ax.tick_params(axis='both', labelsize=9)
        self.canvas_pivot.draw()
        self.root.update_idletasks()

    def _init_normal_plot(self):
        """初始化正态分布图表"""
        self.ax_normal.clear()
        self._set_ax_thin_lines(self.ax_normal)
        self.ax_normal.text(0.5, 0.5, "请导入原始数据并选择测试列计算正态分布",
                            ha="center", va="center", fontsize=12)
        self.ax_normal.set_xticks([])
        self.ax_normal.set_yticks([])
        self.canvas_normal.draw()
        self.root.update_idletasks()

    def _set_ax_thin_lines(self, ax):
        """为图表添加细线分隔"""
        for spine in ax.spines.values():
            spine.set_linewidth(0.8)
            spine.set_color('#CCCCCC')
        ax.grid(True, axis='both', linestyle='-', linewidth=0.6, alpha=0.4, color='#EEEEEE')
        ax.set_axisbelow(True)

    def load_raw_data(self):
        """加载原始未清洗数据"""
        file_path = filedialog.askopenfilename(
            title="选择原始测试数据文件",
            filetypes=[("Excel文件", "*.xlsx;*.xls"), ("CSV文件", "*.csv"), ("所有文件", "*.*")]
        )
        if not file_path:
            messagebox.showinfo("提示", "未选择文件")
            return

        try:
            # 读取数据（兼容不同编码和格式）
            if file_path.endswith(".csv"):
                try:
                    self.raw_df = pd.read_csv(file_path, encoding="utf-8-sig", on_bad_lines='skip')
                except:
                    self.raw_df = pd.read_csv(file_path, encoding="gbk", on_bad_lines='skip')
            else:
                self.raw_df = pd.read_excel(file_path, engine="openpyxl")

            # 清理列名
            self.raw_df.columns = self.raw_df.columns.str.strip().str.replace(r"[^\w\s]", "", regex=True)

            # 处理FailCode
            self.processed_df = self.raw_df.copy()
            self._process_failcode()

            # 更新测试列下拉框
            numeric_cols = []
            for col in self.raw_df.columns:
                try:
                    pd.to_numeric(self.raw_df[col], errors="raise")
                    numeric_cols.append(col)
                except:
                    continue
            self.test_col["values"] = numeric_cols
            if numeric_cols:
                self.test_col.set(numeric_cols[0])

            # 绘制图表
            self.plot_pivot_dist()

            messagebox.showinfo("成功",
                                f"导入原始数据：\n行数：{len(self.raw_df)}\n列数：{len(self.raw_df.columns)}\n列名：{', '.join(self.raw_df.columns[:10])}...")

        except Exception as e:
            messagebox.showerror("数据导入失败",
                                 f"错误详情：\n{str(e)}\n\n可能原因：\n1. 文件格式错误\n2. 文件损坏\n3. 编码不兼容\n4. 缺少依赖包（openpyxl/pandas）")
            self.raw_df = None
            self.processed_df = None

    def _process_failcode(self):
        """处理FailCode生成ProcessedFailCode"""

        def process_failcode(row):
            # 优先级：TestLog → TestFailLog → FailCode
            for col in [CONFIG["TESTLOG_COL"], CONFIG["TESTFAILLOG_COL"], CONFIG["FAILCODE_COL"]]:
                if col in self.processed_df.columns:
                    val = str(row[col]).strip()
                    if val and val != "nan":
                        if ";" in val:
                            val = val.split(";")[0].strip()
                        if "(" in val:
                            val = val.split("(")[0].strip()
                        return val
            # 关键字识别
            for col in [CONFIG["TESTLOG_COL"], CONFIG["TESTFAILLOG_COL"], CONFIG["FAILCODE_COL"]]:
                if col in self.processed_df.columns:
                    val = str(row[col]).upper()
                    for kw in CONFIG["KEYWORDS"]:
                        if kw.upper() in val:
                            return kw
            return "-"

        self.processed_df[CONFIG["PROCESSED_FAILCODE"]] = self.processed_df.apply(process_failcode, axis=1)

    def plot_pivot_dist(self):
        """绘制多维度分布图表"""
        if self.processed_df is None:
            messagebox.showwarning("警告", "请先导入原始数据")
            return

        # 定义6组维度对
        dim_pairs = [
            (CONFIG["SN_COL"], "SN"),
            (CONFIG["HOSTNAME_COL"], "HostName"),
            (CONFIG["CABINET_COL"], "CabinetName"),
            (CONFIG["RECORD_TEMP_COL"], "Record_Temp"),
            (CONFIG["FIBERNO_COL"], "FiberNo"),
            (CONFIG["CUSTOMERSN_COL"], "CustomerSN")
        ]

        chart_type = self.chart_type.get()

        # 遍历每个维度
        for idx in range(len(dim_pairs)):
            dim_col, dim_name = dim_pairs[idx]
            ax = self.axes_pivot[idx]

            ax.clear()
            self._set_ax_thin_lines(ax)

            # 检查维度列是否存在
            if dim_col not in self.processed_df.columns:
                ax.text(0.5, 0.5, f"缺失{dim_name}列", ha="center", va="center", fontsize=10)
                ax.set_title(f"{dim_name} & ProcessedFailCode", fontsize=11, fontweight="bold", pad=15)
                continue

            # 数据预处理
            plot_data = self.processed_df[[dim_col, CONFIG["PROCESSED_FAILCODE"]]].dropna()
            plot_data[dim_col] = plot_data[dim_col].astype(str).str.strip()

            # Top8维度值
            top_dim_values = plot_data[dim_col].value_counts().head(8).index
            plot_data = plot_data[plot_data[dim_col].isin(top_dim_values)]
            plot_data = plot_data[plot_data[CONFIG["PROCESSED_FAILCODE"]] != "-"]

            if len(plot_data) == 0:
                ax.text(0.5, 0.5, "无有效FailCode数据", ha="center", va="center", fontsize=10)
                ax.set_title(f"{dim_name} & ProcessedFailCode", fontsize=11, fontweight="bold", pad=15)
                continue

            # 交叉表
            cross_tab = pd.crosstab(plot_data[dim_col], plot_data[CONFIG["PROCESSED_FAILCODE"]])

            # 优化标签截断逻辑
            cross_tab.index = [self._truncate_label(str(idx), max_len=12) for idx in cross_tab.index]
            cross_tab.columns = [self._truncate_label(str(col), max_len=10) for col in cross_tab.columns]

            # 绘图逻辑
            try:
                if chart_type == "堆叠柱状图":
                    cross_tab.plot(kind="bar", stacked=True, ax=ax, colormap="Set3", alpha=0.85,
                                   edgecolor='#FFFFFF', linewidth=0.8, legend=False)
                    self._add_value_labels(ax, stacked=True, fontsize=7)
                    ax.tick_params(axis='x', rotation=45, labelsize=9, labelrotation_mode='anchor', labelha='right')

                elif chart_type == "横向条形图":
                    cross_tab.plot(kind="barh", stacked=True, ax=ax, colormap="Set3", alpha=0.85,
                                   edgecolor='#FFFFFF', linewidth=0.8, legend=False)
                    self._add_value_labels(ax, stacked=True, horizontal=True, fontsize=7)
                    ax.tick_params(axis='y', rotation=0, labelsize=9)

                # 重构饼图绘制逻辑
                elif chart_type == "饼图":
                    # 计算总FailCode分布
                    failcode_counts = plot_data[CONFIG["PROCESSED_FAILCODE"]].value_counts()
                    if len(failcode_counts) > 0:
                        # 标签处理
                        labels = [self._truncate_label(str(l), max_len=12) for l in failcode_counts.index]
                        sizes = failcode_counts.values

                        # 绘制饼图
                        wedges, texts, autotexts = ax.pie(
                            sizes,
                            labels=labels,
                            autopct="%1.1f%%",
                            colors=plt.cm.Set3(np.linspace(0, 1, len(sizes))),
                            textprops={"fontsize": 8},
                            wedgeprops={"linewidth": 0.8, "edgecolor": "#FFFFFF"},
                            startangle=90,
                            pctdistance=0.85,
                            labeldistance=1.05
                        )

                        # 调整标签样式
                        for text in texts:
                            text.set_fontsize(8)
                            text.set_ha('center')
                        for autotext in autotexts:
                            autotext.set_fontsize(7)
                            autotext.set_color('black')
                            autotext.set_fontweight('bold')

                        # 设置标题
                        ax.set_title(f"{dim_name} - FailCode分布", fontsize=11, fontweight="bold", pad=15)
                    else:
                        ax.text(0.5, 0.5, "无数据", ha="center", va="center", fontsize=10)
                        ax.set_title(f"{dim_name} & ProcessedFailCode", fontsize=11, fontweight="bold", pad=15)
                    continue

                elif chart_type == "分组柱状图":
                    cross_tab.plot(kind="bar", stacked=False, ax=ax, colormap="Set3", alpha=0.85,
                                   edgecolor='#FFFFFF', linewidth=0.8, legend=False)
                    self._add_value_labels(ax, stacked=False, fontsize=7)
                    ax.tick_params(axis='x', rotation=45, labelsize=9, labelrotation_mode='anchor', labelha='right')

                # 统一设置标题和标签
                ax.set_title(f"{dim_name} & ProcessedFailCode", fontsize=11, fontweight="bold", pad=15)
                ax.set_xlabel(dim_name, fontsize=10, labelpad=12)
                ax.set_ylabel("数量", fontsize=10, labelpad=12)

                # 优化图例显示
                if idx == 5:
                    ax.legend(
                        fontsize=8,
                        loc="upper right",
                        bbox_to_anchor=(1.05, 1),
                        framealpha=0.9,
                        frameon=True,
                        edgecolor='#EEEEEE',
                        ncol=1
                    )

                # 调整坐标轴范围
                ax.margins(x=0.1, y=0.1)

            except Exception as e:
                ax.text(0.5, 0.5, f"绘图错误：{str(e)[:30]}...", ha="center", va="center", fontsize=9)
                ax.set_title(f"{dim_name} & ProcessedFailCode", fontsize=11, fontweight="bold", pad=15)

        # 强制刷新画布
        self.canvas_pivot.draw()
        self.root.update_idletasks()

    def _truncate_label(self, label, max_len=12):
        """截断长标签"""
        if pd.isna(label):
            return "未知"
        label_str = str(label).strip()
        if len(label_str) > max_len:
            return label_str[:max_len] + "..."
        return label_str

    def _add_value_labels(self, ax, stacked=True, horizontal=False, fontsize=7):
        """添加数值标签"""
        try:
            offset = 0.1 if not horizontal else 0.2

            for container in ax.containers:
                if stacked:
                    totals = np.cumsum([v.get_height() for v in container]) if not horizontal else np.cumsum(
                        [v.get_width() for v in container])
                    for i, v in enumerate(container):
                        value = int(v.get_height() if not horizontal else v.get_width())
                        if value == 0:
                            continue
                        if not horizontal:
                            y_pos = totals[i] - value / 2
                            x_pos = v.get_x() + v.get_width() / 2
                            if y_pos > ax.get_ylim()[1] * 0.95:
                                y_pos = ax.get_ylim()[1] * 0.95
                            ax.text(x_pos, y_pos, str(value), ha="center", va="center",
                                    fontsize=fontsize, color="black", fontweight="bold")
                        else:
                            x_pos = totals[i] - value / 2
                            y_pos = v.get_y() + v.get_height() / 2
                            if x_pos > ax.get_xlim()[1] * 0.95:
                                x_pos = ax.get_xlim()[1] * 0.95
                            ax.text(x_pos, y_pos, str(value), ha="center", va="center",
                                    fontsize=fontsize, color="black", fontweight="bold")
                else:
                    for v in container:
                        value = int(v.get_height() if not horizontal else v.get_width())
                        if value == 0:
                            continue
                        if not horizontal:
                            ax.text(v.get_x() + v.get_width() / 2, v.get_height() + offset, str(value),
                                    ha="center", va="bottom", fontsize=fontsize, color="black")
                        else:
                            ax.text(v.get_width() + offset, v.get_y() + v.get_height() / 2, str(value),
                                    ha="left", va="center", fontsize=fontsize, color="black")
        except:
            pass

    def plot_normal_dist(self):
        """绘制正态分布图表"""
        if self.raw_df is None:
            messagebox.showwarning("警告", "请先导入原始数据")
            return

        test_col = self.test_col.get()
        group_col = self.group_col.get()

        if not test_col or test_col not in self.raw_df.columns:
            messagebox.showwarning("警告", "请选择有效的测试列")
            return

        try:
            plot_data = self.raw_df[[test_col]].copy() if group_col == "整体数据" else self.raw_df[
                [test_col, group_col]].copy()
            plot_data[test_col] = pd.to_numeric(plot_data[test_col], errors="coerce")
            plot_data = plot_data.dropna(subset=[test_col])

            if len(plot_data) > 30:
                mean = plot_data[test_col].mean()
                std = plot_data[test_col].std()
                plot_data = plot_data[(plot_data[test_col] >= mean - 3 * std) & (plot_data[test_col] <= mean + 3 * std)]

            if len(plot_data) < 10:
                messagebox.showwarning("警告", "有效数据量不足（需≥10），无法计算正态分布")
                return

            # 清空并绘图
            self.ax_normal.clear()
            self._set_ax_thin_lines(self.ax_normal)

            if group_col == "整体数据":
                self._plot_single_normal(plot_data[test_col], test_col, self.ax_normal)
            else:
                group_values = plot_data[group_col].value_counts().head(4).index
                colors = plt.cm.Set2(np.linspace(0, 1, len(group_values)))

                for j, group_val in enumerate(group_values):
                    group_data = plot_data[plot_data[group_col] == group_val][test_col]
                    if len(group_data) < 10:
                        continue
                    self.ax_normal.hist(group_data, bins=15, alpha=0.5,
                                        label=f"{group_col}={self._truncate_label(str(group_val), max_len=15)}",
                                        color=colors[j], edgecolor="#FFFFFF", linewidth=0.8)
                    mean = group_data.mean()
                    std = group_data.std()
                    x = np.linspace(mean - 3 * std, mean + 3 * std, 100)
                    y = stats.norm.pdf(x, mean, std) * len(group_data) * (x[1] - x[0])
                    self.ax_normal.plot(x, y, color=colors[j], linewidth=1.5,
                                        label=f"{self._truncate_label(str(group_val), max_len=12)}(μ={mean:.2f}, σ={std:.2f})")

            # 样式
            self.ax_normal.set_title(f"{test_col} 正态分布分析（原始数据）",
                                     fontsize=13, fontweight="bold", pad=15)
            self.ax_normal.set_xlabel(test_col, fontsize=11, labelpad=12)
            self.ax_normal.set_ylabel("频数", fontsize=11, labelpad=12)
            self.ax_normal.legend(fontsize=9, framealpha=0.9, loc="upper right", bbox_to_anchor=(1.05, 1))
            self.ax_normal.margins(x=0.05, y=0.1)

            # 强制刷新
            self.canvas_normal.draw()
            self.root.update_idletasks()
        except Exception as e:
            messagebox.showerror("正态分布计算错误", f"错误详情：\n{str(e)}")

    def _plot_single_normal(self, data, col_name, ax):
        """绘制单组正态分布"""
        try:
            mean = data.mean()
            std = data.std()
            skewness = stats.skew(data)
            kurtosis = stats.kurtosis(data)
            shapiro_stat, shapiro_p = stats.shapiro(data[:1000])

            ax.hist(data, bins=25, alpha=0.7, color="#87CEEB", edgecolor="#FFFFFF", linewidth=0.8, label="数据分布")

            x = np.linspace(data.min(), data.max(), 1000)
            y = stats.norm.pdf(x, mean, std) * len(data) * (x[1] - x[0])
            ax.plot(x, y, color="red", linewidth=1.8, label=f"正态分布(μ={mean:.2f}, σ={std:.2f})")

            stats_text = f"""
            基础统计：
            • 样本数：{len(data):,}
            • 均值(μ)：{mean:.4f}
            • 标准差(σ)：{std:.4f}
            • 最小值：{data.min():.4f}
            • 最大值：{data.max():.4f}

            分布特征：
            • 偏度：{skewness:.4f} (0=正态)
            • 峰度：{kurtosis:.4f} (0=正态)

            正态性检验：
            • Shapiro-Wilk统计量：{shapiro_stat:.4f}
            • p值：{shapiro_p:.4f}
            • 结论：{"符合正态分布" if shapiro_p > 0.05 else "不符合正态分布"}
            """
            ax.text(0.03, 0.97, stats_text, transform=ax.transAxes, fontsize=9,
                    verticalalignment="top", bbox=dict(boxstyle="round,pad=0.5",
                                                       facecolor="white", alpha=0.9, edgecolor="#CCCCCC"))

            ax.legend(fontsize=10, framealpha=0.9)
            ax.margins(x=0.05, y=0.1)
        except Exception as e:
            ax.text(0.5, 0.5, f"统计计算错误：{str(e)[:30]}...", ha="center", va="center", fontsize=10)


# ===================== 主函数 =====================
if __name__ == "__main__":
    # 中文显示配置
    plt.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei", "Arial Unicode MS", "DejaVu Sans", "sans-serif"]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["figure.autolayout"] = False
    plt.rcParams["xtick.labelsize"] = 9
    plt.rcParams["ytick.labelsize"] = 9
    plt.rcParams["legend.fontsize"] = 9

    try:
        root = tk.Tk()
        app = PivotAnalysisApp(root)
        root.mainloop()
    except Exception as e:
        messagebox.showerror("程序启动失败", f"错误详情：\n{str(e)}")
        raise