import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="lark_oapi")

import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import json
import os
import time
import sys
from datetime import datetime, timedelta

try:
    import windnd
except ImportError:
    windnd = None


# ==========================================
# 关键修复：处理 PyInstaller 单文件路径
# ==========================================
def get_resource_path(relative_path):
    """获取资源的绝对路径，兼容开发环境和打包后的环境"""
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


# 获取 .exe 所在的真实目录（用于存放配置文件和结果）
if getattr(sys, "frozen", False):
    EXE_DIR = os.path.dirname(sys.executable)
else:
    EXE_DIR = os.path.dirname(os.path.abspath(__file__))

# ==========================================
# 核心安全配置
# ==========================================
INTERNAL_APP_ID = "cli_a9ee1aefd1f99cee"
INTERNAL_APP_SECRET = "Dk7aHrlsXTPkxTPZtc0eofARa0t5OrYr"

INTERNAL_GROUPS = {
    "售后服务群": "oc_20de65b88026d417c0a44a907a4a78b8",
    "发货通知群": "oc_xxx",
    "技术交流群": "oc_yyy",
}

INTERNAL_CONTAINER_TYPE = "chat"
INTERNAL_PAGE_SIZE = 50
# ==========================================


class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("飞书匹配助手 v6.0")
        self.geometry("900x750")

        ctk.set_appearance_mode("light")
        self.configure(fg_color="#FFFFFF")

        self.file_path = ""
        self.stop_event = threading.Event()
        self.setup_ui()
        self.load_user_settings()

        if windnd:
            windnd.hook_dropfiles(self, self.on_file_drop)

    def setup_ui(self):
        from tkcalendar import DateEntry
        self.sidebar = ctk.CTkFrame(
            self,
            width=280,
            corner_radius=0,
            fg_color="#FBFBFB",
            border_width=1,
            border_color="#EEEEEE",
        )
        self.sidebar.pack(side="left", fill="y")

        ctk.CTkLabel(
            self.sidebar,
            text="📋 任务配置",
            font=("微软雅黑", 16, "bold"),
            text_color="#333",
        ).pack(pady=10)

        self.create_lbl("1. 选择目标群组")
        self.group_menu = ctk.CTkOptionMenu(
            self.sidebar,
            values=list(INTERNAL_GROUPS.keys()),
            fg_color="#FFF",
            text_color="#333",
            button_color="#E0E0E0",
            height=28,
        )
        self.group_menu.pack(fill="x", padx=20, pady=2)

        self.create_lbl("2. 查找列 (Excel表头名)")
        self.search_col_entry = ctk.CTkEntry(
            self.sidebar, placeholder_text="例如: 客户名", fg_color="#FFF", height=28
        )
        self.search_col_entry.pack(fill="x", padx=20, pady=2)

        self.create_lbl("3. 比对列 (Excel表头名)")
        self.match_cols_entry = ctk.CTkEntry(
            self.sidebar, placeholder_text="例如: 手机号", fg_color="#FFF", height=28
        )
        self.match_cols_entry.pack(fill="x", padx=20, pady=2)

        self.create_lbl("4. 过滤词")
        self.filter_kw_entry = ctk.CTkEntry(
            self.sidebar, placeholder_text="例如: 成功", fg_color="#FFF", height=28
        )
        self.filter_kw_entry.pack(fill="x", padx=20, pady=2)

        checkbox_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        checkbox_frame.pack(fill="x", padx=20, pady=5)

        self.regex_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            checkbox_frame,
            text="正则匹配",
            variable=self.regex_var,
            font=("微软雅黑", 11),
            width=80,
        ).pack(side="left")

        self.header_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            checkbox_frame,
            text="跳过首行",
            variable=self.header_var,
            font=("微软雅黑", 11),
            width=80,
        ).pack(side="left")

        self.threshold_label = self.create_lbl("5. 匹配精准度 (阈值): 85")
        self.threshold_slider = ctk.CTkSlider(
            self.sidebar, from_=0, to=100, command=self.update_threshold_label, height=16
        )
        self.threshold_slider.pack(fill="x", padx=20, pady=2)
        self.threshold_slider.set(85)

        self.create_lbl("6. 时间范围")
        t_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        t_frame.pack(fill="x", padx=15, pady=2)
        self.start_date = DateEntry(
            t_frame,
            width=11,
            background="white",
            borderwidth=1,
            date_pattern="yyyy-mm-dd",
        )
        self.start_date.pack(side="left", padx=2)
        self.end_date = DateEntry(
            t_frame,
            width=11,
            background="white",
            borderwidth=1,
            date_pattern="yyyy-mm-dd",
        )
        self.end_date.pack(side="right", padx=2)

        btn_container = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        btn_container.pack(fill="x", padx=25, pady=10)
        self.add_q_btn(btn_container, "今日", 0).pack(side="left", padx=2)
        self.add_q_btn(btn_container, "15天", 15).pack(side="left", padx=2)
        self.add_q_btn(btn_container, "30天", 30).pack(side="left", padx=2)

        self.main_panel = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=0)
        self.main_panel.pack(side="right", fill="both", expand=True)

        self.file_zone = ctk.CTkButton(
            self.main_panel,
            text="📁 点击选择文件 或 拖入表格",
            height=80,
            fg_color="#F9F9F9",
            text_color="#333",
            border_width=1,
            border_color="#DDD",
            command=self.select_file,
        )
        self.file_zone.pack(fill="x", padx=20, pady=20)

        self.progress = ctk.CTkProgressBar(self.main_panel, height=8)
        self.progress.pack(fill="x", padx=20, pady=0)
        self.progress.set(0)

        self.log_display = ctk.CTkTextbox(
            self.main_panel, font=("Consolas", 10), border_width=1
        )
        self.log_display.pack(fill="both", expand=True, padx=20, pady=15)

        action_frame = ctk.CTkFrame(self.main_panel, fg_color="transparent")
        action_frame.pack(fill="x", padx=20, pady=15)

        self.execute_btn = ctk.CTkButton(
            action_frame,
            text="🚀 启动同步比对任务",
            height=42,
            font=("微软雅黑", 15, "bold"),
            command=self.start_task,
        )
        self.execute_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))

        self.stop_btn = ctk.CTkButton(
            action_frame,
            text="🛑 停止",
            height=42,
            width=80,
            fg_color="#E74C3C",
            hover_color="#C0392B",
            font=("微软雅黑", 13, "bold"),
            command=self.stop_task,
            state="disabled",
        )
        self.stop_btn.pack(side="right")

    def create_lbl(self, text):
        l = ctk.CTkLabel(
            self.sidebar, text=text, font=("微软雅黑", 12, "bold"), text_color="#333"
        )
        l.pack(anchor="w", padx=20, pady=(8, 0))
        return l

    def add_q_btn(self, parent, text, days):
        return ctk.CTkButton(
            parent,
            text=text,
            width=65,
            height=28,
            fg_color="#F0F0F0",
            text_color="#333",
            command=lambda: self.set_dates(days),
        )

    def update_threshold_label(self, value):
        self.threshold_label.configure(text=f"5. 匹配精准度 (阈值): {int(value)}")

    def set_dates(self, days):
        self.start_date.set_date(datetime.now() - timedelta(days=days))
        self.end_date.set_date(datetime.now())

    def log(self, msg):
        self.log_display.insert(
            "end", f"[{datetime.now().strftime('%H:%M:%S')}] {msg}\n"
        )
        self.log_display.see("end")
        self.update_idletasks()

    def select_file(self):
        path = filedialog.askopenfilename(parent=self)
        if path:
            self.file_path = path
            self.file_zone.configure(text=f"✅ 已加载: {os.path.basename(path)}")

    def on_file_drop(self, files):
        if files:
            path = files[0].decode("gbk")
            self.file_path = path
            self.file_zone.configure(text=f"✅ 已拖入: {os.path.basename(path)}")

    def load_user_settings(self):
        settings_path = os.path.join(EXE_DIR, "user_settings.json")
        try:
            if os.path.exists(settings_path):
                with open(settings_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                    self.search_col_entry.insert(0, cfg.get("search_col", ""))
                    self.match_cols_entry.insert(0, cfg.get("match_cols", ""))
                    self.filter_kw_entry.insert(0, cfg.get("filter_kws", ""))
                    self.threshold_slider.set(cfg.get("threshold", 85))
                    self.update_threshold_label(self.threshold_slider.get())
        except:
            pass

    def save_user_settings(self):
        settings_path = os.path.join(EXE_DIR, "user_settings.json")
        cfg = {
            "search_col": self.search_col_entry.get(),
            "match_cols": self.match_cols_entry.get(),
            "filter_kws": self.filter_kw_entry.get(),
            "threshold": int(self.threshold_slider.get()),
        }
        with open(settings_path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=4)

    def start_task(self):
        if not self.file_path:
            messagebox.showwarning("提示", "请选择表格文件")
            return
        self.save_user_settings()
        self.stop_event.clear()
        self.execute_btn.configure(state="disabled", text="任务运行中...")
        self.stop_btn.configure(state="normal")
        threading.Thread(target=self.run, daemon=True).start()

    def stop_task(self):
        self.stop_event.set()
        self.log(">>> 正在请求停止任务...")
        self.stop_btn.configure(state="disabled")

    def run(self):
        from feishu_api import FeishuAPI
        from processor import DataProcessor
        try:
            self.log(">>> 连接飞书并同步记录...")
            api = FeishuAPI(INTERNAL_APP_ID, INTERNAL_APP_SECRET)
            chat_id = INTERNAL_GROUPS[self.group_menu.get()]

            start_ts = int(time.mktime(self.start_date.get_date().timetuple()))
            end_ts = int(
                time.mktime(
                    datetime.combine(
                        self.end_date.get_date(), datetime.max.time()
                    ).timetuple()
                )
            )
            kw_str = self.filter_kw_entry.get().strip()
            kws = (
                [k.strip() for k in kw_str.split(",") if k.strip()] if kw_str else None
            )

            messages = api.get_all_messages(
                chat_id,
                INTERNAL_CONTAINER_TYPE,
                INTERNAL_PAGE_SIZE,
                start_ts,
                end_ts,
                self.log,
                kws,
                self.regex_var.get(),
            )

            if not messages:
                self.log(">>> 结束：未找到相关记录。")
                return

            self.log(">>> 正在执行业务比对...")
            df = DataProcessor.read_file(
                self.file_path, skip_header=self.header_var.get()
            )
            s_cols = [
                c.strip() for c in self.search_col_entry.get().split(",") if c.strip()
            ]
            m_cols = [
                c.strip() for c in self.match_cols_entry.get().split(",") if c.strip()
            ]
            threshold = int(self.threshold_slider.get())

            cols, res, stats = DataProcessor.match_all_data(
                df, s_cols, m_cols, messages, threshold, self.progress.set, self.stop_event
            )

            if self.stop_event.is_set():
                self.log(">>> 任务已由用户手动停止。")
                return

            out_name = f"飞书精简结果_{datetime.now().strftime('%m%d_%H%M%S')}.xlsx"
            out_path = os.path.join(EXE_DIR, out_name)
            DataProcessor.save_styled_excel(
                len(s_cols), len(m_cols), cols, res, out_path, threshold
            )

            self.log(f">>> 成功！生成文件: {out_name}")
            os.startfile(EXE_DIR)
            messagebox.showinfo("完成", f"同步比对完成！")

        except Exception as e:
            self.log(f"❌ 错误: {str(e)}")
            messagebox.showerror("错误", str(e))
        finally:
            self.execute_btn.configure(state="normal", text="🚀 启动同步比对任务")
            self.stop_btn.configure(state="disabled")


if __name__ == "__main__":
    app = App()
    app.mainloop()
