import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox, ttk
import threading
import queue
from datetime import datetime

# 导入我们全新的核心逻辑import queue
import traceback

from core_logic import process_reconciliation, get_sheet_names, find_file, BANK_FILE_KEYWORDS

class ReconciliationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("银行对账工具 v2.0 (新逻辑版)")
        self.root.geometry("800x650")

        # --- 数据变量 ---
        self.bank_folder = tk.StringVar()
        self.prepay_folder = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.bank_sheet_names = []
        self.selected_sheet = tk.StringVar()
        self.log_queue = queue.Queue()

        # --- UI 布局 ---
        main_frame = tk.Frame(root, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # --- 文件夹选择区 ---
        folder_frame = tk.LabelFrame(main_frame, text="1. 选择文件夹", padx=10, pady=10)
        folder_frame.pack(fill=tk.X, pady=5)

        self.create_folder_selector(folder_frame, "银行流水文件夹:", self.bank_folder)
        self.create_folder_selector(folder_frame, "预收款文件夹:", self.prepay_folder)
        self.create_folder_selector(folder_frame, "输出结果文件夹:", self.output_folder)

        # --- 工作表选择区 ---
        sheet_frame = tk.LabelFrame(main_frame, text="2. 选择银行流水工作表", padx=10, pady=10)
        sheet_frame.pack(fill=tk.X, pady=5)

        self.analyze_button = tk.Button(sheet_frame, text="分析文件", command=self.analyze_bank_file)
        self.analyze_button.pack(side=tk.LEFT, padx=(0, 10))

        self.sheet_dropdown = ttk.Combobox(sheet_frame, textvariable=self.selected_sheet, state="readonly")
        self.sheet_dropdown.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.sheet_dropdown.set("请先点击左侧按钮分析文件")

        # --- 操作与日志区 ---
        action_frame = tk.LabelFrame(main_frame, text="3. 执行与日志", padx=10, pady=10)
        action_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        self.start_button = tk.Button(action_frame, text="开始对账", command=self.start_reconciliation_thread, font=("Helvetica", 12, "bold"), bg="#4CAF50", fg="white")
        self.start_button.pack(side=tk.TOP, fill=tk.X, pady=5)

        self.log_text = scrolledtext.ScrolledText(action_frame, wrap=tk.WORD, height=15)
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=5)
        self.log_text.configure(state='disabled')

        self.save_log_button = tk.Button(action_frame, text="保存日志", command=self.save_log)
        self.save_log_button.pack(side=tk.BOTTOM, fill=tk.X, pady=5)

        # --- 启动日志队列处理器 ---
        self.root.after(100, self.process_log_queue)

    def create_folder_selector(self, parent, label_text, string_var):
        frame = tk.Frame(parent)
        frame.pack(fill=tk.X, pady=2)
        label = tk.Label(frame, text=label_text, width=15, anchor='w')
        label.pack(side=tk.LEFT)
        entry = tk.Entry(frame, textvariable=string_var, state='readonly')
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        button = tk.Button(frame, text="浏览...", command=lambda: self.select_folder(string_var, label_text))
        button.pack(side=tk.RIGHT)

    def select_folder(self, string_var, label_text):
        directory = filedialog.askdirectory()
        if directory:
            string_var.set(directory)
            self.log(f"已选择 '{label_text}': {directory}")

    def log(self, message):
        """线程安全地向UI记录日志"""
        self.log_queue.put(message)

    def process_log_queue(self):
        """从队列中获取日志并更新UI"""
        while not self.log_queue.empty():
            message = self.log_queue.get_nowait()
            self.log_text.configure(state='normal')
            self.log_text.insert(tk.END, f"{message}\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state='disabled')
        self.root.after(100, self.process_log_queue)

    def analyze_bank_file(self):
        """分析银行流水文件，获取工作表列表"""
        bank_folder = self.bank_folder.get()
        if not bank_folder:
            messagebox.showerror("错误", "请先选择银行流水文件夹！")
            return

        # 在后台线程中执行文件查找和分析
        thread = threading.Thread(target=self._analyze_worker, args=(bank_folder,))
        thread.daemon = True
        thread.start()

    def _analyze_worker(self, bank_folder):
        self.log("正在查找银行流水文件...")
        bank_file = find_file(bank_folder, BANK_FILE_KEYWORDS)
        if not bank_file:
            self.log("错误：在指定目录中未找到银行流水文件。")
            self.root.after(0, lambda: self.sheet_dropdown.set("未找到银行文件"))
            return
        
        self.bank_sheet_names = get_sheet_names(bank_file, self.log)
        
        # 安全地更新UI
        def update_ui():
            if self.bank_sheet_names:
                self.sheet_dropdown['values'] = self.bank_sheet_names
                self.selected_sheet.set(self.bank_sheet_names[0]) # 默认选中第一个
                self.log("工作表分析完成，请在下拉菜单中选择。")
            else:
                self.sheet_dropdown.set("无法分析工作表")
                self.log("错误：无法从此文件中分析出工作表。")
        
        self.root.after(0, update_ui)


    def start_reconciliation_thread(self):
        """启动对账核心逻辑的后台线程"""
        bank_dir = self.bank_folder.get()
        prepay_dir = self.prepay_folder.get()
        output_dir = self.output_folder.get()
        sheet_name = self.selected_sheet.get()

        if not all([bank_dir, prepay_dir, output_dir]):
            messagebox.showerror("输入错误", "请确保所有三个文件夹都已选择！")
            return
        
        if not sheet_name or sheet_name.startswith("请先"):
            messagebox.showerror("输入错误", "请先分析并选择一个有效的工作表！")
            return

        self.start_button.config(state=tk.DISABLED, text="正在处理...")
        
        thread = threading.Thread(
            target=self.run_reconciliation,
            args=(bank_dir, prepay_dir, output_dir, sheet_name)
        )
        thread.daemon = True
        thread.start()

    def run_reconciliation(self, bank_dir, prepay_dir, output_dir, sheet_name):
        """运行核心对账逻辑并处理UI更新"""
        try:
            process_reconciliation(bank_dir, prepay_dir, output_dir, sheet_name, self.log)
        except Exception as e:
            # 这里的捕获是为了防止线程崩溃，核心逻辑内部已有更详细的日志
            self.log(f"发生了一个未预料到的顶层错误: {e}")
            self.log(traceback.format_exc())
        finally:
            # 确保按钮状态在任务结束后恢复
            self.root.after(0, lambda: self.start_button.config(state=tk.NORMAL, text="开始对账"))

    def save_log(self):
        """保存日志到txt文件"""
        log_content = self.log_text.get("1.0", tk.END)
        if not log_content.strip():
            messagebox.showwarning("警告", "日志内容为空，无需保存。")
            return
        
        filename = f"对账日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        filepath = filedialog.asksaveasfilename(
            initialfile=filename,
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        
        if filepath:
            try:
                with open(filepath, 'w', encoding='utf-8') as f:
                    f.write(log_content)
                self.log(f"日志已成功保存至: {filepath}")
            except Exception as e:
                messagebox.showerror("保存失败", f"无法保存日志文件：\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = ReconciliationApp(root)
    root.mainloop()