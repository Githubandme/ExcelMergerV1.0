import os
import pandas as pd
from tkinter import filedialog
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from ttkbootstrap.toast import ToastNotification
from ttkbootstrap.dialogs import Messagebox
import threading
from PIL import Image, ImageTk


class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel表格合并工具")
        self.root.geometry("900x900")
        
        # 尝试设置窗口图标
        self.set_window_icon()
        
        self.selected_files = []
        self.output_path = ""
        
        self.setup_ui()

    def set_window_icon(self):
        try:
            # 尝试加载logo.png作为窗口图标
            if os.path.exists("logo.png"):
                # 对于ttkbootstrap，我们需要通过tk来设置图标
                self.root.iconphoto(False, ImageTk.PhotoImage(file="logo.png"))
        except Exception as e:
            # 如果设置图标失败，不进行处理，程序继续运行
            pass
        
    def setup_ui(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=BOTH, expand=YES)
        
        # 标题
        title_label = ttk.Label(
            main_frame, 
            text="Excel表格合并工具", 
            font=("Arial", 16, "bold"),
            anchor=CENTER
        )
        title_label.pack(pady=10)
        
        # 文件选择区域
        file_frame = ttk.LabelFrame(main_frame, text="选择文件", padding=10)
        file_frame.pack(fill=X, pady=10)
        
        # 添加文件按钮
        add_files_btn = ttk.Button(
            file_frame,
            text="添加Excel文件",
            bootstyle=PRIMARY,
            command=self.add_files
        )
        add_files_btn.pack(side=LEFT, padx=5)
        
        # 清空列表按钮
        clear_files_btn = ttk.Button(
            file_frame,
            text="清空列表",
            bootstyle=SECONDARY,
            command=self.clear_files
        )
        clear_files_btn.pack(side=LEFT, padx=5)
        
        # 文件列表
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill=BOTH, expand=YES, pady=10)
        
        # 创建Treeview来显示文件列表
        columns = ("文件名", "路径")
        self.file_tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=10)
        self.file_tree.heading("文件名", text="文件名")
        self.file_tree.heading("路径", text="路径")
        self.file_tree.column("文件名", width=150)
        self.file_tree.column("路径", width=400)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient=VERTICAL, command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=scrollbar.set)
        
        self.file_tree.pack(side=LEFT, fill=BOTH, expand=YES)
        scrollbar.pack(side=RIGHT, fill=Y)
        
        # 输出设置区域
        output_frame = ttk.LabelFrame(main_frame, text="输出设置", padding=10)
        output_frame.pack(fill=X, pady=10)
        
        # 输出路径选择
        output_btn = ttk.Button(
            output_frame,
            text="选择输出位置",
            bootstyle=INFO,
            command=self.select_output
        )
        output_btn.pack(side=LEFT, padx=5)
        
        self.output_label = ttk.Label(output_frame, text="未选择输出位置")
        self.output_label.pack(side=LEFT, padx=5)
        
        # 合并按钮
        merge_btn = ttk.Button(
            main_frame,
            text="合并Excel文件",
            bootstyle=SUCCESS,
            command=self.merge_files_threaded
        )
        merge_btn.pack(pady=20)
        
        # 进度条
        self.progress = ttk.Progressbar(main_frame, mode="indeterminate")
        self.progress.pack(fill=X, padx=20, pady=10)
        
        # 状态栏
        self.status_label = ttk.Label(main_frame, text="就绪")
        self.status_label.pack(side=BOTTOM, fill=X, pady=5)
        
    def add_files(self):
        file_types = [
            ("Excel文件", "*.xlsx;*.xls"),
            ("Excel工作簿", "*.xlsx"),
            ("Excel 97-2003工作簿", "*.xls"),
            ("所有文件", "*.*")
        ]
        
        files = filedialog.askopenfilenames(
            title="选择Excel文件",
            filetypes=file_types
        )
        
        if files:
            for file in files:
                if file not in self.selected_files:
                    self.selected_files.append(file)
                    filename = os.path.basename(file)
                    self.file_tree.insert("", END, values=(filename, file))
            self.update_status(f"已添加 {len(files)} 个文件")
    
    def clear_files(self):
        self.selected_files.clear()
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self.update_status("文件列表已清空")
    
    def select_output(self):
        file_types = [
            ("Excel工作簿", "*.xlsx"),
        ]
        
        filename = filedialog.asksaveasfilename(
            title="保存合并后的文件",
            defaultextension=".xlsx",
            filetypes=file_types
        )
        
        if filename:
            self.output_path = filename
            self.output_label.config(text=os.path.basename(filename))
            self.update_status("已设置输出文件位置")
    
    def merge_files_threaded(self):
        if not self.selected_files:
            Messagebox.show_warning("请先添加要合并的Excel文件", "警告")
            return
            
        if not self.output_path:
            Messagebox.show_warning("请先选择输出文件位置", "警告")
            return
            
        # 在单独的线程中运行合并操作，避免界面冻结
        thread = threading.Thread(target=self.merge_files)
        thread.daemon = True
        thread.start()
    
    def merge_files(self):
        self.progress.start()
        self.update_status("正在合并文件...")
        
        try:
            merged_data = []
            
            for file_path in self.selected_files:
                # 根据文件扩展名选择读取方式
                if file_path.endswith('.xlsx'):
                    # 读取Excel文件的所有工作表
                    excel_file = pd.ExcelFile(file_path)
                    for sheet_name in excel_file.sheet_names:
                        df = pd.read_excel(file_path, sheet_name=sheet_name)
                        # 添加来源信息列
                        df['来源文件'] = os.path.basename(file_path)
                        df['工作表'] = sheet_name
                        merged_data.append(df)
                elif file_path.endswith('.xls'):
                    # 对于.xls文件使用xlrd引擎
                    excel_file = pd.ExcelFile(file_path, engine='xlrd')
                    for sheet_name in excel_file.sheet_names:
                        df = pd.read_excel(file_path, sheet_name=sheet_name, engine='xlrd')
                        # 添加来源信息列
                        df['来源文件'] = os.path.basename(file_path)
                        df['工作表'] = sheet_name
                        merged_data.append(df)
            
            # 合并所有数据
            if merged_data:
                final_df = pd.concat(merged_data, ignore_index=True)
                
                # 保存到Excel文件
                with pd.ExcelWriter(self.output_path, engine='openpyxl') as writer:
                    final_df.to_excel(writer, sheet_name='合并数据', index=False)
                
                self.progress.stop()
                self.update_status("合并完成!")
                
                # 显示完成通知
                toast = ToastNotification(
                    title="合并完成",
                    message=f"成功合并 {len(self.selected_files)} 个文件到 {os.path.basename(self.output_path)}",
                    duration=3000,
                )
                toast.show_toast()
            else:
                self.progress.stop()
                self.update_status("没有数据可以合并")
                Messagebox.show_info("没有找到可以合并的数据", "信息")
                
        except Exception as e:
            self.progress.stop()
            self.update_status("合并失败")
            Messagebox.show_error(f"合并过程中出现错误:\n{str(e)}", "错误")
    
    def update_status(self, message):
        self.status_label.config(text=message)
        self.root.update_idletasks()


def main():
    # 创建主窗口
    root = ttk.Window(themename="litera")  # 使用litera主题，简洁美观
    app = ExcelMergerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()