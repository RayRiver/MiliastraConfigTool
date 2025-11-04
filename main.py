"""Miliastra 配置转换工具 - 主程序"""
import sys
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from types_loader import TypesLoader
from struct_loader import StructLoader
from json_to_excel import JsonToExcelConverter
from excel_to_json import ExcelToJsonConverter


class ConfigConverterApp(tk.Tk):
    """配置转换工具主界面"""
    
    def __init__(self):
        super().__init__()
        
        self.title("千星奇域配置转换工具")
        self.geometry("650x480")
        self.resizable(False, False)
        
        # 设置默认路径
        self.project_root = Path.cwd()
        self.define_dir = self.project_root / "define"
        
        # 初始化变量
        self.mode = tk.StringVar(value="json2excel")
        self.input_path = tk.StringVar()
        
        # 加载类型定义和结构映射
        self.types_loader = None
        self.struct_loader = None
        self._load_types()
        self._load_struct_mappings()
        
        # 构建界面
        self._build_ui()
        
        # 居中窗口
        self._center_window()
    
    def _load_types(self):
        """加载类型定义"""
        types_file = self.define_dir / "Types.json"
        if types_file.exists():
            try:
                self.types_loader = TypesLoader(types_file)
            except Exception as e:
                print(f"加载类型定义失败: {e}")
    
    def _load_struct_mappings(self):
        """加载结构体映射"""
        if self.define_dir.exists():
            try:
                self.struct_loader = StructLoader(self.define_dir)
            except Exception as e:
                print(f"加载结构体映射失败: {e}")
    
    def _build_ui(self):
        """构建用户界面"""
        # 主容器
        main_frame = ttk.Frame(self, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 标题
        title_label = ttk.Label(
            main_frame,
            text="千星奇域配置转换工具",
            font=("Microsoft YaHei UI", 16, "bold")
        )
        title_label.pack(pady=(0, 20))
        
        # 模式选择
        mode_frame = ttk.LabelFrame(main_frame, text="转换模式", padding="10")
        mode_frame.pack(fill=tk.X, pady=(0, 15))
        
        ttk.Radiobutton(
            mode_frame,
            text="JSON → Excel  (将配置数据导出为 Excel 表格)",
            variable=self.mode,
            value="json2excel",
            command=self._on_mode_change
        ).pack(anchor=tk.W, pady=5)
        
        ttk.Radiobutton(
            mode_frame,
            text="Excel → JSON  (将 Excel 表格导入为配置数据)",
            variable=self.mode,
            value="excel2json",
            command=self._on_mode_change
        ).pack(anchor=tk.W, pady=5)
        
        # 文件选择区域
        files_frame = ttk.LabelFrame(main_frame, text="文件选择", padding="10")
        files_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        # 说明文本
        self.info_label = ttk.Label(
            files_frame,
            text="程序将根据 JSON 文件中的 structId 自动识别对应的结构模板",
            font=("Microsoft YaHei UI", 9),
            foreground="green"
        )
        self.info_label.grid(row=0, column=0, columnspan=3, sticky=tk.W, pady=(0, 15))
        
        # 输入文件选择
        self.input_label = ttk.Label(files_frame, text="输入文件:")
        self.input_label.grid(row=1, column=0, sticky=tk.W, pady=5)
        
        ttk.Entry(
            files_frame,
            textvariable=self.input_path,
            width=50
        ).grid(row=1, column=1, padx=10, pady=5)
        ttk.Button(
            files_frame,
            text="浏览...",
            command=self._choose_input,
            width=10
        ).grid(row=1, column=2, pady=5)
        
        self.input_hint = ttk.Label(
            files_frame,
            text="(选择要转换的 JSON 数据文件)",
            font=("Microsoft YaHei UI", 8),
            foreground="gray"
        )
        self.input_hint.grid(row=2, column=1, sticky=tk.W, pady=(0, 10))
        
        # 操作按钮
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=(0, 10))
        
        self.convert_button = ttk.Button(
            button_frame,
            text="开始转换",
            command=self._start_conversion,
            width=20
        )
        self.convert_button.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(
            button_frame,
            text="退出",
            command=self.quit,
            width=20
        ).pack(side=tk.LEFT, padx=5)
        
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(
            main_frame,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W
        )
        status_bar.pack(fill=tk.X)
    
    def _center_window(self):
        """窗口居中"""
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        x = (self.winfo_screenwidth() // 2) - (width // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f'{width}x{height}+{x}+{y}')
    
    def _on_mode_change(self):
        """模式切换时更新提示文本"""
        if self.mode.get() == "json2excel":
            self.input_hint.config(text="(选择要转换的 JSON 数据文件)")
        else:
            self.input_hint.config(text="(选择要转换的 Excel 文件)")
    
    def _choose_input(self):
        """选择输入文件"""
        if self.mode.get() == "json2excel":
            filetypes = [("JSON 文件", "*.json"), ("所有文件", "*.*")]
        else:
            filetypes = [("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        
        file_path = filedialog.askopenfilename(
            title="选择输入文件",
            initialdir=str(self.project_root),
            filetypes=filetypes
        )
        
        if file_path:
            self.input_path.set(file_path)
            self.status_var.set(f"已选择输入: {Path(file_path).name}")
    
    def _start_conversion(self):
        """开始转换"""
        # 验证输入文件
        if not self.input_path.get():
            messagebox.showerror("错误", "请选择输入文件！")
            return
        
        input_path = Path(self.input_path.get())
        if not input_path.exists():
            messagebox.showerror("错误", f"输入文件不存在:\n{input_path}")
            return
        
        # 自动识别模板
        if not self.struct_loader:
            messagebox.showerror("错误", "未找到 Structs.json，无法自动识别模板！")
            return
        
        # 根据模式和文件类型提取 structId
        struct_id = None
        file_ext = input_path.suffix.lower()
        
        # 检查文件类型与模式是否匹配
        if self.mode.get() == "json2excel" and file_ext != ".json":
            messagebox.showerror("错误", f"当前模式是 JSON → Excel，但选择的文件是 {file_ext}\n请切换到 Excel → JSON 模式！")
            return
        
        if self.mode.get() == "excel2json" and file_ext != ".xlsx":
            messagebox.showerror("错误", f"当前模式是 Excel → JSON，但选择的文件是 {file_ext}\n请切换到 JSON → Excel 模式！")
            return
        
        if self.mode.get() == "json2excel":
            # JSON -> Excel: 从 JSON 文件提取
            struct_id = self.struct_loader.extract_struct_id_from_data(input_path)
            if not struct_id:
                messagebox.showerror("错误", f"无法从 JSON 文件中提取 structId！\n请确认文件格式正确。")
                return
        else:
            # Excel -> JSON: 从 Excel 第0行读取
            try:
                from openpyxl import load_workbook
                wb = load_workbook(input_path)
                ws = wb.active
                struct_id = ws.cell(row=1, column=1).value
                if struct_id:
                    struct_id = str(struct_id)
            except Exception as e:
                messagebox.showerror("错误", f"无法从 Excel 读取 structId！\n错误详情: {str(e)}\n\n请确认：\n1. 文件是有效的 Excel 文件\n2. 第0行 A1 单元格包含 structId")
                return
            
            if not struct_id:
                messagebox.showerror("错误", "Excel 文件第0行 A1 单元格未找到 structId！\n\n请确认：\n1. 这是由本工具导出的 Excel 文件\n2. 第一行没有被删除或修改")
                return
        
        # 根据 structId 查找模板
        template_path = self.struct_loader.find_template_by_struct_id(struct_id)
        if not template_path:
            messagebox.showerror("错误", f"未找到 structId '{struct_id}' 对应的模板文件！\n请在 Structs.json 中检查配置。")
            return
        
        self.status_var.set(f"自动识别到模板: {template_path.name}")
        self.update()
        
        # 选择输出文件
        if self.mode.get() == "json2excel":
            output_path = self._choose_output_excel(input_path)
        else:
            output_path = self._choose_output_json(input_path)
        
        if not output_path:
            return
        
        # 执行转换
        try:
            self.status_var.set("正在转换...")
            self.convert_button.config(state=tk.DISABLED)
            self.update()
            
            if self.mode.get() == "json2excel":
                self._convert_json_to_excel(template_path, input_path, output_path)
            else:
                self._convert_excel_to_json(template_path, input_path, output_path)
            
            self.status_var.set("转换完成！")
            messagebox.showinfo("成功", f"转换完成！\n输出文件: {output_path.name}")
            
        except Exception as e:
            self.status_var.set("转换失败")
            error_msg = f"转换过程中出现错误:\n\n{str(e)}\n\n详细信息:\n{traceback.format_exc()}"
            messagebox.showerror("错误", error_msg)
        
        finally:
            self.convert_button.config(state=tk.NORMAL)
    
    def _choose_output_excel(self, input_path: Path) -> Path:
        """选择 Excel 输出路径"""
        default_name = input_path.stem + ".xlsx"
        
        file_path = filedialog.asksaveasfilename(
            title="保存 Excel 文件",
            initialdir=str(input_path.parent),
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        
        return Path(file_path) if file_path else None
    
    def _choose_output_json(self, input_path: Path) -> Path:
        """选择 JSON 输出路径"""
        default_name = input_path.stem + ".json"
        
        file_path = filedialog.asksaveasfilename(
            title="保存 JSON 文件",
            initialdir=str(input_path.parent),
            initialfile=default_name,
            defaultextension=".json",
            filetypes=[("JSON 文件", "*.json"), ("所有文件", "*.*")]
        )
        
        return Path(file_path) if file_path else None
    
    def _convert_json_to_excel(self, template_path: Path, input_path: Path, output_path: Path):
        """执行 JSON → Excel 转换"""
        # 加载结构定义（使用静态方法）
        struct_def = StructLoader.load_from_template(template_path)
        
        # 创建转换器并执行转换
        converter = JsonToExcelConverter(struct_def, self.types_loader)
        converter.convert(input_path, output_path)
    
    def _convert_excel_to_json(self, template_path: Path, input_path: Path, output_path: Path):
        """执行 Excel → JSON 转换"""
        # 加载结构定义（使用静态方法）
        struct_def = StructLoader.load_from_template(template_path)
        
        # 创建转换器并执行转换
        converter = ExcelToJsonConverter(struct_def, self.types_loader)
        converter.convert(input_path, output_path)


def main():
    """主函数"""
    try:
        app = ConfigConverterApp()
        app.mainloop()
    except Exception as e:
        print(f"程序启动失败: {e}")
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()

