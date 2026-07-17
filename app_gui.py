"""
图片转 Excel 工具 - 图形界面
双击「启动工具.bat」或运行: python app_gui.py
"""

import os
import re
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from convert_images_to_excel import IMAGE_EXTENSIONS, convert_images

APP_TITLE = "图片转 Excel 工具"
APP_DIR = Path(__file__).parent


class ImageToExcelApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("720x560")
        self.minsize(640, 480)
        self.configure(bg="#f5f6fa")

        self.image_paths: list[Path] = []
        self.output_path = tk.StringVar(value=str(APP_DIR / "图片转Excel结果.xlsx"))
        self.include_image = tk.BooleanVar(value=True)
        self.status_text = tk.StringVar(value="请选择要转换的图片")
        self.is_running = False

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        pad = {"padx": 16, "pady": 6}

        header = tk.Frame(self, bg="#4472C4", height=72)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text=APP_TITLE,
            font=("Microsoft YaHei UI", 18, "bold"),
            fg="white",
            bg="#4472C4",
        ).pack(side="left", padx=20, pady=16)
        tk.Label(
            header,
            text="把表格截图识别成可编辑 Excel",
            font=("Microsoft YaHei UI", 10),
            fg="#dce6f8",
            bg="#4472C4",
        ).pack(side="left", pady=20)

        body = tk.Frame(self, bg="#f5f6fa")
        body.pack(fill="both", expand=True, **pad)

        # --- 图片选择 ---
        img_frame = tk.LabelFrame(body, text="  选择图片  ", font=("Microsoft YaHei UI", 10), bg="#f5f6fa")
        img_frame.pack(fill="both", expand=True, pady=(0, 8))

        btn_row = tk.Frame(img_frame, bg="#f5f6fa")
        btn_row.pack(fill="x", padx=10, pady=8)

        tk.Button(
            btn_row,
            text="添加图片",
            command=self._add_files,
            font=("Microsoft YaHei UI", 10),
            width=12,
            bg="#ffffff",
            relief="groove",
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_row,
            text="添加文件夹",
            command=self._add_folder,
            font=("Microsoft YaHei UI", 10),
            width=12,
            bg="#ffffff",
            relief="groove",
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_row,
            text="清空列表",
            command=self._clear_list,
            font=("Microsoft YaHei UI", 10),
            width=10,
            bg="#ffffff",
            relief="groove",
        ).pack(side="left")

        list_wrap = tk.Frame(img_frame, bg="#f5f6fa")
        list_wrap.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        scroll = tk.Scrollbar(list_wrap)
        scroll.pack(side="right", fill="y")

        self.file_list = tk.Listbox(
            list_wrap,
            font=("Consolas", 10),
            selectmode=tk.EXTENDED,
            yscrollcommand=scroll.set,
            height=8,
        )
        self.file_list.pack(side="left", fill="both", expand=True)
        scroll.config(command=self.file_list.yview)

        tk.Label(
            img_frame,
            text="支持 JPG、PNG 等格式，每张图片对应 Excel 中的一个工作表",
            font=("Microsoft YaHei UI", 9),
            fg="#666",
            bg="#f5f6fa",
        ).pack(anchor="w", padx=12, pady=(0, 8))

        # --- 选项 ---
        opt_frame = tk.LabelFrame(body, text="  输出设置  ", font=("Microsoft YaHei UI", 10), bg="#f5f6fa")
        opt_frame.pack(fill="x", pady=(0, 8))

        tk.Checkbutton(
            opt_frame,
            text="在 Excel 中附带原图（方便对照核对，文件会更大）",
            variable=self.include_image,
            font=("Microsoft YaHei UI", 10),
            bg="#f5f6fa",
            activebackground="#f5f6fa",
        ).pack(anchor="w", padx=12, pady=8)

        out_row = tk.Frame(opt_frame, bg="#f5f6fa")
        out_row.pack(fill="x", padx=12, pady=(0, 10))

        tk.Label(out_row, text="保存位置：", font=("Microsoft YaHei UI", 10), bg="#f5f6fa").pack(side="left")
        tk.Entry(out_row, textvariable=self.output_path, font=("Microsoft YaHei UI", 10)).pack(
            side="left", fill="x", expand=True, padx=8
        )
        tk.Button(
            out_row,
            text="浏览…",
            command=self._pick_output,
            font=("Microsoft YaHei UI", 10),
            bg="#ffffff",
            relief="groove",
        ).pack(side="left")

        # --- 进度 ---
        prog_frame = tk.Frame(body, bg="#f5f6fa")
        prog_frame.pack(fill="x", pady=(0, 8))

        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 6))

        tk.Label(
            prog_frame,
            textvariable=self.status_text,
            font=("Microsoft YaHei UI", 9),
            fg="#444",
            bg="#f5f6fa",
            anchor="w",
        ).pack(fill="x")

        # --- 操作按钮 ---
        action_row = tk.Frame(body, bg="#f5f6fa")
        action_row.pack(fill="x", pady=(4, 0))

        self.convert_btn = tk.Button(
            action_row,
            text="开始转换",
            command=self._start_convert,
            font=("Microsoft YaHei UI", 12, "bold"),
            bg="#4472C4",
            fg="white",
            activebackground="#365899",
            activeforeground="white",
            relief="flat",
            padx=24,
            pady=8,
            cursor="hand2",
        )
        self.convert_btn.pack(side="left", padx=(0, 12))

        self.open_btn = tk.Button(
            action_row,
            text="打开结果文件夹",
            command=self._open_output_folder,
            font=("Microsoft YaHei UI", 10),
            bg="#ffffff",
            relief="groove",
            state="disabled",
        )
        self.open_btn.pack(side="left")

    def _refresh_listbox(self):
        self.file_list.delete(0, tk.END)
        for p in self.image_paths:
            self.file_list.insert(tk.END, p.name)
        self.status_text.set(f"已选择 {len(self.image_paths)} 张图片")

    def _add_paths(self, paths: list[Path]):
        existing = {p.resolve() for p in self.image_paths}
        for p in paths:
            if p.suffix.lower() in IMAGE_EXTENSIONS and p.resolve() not in existing:
                self.image_paths.append(p)
                existing.add(p.resolve())
        self.image_paths.sort(
            key=lambda x: (int(m.group()) if (m := re.search(r"\d+", x.stem)) else 0, x.name)
        )
        self._refresh_listbox()

    def _add_files(self):
        files = filedialog.askopenfilenames(
            title="选择图片",
            filetypes=[
                ("图片文件", "*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff"),
                ("所有文件", "*.*"),
            ],
        )
        if files:
            self._add_paths([Path(f) for f in files])

    def _add_folder(self):
        folder = filedialog.askdirectory(title="选择包含图片的文件夹")
        if folder:
            folder_path = Path(folder)
            imgs = [p for p in folder_path.iterdir() if p.suffix.lower() in IMAGE_EXTENSIONS]
            if not imgs:
                messagebox.showwarning("提示", "该文件夹中没有找到图片文件。")
                return
            self._add_paths(imgs)

    def _clear_list(self):
        self.image_paths.clear()
        self._refresh_listbox()

    def _pick_output(self):
        path = filedialog.asksaveasfilename(
            title="选择保存位置",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialfile="图片转Excel结果.xlsx",
        )
        if path:
            self.output_path.set(path)

    def _set_running(self, running: bool):
        self.is_running = running
        state = "disabled" if running else "normal"
        self.convert_btn.config(state=state)

    def _start_convert(self):
        if self.is_running:
            return
        if not self.image_paths:
            messagebox.showwarning("提示", "请先添加至少一张图片。")
            return

        output = Path(self.output_path.get().strip())
        if not output.suffix.lower() == ".xlsx":
            output = output.with_suffix(".xlsx")
            self.output_path.set(str(output))

        if output.exists():
            if not messagebox.askyesno("确认覆盖", f"文件已存在，是否覆盖？\n{output.name}"):
                return

        self.open_btn.config(state="disabled")
        self._set_running(True)
        self.progress["value"] = 0
        self.status_text.set("正在初始化，首次运行可能稍慢…")

        thread = threading.Thread(
            target=self._run_convert,
            args=(list(self.image_paths), output, self.include_image.get()),
            daemon=True,
        )
        thread.start()

    def _run_convert(self, images, output, include_image):
        def on_progress(current, total, message):
            pct = (current / total * 100) if total else 0
            self.after(0, lambda: self._update_progress(pct, message))

        try:
            summary = convert_images(
                images,
                output,
                include_original_image=include_image,
                on_progress=on_progress,
            )
            self.after(0, lambda: self._on_success(summary, output))
        except Exception as exc:
            self.after(0, lambda: self._on_error(str(exc)))

    def _update_progress(self, pct, message):
        self.progress["value"] = pct
        self.status_text.set(message)

    def _on_success(self, summary, output: Path):
        self._set_running(False)
        self.progress["value"] = 100
        self.open_btn.config(state="normal")

        total_rows = sum(s["rows"] for s in summary["sheets"])
        msg = (
            f"转换完成！\n\n"
            f"文件：{output}\n"
            f"工作表：{len(summary['sheets'])} 个\n"
            f"共识别约 {total_rows} 行数据"
        )
        if summary["errors"]:
            msg += f"\n\n有 {len(summary['errors'])} 张图片识别出错，请打开 Excel 对照检查。"

        self.status_text.set(f"完成！已保存到 {output.name}")
        messagebox.showinfo("转换成功", msg)

    def _on_error(self, error: str):
        self._set_running(False)
        self.status_text.set("转换失败")
        messagebox.showerror("错误", f"转换过程中出现问题：\n{error}")

    def _open_output_folder(self):
        path = Path(self.output_path.get().strip())
        folder = path.parent if path.exists() else path.parent
        folder.mkdir(parents=True, exist_ok=True)
        os.startfile(str(folder))

    def _on_close(self):
        if self.is_running:
            if not messagebox.askyesno("确认退出", "正在转换中，确定要退出吗？"):
                return
        self.destroy()


def main():
    try:
        app = ImageToExcelApp()
        app.mainloop()
    except ImportError as exc:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "缺少依赖",
            "请先安装依赖后再运行：\n\npip install -r requirements.txt\n\n"
            f"详细错误：{exc}",
        )
        root.destroy()
        sys.exit(1)


if __name__ == "__main__":
    main()
