import os
import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext
import win32com.client


def page_range(page_count, skip_last, first_n):
    """根据“跳过末 N 页 / 只导出前 N 页”计算页号范围 [start, end]（含两端）。"""
    start = 1
    # 跳过最后 N 页；若全部被跳掉则至少保留第 1 页（兼容单页文件）
    end = max(1, page_count - skip_last)
    # 只导出前 N 页；0 表示不限
    if first_n > 0:
        end = min(end, first_n)
    if end < start:
        return None
    return start, end


def is_background(page):
    """判断某页是否为背景页（PageType: 0=前台, 1=背景）。无法判断时按前台处理。"""
    try:
        return bool(page.PageSheet.CellU("PageType").ResultIU)
    except Exception:
        return False


def convert_batch(input_dir_str, skip_last, first_n, output_format, use_en, log_queue):
    """核心批量转换，运行在后台线程。进度统一写入 log_queue 供界面回显。"""
    log = log_queue.put
    input_path = Path(input_dir_str)

    try:
        # 调用本地 Visio 应用程序，隐藏界面以加快后台处理
        visio = win32com.client.DispatchEx("Visio.Application")
        visio.Visible = False
    except Exception as e:
        log(f"❌ 无法启动 Visio，请确保电脑上已安装 Microsoft Visio。\n错误详情: {e}")
        return

    success_count = 0
    error_count = 0

    try:
        for root_dir, dirs, files in os.walk(input_path):
            for file_name in files:
                if not file_name.lower().endswith(('.vsd', '.vsdx')):
                    continue
                source_file_path = Path(root_dir) / file_name

                # 目标路径：-en 模式保留目录结构并追加 -en；否则输出到源目录
                rel_path = source_file_path.relative_to(input_path)
                if use_en:
                    new_folder_parts = [f"{part}-en" for part in rel_path.parent.parts]
                    output_root_name = f"{input_path.name}-en"
                    output_base_path = input_path.parent / output_root_name
                    target_dir = output_base_path.joinpath(*new_folder_parts)
                    target_file_prefix = f"{source_file_path.stem}-en"
                else:
                    output_base_path = input_path
                    target_dir = input_path.joinpath(rel_path.parent)
                    target_file_prefix = source_file_path.stem
                target_dir.mkdir(parents=True, exist_ok=True)

                log(f"正在处理: {source_file_path.name}")

                doc = None
                exported = 0
                failed = False
                try:
                    doc = visio.Documents.Open(str(source_file_path.resolve()))
                    page_count = doc.Pages.Count

                    rng = page_range(page_count, skip_last, first_n)
                    if rng is None:
                        log(f"  ⏭ 页数({page_count})不足以执行当前跳过设置，跳过: {file_name}")
                        failed = True
                        continue
                    start, end = rng
                    log(f"  ℹ 共 {page_count} 页，本次导出第 {start}~{end} 页")

                    for i in range(start, end + 1):
                        page = doc.Pages(i)
                        if is_background(page):
                            log(f"  ⏭ 跳过背景页: 第 {i} 页")
                            continue

                        # 单页文件保持原名；多页文件追加页码（例如 test-en_P01.png）
                        if page_count == 1:
                            target_file_path = target_dir / f"{target_file_prefix}{output_format}"
                        else:
                            target_file_path = target_dir / f"{target_file_prefix}_P{i:02d}{output_format}"

                        try:
                            page.Export(str(target_file_path.resolve()))
                            exported += 1
                            log(f"  ✅ 已导出第 {i} 页 -> {target_file_path.name}")
                        except Exception as e:
                            log(f"  ❌ 第 {i} 页导出失败: {e}")
                            failed = True

                except Exception as e:
                    log(f"❌ 转换失败: {source_file_path} \n原因: {e}")
                    failed = True
                finally:
                    if doc is not None:
                        try:
                            doc.Saved = True
                            doc.Close()
                        except Exception:
                            pass

                if failed:
                    error_count += 1
                elif exported == 0:
                    log(f"  ⚠ 没有可导出的前台页面，已跳过: {file_name}")
                    error_count += 1
                else:
                    success_count += 1
    finally:
        visio.Quit()
        log("")
        log(f"✅ 批量转换完成！")
        log(f"成功转换: {success_count} 个文件")
        log(f"转换失败: {error_count} 个文件")
        log(f"输出目录: {output_base_path}")


class App:
    def __init__(self, root):
        root.title("Visio 批量转图片")
        root.geometry("640x480")
        root.minsize(560, 400)

        pad = {"padx": 8, "pady": 4}
        frm = ttk.Frame(root, padding=10)
        frm.pack(fill="both", expand=True)

        # 第 1 行：目录选择
        row = ttk.Frame(frm)
        row.pack(fill="x", **pad)
        ttk.Label(row, text="目录:").pack(side="left")
        self.dir_var = tk.StringVar()
        ttk.Entry(row, textvariable=self.dir_var).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="浏览…", command=self.pick_dir).pack(side="left", padx=(6, 0))

        # 第 2 行：跳过末 N 页 / 只导出前 N 页
        row = ttk.Frame(frm)
        row.pack(fill="x", **pad)
        ttk.Label(row, text="跳过每页最后").pack(side="left")
        self.skip_var = tk.IntVar(value=1)
        ttk.Spinbox(row, from_=0, to=50, width=4, textvariable=self.skip_var).pack(side="left", padx=4)
        ttk.Label(row, text="页").pack(side="left")
        ttk.Label(row, text="      仅导出每页前").pack(side="left")
        self.first_var = tk.IntVar(value=0)
        ttk.Spinbox(row, from_=0, to=50, width=4, textvariable=self.first_var).pack(side="left", padx=4)
        ttk.Label(row, text="页（0=不限）").pack(side="left")

        # 第 3 行：格式 / -en 目录
        row = ttk.Frame(frm)
        row.pack(fill="x", **pad)
        ttk.Label(row, text="图片格式:").pack(side="left")
        self.fmt_var = tk.StringVar(value=".png")
        ttk.Combobox(row, textvariable=self.fmt_var, values=[".png", ".jpg"], width=5, state="readonly").pack(side="left", padx=(4, 20))
        self.en_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(row, text="输出到 xxx-en 目录（翻译工作流）", variable=self.en_var).pack(side="left")

        # 第 4 行：开始按钮
        self.start_btn = ttk.Button(frm, text="开始转换", command=self.start)
        self.start_btn.pack(fill="x", **pad)

        # 第 5 行：日志
        self.log_box = scrolledtext.ScrolledText(frm, height=14, state="disabled", font=("Microsoft YaHei", 9))
        self.log_box.pack(fill="both", expand=True, **pad)

        # 后台线程与日志队列
        self.log_queue = queue.Queue()
        self.worker = None
        root.after(100, self.pump_log)

    def pick_dir(self):
        d = filedialog.askdirectory(title="选择包含 VSD 文件的根目录")
        if d:
            self.dir_var.set(d)

    def log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", msg + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def pump_log(self):
        try:
            while True:
                self.log(self.log_queue.get_nowait())
        except queue.Empty:
            pass
        # 线程结束后恢复按钮
        if self.worker is not None and not self.worker.is_alive():
            self.start_btn.configure(state="normal")
            self.worker = None
        self.log_box.master.after(100, self.pump_log)

    def start(self):
        input_dir = self.dir_var.get().strip()
        if not input_dir or not os.path.isdir(input_dir):
            self.log("❌ 请先选择有效的目录。")
            return
        self.log("=" * 40)
        self.log(f"开始批量转换: {input_dir}")
        self.start_btn.configure(state="disabled")
        self.worker = threading.Thread(
            target=convert_batch,
            args=(input_dir, self.skip_var.get(), self.first_var.get(),
                  self.fmt_var.get(), self.en_var.get(), self.log_queue),
            daemon=True,
        )
        self.worker.start()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
