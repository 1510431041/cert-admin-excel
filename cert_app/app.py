from __future__ import annotations

import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .constants import BASE_COLUMNS, CERT_CATEGORIES
from .excel_loader import ExcelFormatError, certificate_status, known_categories, load_people_from_excels, summarize_category
from .exporter import export_people_to_excel
from .models import Person


class CertificateApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()

        self.title("证书信息管理")
        self.geometry("1180x720")
        self.minsize(980, 580)

        self.people: list[Person] = []
        self.filtered_people: list[Person] = []
        self.categories = list(CERT_CATEGORIES)
        self.selected_file = tk.StringVar(value="尚未选择 Excel 文件")
        self.keyword_var = tk.StringVar()
        self.category_filter_var = tk.StringVar(value="全部")
        self.status_filter_var = tk.StringVar(value="全部")
        self.cert_name_filter_var = tk.StringVar(value="全部")
        self.result_count_var = tk.StringVar(value="共 0 人")
        self.keyword_var.trace_add("write", lambda *_args: self._refresh_people_table())
        self.cert_name_filter_var.trace_add("write", lambda *_args: self._refresh_people_table())

        self._configure_style()
        self._build_layout()

    def _configure_style(self) -> None:
        self.style = ttk.Style(self)
        self.style.theme_use("clam")
        self.style.configure("Treeview", rowheight=28, font=("Microsoft YaHei UI", 10))
        self.style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))
        self.style.configure("TButton", font=("Microsoft YaHei UI", 10))
        self.style.configure("TLabel", font=("Microsoft YaHei UI", 10))

    def _build_layout(self) -> None:
        top_bar = ttk.Frame(self, padding=(12, 12, 12, 8))
        top_bar.pack(fill=tk.X)

        ttk.Button(top_bar, text="选择 Excel", command=self._choose_files).pack(side=tk.LEFT)
        ttk.Button(top_bar, text="导出当前结果", command=self._export_current_results).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Label(top_bar, textvariable=self.selected_file).pack(side=tk.LEFT, padx=(12, 0))

        filter_bar = ttk.Frame(self, padding=(12, 0, 12, 8))
        filter_bar.pack(fill=tk.X)

        ttk.Label(filter_bar, text="关键词").pack(side=tk.LEFT)
        keyword_entry = ttk.Entry(filter_bar, textvariable=self.keyword_var, width=24)
        keyword_entry.pack(side=tk.LEFT, padx=(6, 14))
        keyword_entry.bind("<Return>", lambda _event: self._refresh_people_table())

        ttk.Label(filter_bar, text="证书类别").pack(side=tk.LEFT)
        self.category_filter = ttk.Combobox(
            filter_bar,
            textvariable=self.category_filter_var,
            values=["全部", *self.categories],
            state="readonly",
            width=14,
        )
        self.category_filter.pack(side=tk.LEFT, padx=(6, 14))
        self.category_filter.bind("<<ComboboxSelected>>", lambda _event: self._refresh_people_table())

        ttk.Label(filter_bar, text="证书状态").pack(side=tk.LEFT)
        self.status_filter = ttk.Combobox(
            filter_bar,
            textvariable=self.status_filter_var,
            values=["全部", "正常", "即将到期", "已过期", "未填日期"],
            state="readonly",
            width=12,
        )
        self.status_filter.pack(side=tk.LEFT, padx=(6, 14))
        self.status_filter.bind("<<ComboboxSelected>>", lambda _event: self._refresh_people_table())

        ttk.Label(filter_bar, text="证书名称").pack(side=tk.LEFT)
        self.cert_name_filter = ttk.Combobox(
            filter_bar,
            textvariable=self.cert_name_filter_var,
            values=["全部"],
            state="readonly",
            width=14,
        )
        self.cert_name_filter.pack(side=tk.LEFT, padx=(6, 14))
        self.cert_name_filter.bind("<<ComboboxSelected>>", lambda _event: self._refresh_people_table())

        ttk.Button(filter_bar, text="筛选", command=self._refresh_people_table).pack(side=tk.LEFT)
        ttk.Button(filter_bar, text="重置", command=self._reset_filters).pack(side=tk.LEFT, padx=(8, 14))
        ttk.Label(filter_bar, textvariable=self.result_count_var).pack(side=tk.LEFT)

        main = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))

        people_frame = ttk.Frame(main)
        detail_frame = ttk.Frame(main)
        main.add(people_frame, weight=3)
        main.add(detail_frame, weight=2)

        self._build_people_table(people_frame)
        self._build_detail_table(detail_frame)

    def _build_people_table(self, parent: ttk.Frame) -> None:
        columns = BASE_COLUMNS + self.categories
        self.people_tree = ttk.Treeview(parent, columns=columns, show="headings", selectmode="browse")
        self.people_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        widths = {
            "序号": 70,
            "姓名": 100,
            "身份证号": 180,
            "岗位": 120,
            "单位": 150,
            "用工性质": 110,
            "特种作业证": 150,
            "特种设备证": 150,
            "安防证": 140,
        }
        for column in columns:
            self.people_tree.heading(column, text=column)
            self.people_tree.column(column, width=widths.get(column, 130), anchor=tk.CENTER)

        scroll_y = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=self.people_tree.yview)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.people_tree.configure(yscrollcommand=scroll_y.set)

        self.people_tree.bind("<<TreeviewSelect>>", self._show_selected_person_default)
        self.people_tree.bind("<Double-1>", self._show_clicked_category)

    def _build_detail_table(self, parent: ttk.Frame) -> None:
        header = ttk.Frame(parent)
        header.pack(fill=tk.X, pady=(0, 8))

        self.detail_title = tk.StringVar(value="请选择左侧人员，或双击证书类别查看明细")
        ttk.Label(header, textvariable=self.detail_title, font=("Microsoft YaHei UI", 11, "bold")).pack(anchor=tk.W)

        columns = ["证书大类", "证书名称", "证书编号", "证书到期时间", "发证机构", "状态", "备注"]
        self.detail_tree = ttk.Treeview(parent, columns=columns, show="headings")
        self.detail_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        widths = {
            "证书大类": 110,
            "证书名称": 120,
            "证书编号": 150,
            "证书到期时间": 120,
            "发证机构": 160,
            "状态": 90,
            "备注": 140,
        }
        for column in columns:
            self.detail_tree.heading(column, text=column)
            self.detail_tree.column(column, width=widths[column], anchor=tk.CENTER)

        scroll_y = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=self.detail_tree.yview)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.detail_tree.configure(yscrollcommand=scroll_y.set)

        self.detail_tree.tag_configure("expired", foreground="#b42318")
        self.detail_tree.tag_configure("expiring", foreground="#b54708")
        self.detail_tree.tag_configure("normal", foreground="#067647")

    def _choose_files(self) -> None:
        file_paths = filedialog.askopenfilenames(
            title="选择证书信息 Excel，可多选",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if not file_paths:
            return

        try:
            self.people = load_people_from_excels(file_paths)
        except ExcelFormatError as exc:
            self._show_validation_errors(exc.errors)
            return
        except Exception as exc:
            messagebox.showerror("读取失败", f"无法读取 Excel 文件：\n{exc}")
            return

        self.categories = known_categories(self.people)
        self._refresh_filter_options()
        self.selected_file.set(self._selected_files_text(file_paths))
        self._refresh_people_table()
        self._clear_details("已导入 Excel，请选择人员查看证书明细")

    def _export_current_results(self) -> None:
        if not self.people:
            messagebox.showinfo("暂无数据", "请先选择 Excel 文件导入数据。")
            return

        self._refresh_people_table()
        if not self.filtered_people:
            messagebox.showinfo("暂无可导出数据", "当前筛选条件下没有人员数据。")
            return

        default_name = f"证书信息导出_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        output_path = filedialog.asksaveasfilename(
            title="导出当前结果",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel 文件", "*.xlsx")],
        )
        if not output_path:
            return

        try:
            export_people_to_excel(self.filtered_people, self.categories, output_path)
        except Exception as exc:
            messagebox.showerror("导出失败", f"无法导出 Excel 文件：\n{exc}")
            return

        messagebox.showinfo("导出完成", f"已导出：\n{output_path}")

    def _show_validation_errors(self, errors: list[str]) -> None:
        window = tk.Toplevel(self)
        window.title("数据校验未通过")
        window.geometry("760x420")
        window.transient(self)
        window.grab_set()

        ttk.Label(window, text="请修正以下问题后重新导入：", font=("Microsoft YaHei UI", 10, "bold")).pack(
            anchor=tk.W, padx=12, pady=(12, 6)
        )

        frame = ttk.Frame(window, padding=(12, 0, 12, 12))
        frame.pack(fill=tk.BOTH, expand=True)

        text = tk.Text(frame, wrap=tk.WORD, font=("Microsoft YaHei UI", 10))
        text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text.configure(yscrollcommand=scrollbar.set)
        text.insert(tk.END, "\n".join(f"{index}. {error}" for index, error in enumerate(errors, start=1)))
        text.configure(state=tk.DISABLED)

        button_bar = ttk.Frame(window, padding=(12, 0, 12, 12))
        button_bar.pack(fill=tk.X)
        ttk.Button(button_bar, text="关闭", command=window.destroy).pack(side=tk.RIGHT)

    @staticmethod
    def _selected_files_text(file_paths: tuple[str, ...]) -> str:
        if len(file_paths) == 1:
            return str(Path(file_paths[0]))
        return f"已选择 {len(file_paths)} 个 Excel 文件：" + "；".join(Path(path).name for path in file_paths)

    def _refresh_people_table(self) -> None:
        self.people_tree.delete(*self.people_tree.get_children())

        expected_columns = BASE_COLUMNS + self.categories
        if list(self.people_tree["columns"]) != expected_columns:
            self.people_tree.configure(columns=expected_columns)
            for column in expected_columns:
                self.people_tree.heading(column, text=column)
                self.people_tree.column(column, width=140, anchor=tk.CENTER)

        self.filtered_people = [person for person in self.people if self._matches_filters(person)]
        self.result_count_var.set(f"共 {len(self.filtered_people)} 人 / 总 {len(self.people)} 人")

        for index, person in enumerate(self.filtered_people):
            values = [
                person.sequence,
                person.name,
                person.id_number,
                person.position,
                person.department,
                person.employment_type,
            ]
            values.extend(summarize_category(person, category) for category in self.categories)
            self.people_tree.insert("", tk.END, iid=str(index), values=values)

    def _selected_person(self) -> Person | None:
        selected = self.people_tree.selection()
        if not selected:
            return None
        return self.filtered_people[int(selected[0])]

    def _matches_filters(self, person: Person) -> bool:
        keyword = self.keyword_var.get().strip().lower()
        category = self.category_filter_var.get()
        status = self.status_filter_var.get()
        cert_name = self.cert_name_filter_var.get()

        if keyword and keyword not in self._person_search_text(person):
            return False

        certificates = []
        if category and category != "全部":
            certificates = person.certificates.get(category, [])
        else:
            for items in person.certificates.values():
                certificates.extend(items)

        if category and category != "全部" and not certificates:
            return False

        if cert_name and cert_name != "全部":
            if not any(cert.name == cert_name for cert in certificates):
                return False

        if status and status != "全部":
            return any(certificate_status(cert.expires_on) == status for cert in certificates)

        return True

    def _person_search_text(self, person: Person) -> str:
        parts = [
            person.sequence,
            person.name,
            person.id_number,
            person.position,
            person.department,
            person.employment_type,
        ]
        for items in person.certificates.values():
            for cert in items:
                parts.extend([cert.category, cert.name, cert.number, cert.issuer, cert.note])
        return " ".join(parts).lower()

    def _collect_cert_names(self) -> list[str]:
        names: list[str] = []
        seen: set[str] = set()
        for person in self.people:
            for certs in person.certificates.values():
                for cert in certs:
                    if cert.name and cert.name not in seen:
                        names.append(cert.name)
                        seen.add(cert.name)
        return sorted(names)

    def _refresh_filter_options(self) -> None:
        values = ["全部", *self.categories]
        self.category_filter.configure(values=values)
        if self.category_filter_var.get() not in values:
            self.category_filter_var.set("全部")

        cert_name_values = ["全部", *self._collect_cert_names()]
        self.cert_name_filter.configure(values=cert_name_values)
        if self.cert_name_filter_var.get() not in cert_name_values:
            self.cert_name_filter_var.set("全部")

    def _reset_filters(self) -> None:
        self.keyword_var.set("")
        self.category_filter_var.set("全部")
        self.status_filter_var.set("全部")
        self.cert_name_filter_var.set("全部")
        self._refresh_people_table()
        self._clear_details("已重置筛选条件")

    def _show_selected_person_default(self, _event: tk.Event) -> None:
        person = self._selected_person()
        if person is None:
            return
        self._show_certificates(person, None)

    def _show_clicked_category(self, event: tk.Event) -> None:
        person = self._selected_person()
        if person is None:
            return

        column_id = self.people_tree.identify_column(event.x)
        if not column_id:
            self._show_certificates(person, None)
            return

        column_index = int(column_id.replace("#", "")) - 1
        columns = list(self.people_tree["columns"])
        if column_index < 0 or column_index >= len(columns):
            return

        clicked_column = columns[column_index]
        if clicked_column in self.categories:
            self._show_certificates(person, clicked_column)
        else:
            self._show_certificates(person, None)

    def _show_certificates(self, person: Person, category: str | None) -> None:
        self.detail_tree.delete(*self.detail_tree.get_children())

        certificates = []
        if category:
            certificates = person.certificates.get(category, [])
            self.detail_title.set(f"{person.name} - {category} 明细")
        else:
            for items in person.certificates.values():
                certificates.extend(items)
            self.detail_title.set(f"{person.name} - 全部证书明细")

        for cert in certificates:
            status = certificate_status(cert.expires_on)
            tag = self._status_tag(status)
            expires_text = cert.expires_on.strftime("%Y-%m-%d") if cert.expires_on else ""
            self.detail_tree.insert(
                "",
                tk.END,
                values=[cert.category, cert.name, cert.number, expires_text, cert.issuer, status, cert.note],
                tags=(tag,),
            )

    def _clear_details(self, title: str) -> None:
        self.detail_title.set(title)
        self.detail_tree.delete(*self.detail_tree.get_children())

    @staticmethod
    def _status_tag(status: str) -> str:
        if status == "已过期":
            return "expired"
        if status == "即将到期":
            return "expiring"
        return "normal"


def main() -> None:
    app = CertificateApp()
    app.mainloop()
