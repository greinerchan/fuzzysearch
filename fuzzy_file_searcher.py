#!/usr/bin/env python3
"""
Fuzzy File Searcher - A tool to search for text content across multiple file formats.
Supports: Excel (.xlsx, .xls), CSV (.csv), Word (.docx), PDF (.pdf), and text files (.txt, .log, .md, .json, .xml, .html, .py, .js, etc.)
"""

import os
import sys
import shutil
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import traceback

# File parsing imports
import csv
import io


class FileSearchEngine:
    """Engine for searching text across multiple file formats."""

    SUPPORTED_EXTENSIONS = {
        '.txt', '.log', '.md', '.json', '.xml', '.html', '.htm',
        '.py', '.js', '.ts', '.jsx', '.tsx', '.java', '.c', '.cpp', '.h', '.hpp',
        '.css', '.scss', '.less', '.yaml', '.yml', '.toml', '.ini', '.cfg',
        '.conf', '.sh', '.bash', '.zsh', '.bat', '.ps1', '.rb', '.php', '.go',
        '.rs', '.swift', '.kt', '.kts', '.sql', '.r', '.lua', '.pl', '.pm',
        '.csv', '.xlsx', '.xls', '.docx', '.doc', '.pdf',
    }

    @staticmethod
    def extract_text_from_pdf(filepath):
        """Extract text from PDF files."""
        try:
            from pdfminer.high_level import extract_text
            text = extract_text(filepath)
            if text:
                return text
        except Exception:
            pass
        try:
            import PyPDF2
            text_parts = []
            with open(filepath, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                for page in reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text_parts.append(page_text)
            return "\n".join(text_parts)
        except Exception:
            return ""

    @staticmethod
    def extract_text_from_docx(filepath):
        """Extract text from Word documents."""
        try:
            from docx import Document
            doc = Document(filepath)
            paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
            return "\n".join(paragraphs)
        except Exception:
            return ""

    @staticmethod
    def extract_text_from_xlsx(filepath):
        """Extract text from Excel files."""
        try:
            import openpyxl
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            text_parts = []
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    row_text = " ".join([
                        str(cell) for cell in row if cell is not None
                    ])
                    if row_text.strip():
                        text_parts.append(row_text)
            return "\n".join(text_parts)
        except Exception:
            return ""

    @staticmethod
    def extract_text_from_xls(filepath):
        """Extract text from legacy Excel (.xls) files."""
        try:
            import xlrd
            wb = xlrd.open_workbook(filepath)
            text_parts = []
            for sheet_idx in range(wb.nsheets):
                sheet = wb.sheet_by_index(sheet_idx)
                for row_idx in range(sheet.nrows):
                    row_text = " ".join([
                        str(sheet.cell_value(row_idx, col_idx))
                        for col_idx in range(sheet.ncols)
                    ])
                    if row_text.strip():
                        text_parts.append(row_text)
            return "\n".join(text_parts)
        except Exception:
            return ""

    @staticmethod
    def extract_text_from_csv(filepath):
        """Extract text from CSV files."""
        try:
            text_parts = []
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                reader = csv.reader(f)
                for row in reader:
                    row_text = " ".join(row)
                    if row_text.strip():
                        text_parts.append(row_text)
            return "\n".join(text_parts)
        except Exception:
            return ""

    @staticmethod
    def extract_text_from_text(filepath):
        """Extract text from plain text files."""
        try:
            for encoding in ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']:
                try:
                    with open(filepath, 'r', encoding=encoding) as f:
                        return f.read()
                except UnicodeDecodeError:
                    continue
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                return f.read()
        except Exception:
            return ""

    def extract_text(self, filepath):
        """Extract text from a file based on its extension."""
        ext = Path(filepath).suffix.lower()
        try:
            if ext == '.pdf':
                return self.extract_text_from_pdf(filepath)
            elif ext in ('.docx', '.doc'):
                return self.extract_text_from_docx(filepath)
            elif ext == '.xlsx':
                return self.extract_text_from_xlsx(filepath)
            elif ext == '.xls':
                return self.extract_text_from_xls(filepath)
            elif ext == '.csv':
                return self.extract_text_from_csv(filepath)
            else:
                return self.extract_text_from_text(filepath)
        except Exception:
            return ""

    def search_in_file(self, filepath, query, case_sensitive=False):
        """Search for query in a single file."""
        if not query:
            return []

        search_query = query if case_sensitive else query.lower()
        text = self.extract_text(filepath)
        if not text:
            return []

        results = []
        lines = text.split('\n')
        for i, line in enumerate(lines):
            check_line = line if case_sensitive else line.lower()
            if search_query in check_line:
                start = max(0, i - 1)
                end = min(len(lines), i + 2)
                context_lines = lines[start:end]
                context = "\n".join(context_lines)
                results.append((i + 1, context.strip()))
        return results

    def search_files(self, filepaths, query, case_sensitive=False, progress_callback=None,
                     stop_flag=None):
        """Search through multiple files."""
        results = []
        total = len(filepaths)
        for idx, filepath in enumerate(filepaths):
            if stop_flag and stop_flag():
                break
            if progress_callback:
                progress_callback(idx + 1, total, filepath)
            matches = self.search_in_file(filepath, query, case_sensitive)
            if matches:
                results.append({
                    'filepath': filepath,
                    'filename': Path(filepath).name,
                    'matches': matches,
                    'match_count': len(matches)
                })
        return results


class FuzzyFileSearcherApp:
    """Main GUI Application."""

    def __init__(self, root):
        self.root = root
        self.root.title("Fuzzy File Searcher")
        self.root.geometry("1200x750")
        self.root.minsize(800, 500)

        # Data
        self.search_engine = FileSearchEngine()
        self.search_folders = []
        self.search_results = []
        self.selected_results = set()
        self.output_folder = ""
        self.is_searching = False
        self._stop_search_flag = False

        # Build UI
        self._build_ui()

        # Bind keyboard shortcuts
        self.root.bind('<Control-a>', self._select_all)
        self.root.bind('<Control-A>', self._select_all)

    def _build_ui(self):
        """Build the user interface."""
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # === Top Section: Folder Selection ===
        folder_frame = ttk.LabelFrame(main_frame, text="Search Folders", padding="5")
        folder_frame.pack(fill=tk.X, pady=(0, 5))

        folder_list_frame = ttk.Frame(folder_frame)
        folder_list_frame.pack(fill=tk.X, pady=(0, 5))

        self.folder_listbox = tk.Listbox(
            folder_list_frame, height=3, selectmode=tk.EXTENDED,
            relief=tk.SUNKEN, borderwidth=1
        )
        folder_scrollbar = ttk.Scrollbar(
            folder_list_frame, orient=tk.VERTICAL, command=self.folder_listbox.yview
        )
        self.folder_listbox.configure(yscrollcommand=folder_scrollbar.set)
        self.folder_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        folder_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        folder_btn_frame = ttk.Frame(folder_frame)
        folder_btn_frame.pack(fill=tk.X)

        ttk.Button(folder_btn_frame, text="Add Folder", command=self._add_folder
                   ).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(folder_btn_frame, text="Remove Selected", command=self._remove_folders
                   ).pack(side=tk.LEFT, padx=5)

        # === Middle Section: Search ===
        search_frame = ttk.LabelFrame(main_frame, text="Search", padding="5")
        search_frame.pack(fill=tk.X, pady=5)

        search_row = ttk.Frame(search_frame)
        search_row.pack(fill=tk.X)

        ttk.Label(search_row, text="Search for:").pack(side=tk.LEFT, padx=(0, 5))
        self.search_entry = ttk.Entry(search_row, width=40)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.search_entry.bind('<Return>', lambda e: self._start_search())

        self.case_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(search_row, text="Case Sensitive", variable=self.case_var
                        ).pack(side=tk.LEFT, padx=5)

        self.search_btn = ttk.Button(
            search_row, text="Search", command=self._start_search, width=12
        )
        self.search_btn.pack(side=tk.LEFT, padx=5)

        self.stop_btn = ttk.Button(
            search_row, text="Stop", command=self._stop_search, width=8, state=tk.DISABLED
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 5))

        self.progress_var = tk.DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(
            search_row, variable=self.progress_var, mode='determinate', length=150
        )
        self.progress_bar.pack(side=tk.LEFT, padx=5)

        self.status_label = ttk.Label(search_row, text="Ready")
        self.status_label.pack(side=tk.LEFT, padx=5)

        # === Results Section ===
        result_frame = ttk.LabelFrame(main_frame, text="Search Results", padding="5")
        result_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        columns = ('checkbox', 'filename', 'path', 'matches', 'context')
        self.result_tree = ttk.Treeview(
            result_frame, columns=columns, show='headings',
            selectmode='extended', height=15
        )

        self.result_tree.heading('checkbox', text='✓')
        self.result_tree.heading('filename', text='Filename')
        self.result_tree.heading('path', text='File Path')
        self.result_tree.heading('matches', text='Matches')
        self.result_tree.heading('context', text='Preview / Context')

        self.result_tree.column('checkbox', width=40, anchor=tk.CENTER, stretch=False)
        self.result_tree.column('filename', width=200, minwidth=100)
        self.result_tree.column('path', width=350, minwidth=200)
        self.result_tree.column('matches', width=80, anchor=tk.CENTER, stretch=False)
        self.result_tree.column('context', width=400, minwidth=200)

        tree_scroll_y = ttk.Scrollbar(
            result_frame, orient=tk.VERTICAL, command=self.result_tree.yview
        )
        tree_scroll_x = ttk.Scrollbar(
            result_frame, orient=tk.HORIZONTAL, command=self.result_tree.xview
        )
        self.result_tree.configure(
            yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set
        )

        self.result_tree.grid(row=0, column=0, sticky='nsew')
        tree_scroll_y.grid(row=0, column=1, sticky='ns')
        tree_scroll_x.grid(row=1, column=0, sticky='ew')

        result_frame.grid_rowconfigure(0, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)

        self.result_tree.bind('<Button-1>', self._on_tree_click)
        self.result_tree.bind('<Double-Button-1>', self._on_tree_double_click)
        self.result_tree.bind('<space>', self._toggle_selection_key)

        # === Bottom Section: Actions ===
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=(5, 0))

        self.count_label = ttk.Label(action_frame, text="Results: 0")
        self.count_label.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(action_frame, text="Select All", command=self._select_all_results
                   ).pack(side=tk.LEFT, padx=2)
        ttk.Button(action_frame, text="Deselect All", command=self._deselect_all_results
                   ).pack(side=tk.LEFT, padx=2)

        ttk.Separator(action_frame, orient=tk.VERTICAL).pack(
            side=tk.LEFT, fill=tk.Y, padx=10, pady=2
        )

        ttk.Label(action_frame, text="Save to:").pack(side=tk.LEFT, padx=(0, 5))
        self.output_entry = ttk.Entry(action_frame, width=30)
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(action_frame, text="Browse...", command=self._select_output_folder
                   ).pack(side=tk.LEFT, padx=(0, 5))

        self.save_btn = ttk.Button(
            action_frame, text="Save Selected Files",
            command=self._save_selected_files, state=tk.DISABLED
        )
        self.save_btn.pack(side=tk.LEFT, padx=5)

        self.status_bar = ttk.Label(
            self.root, text="Ready", relief=tk.SUNKEN, anchor=tk.W, padding=(5, 2)
        )
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def _add_folder(self):
        folder = filedialog.askdirectory(title="Select a folder to search")
        if folder:
            self.search_folders.append(folder)
            self._refresh_folder_list()

    def _remove_folders(self):
        selected_indices = self.folder_listbox.curselection()
        for i in reversed(selected_indices):
            del self.search_folders[i]
        self._refresh_folder_list()

    def _refresh_folder_list(self):
        self.folder_listbox.delete(0, tk.END)
        for folder in self.search_folders:
            self.folder_listbox.insert(tk.END, folder)

    def _get_all_files(self):
        files = []
        for folder in self.search_folders:
            if not os.path.isdir(folder):
                continue
            for root_dir, _, filenames in os.walk(folder):
                for fname in filenames:
                    ext = Path(fname).suffix.lower()
                    if ext in FileSearchEngine.SUPPORTED_EXTENSIONS:
                        files.append(os.path.join(root_dir, fname))
        return files

    def _start_search(self):
        query = self.search_entry.get().strip()
        if not query:
            messagebox.showwarning("No Query", "Please enter a search term.")
            return
        if not self.search_folders:
            messagebox.showwarning("No Folders", "Please add at least one folder to search.")
            return

        self._clear_results()
        self.is_searching = True
        self._stop_search_flag = False
        self.search_btn.configure(state=tk.DISABLED)
        self.stop_btn.configure(state=tk.NORMAL)
        self.status_bar.configure(text="Searching...")

        search_query = query
        case_sensitive = self.case_var.get()

        self.search_thread = threading.Thread(
            target=self._search_thread,
            args=(search_query, case_sensitive),
            daemon=True
        )
        self.search_thread.start()

    def _stop_search(self):
        self._stop_search_flag = True
        self.is_searching = False
        self.stop_btn.configure(state=tk.DISABLED)
        self.status_bar.configure(text="Search stopped.")
        self.search_btn.configure(state=tk.NORMAL)

    def _search_thread(self, query, case_sensitive):
        try:
            all_files = self._get_all_files()
            total = len(all_files)

            if total == 0:
                self.root.after(0, lambda: self._display_results(
                    [], "No supported files found in the selected folders."))
                return

            def update_progress(current, total, filepath):
                try:
                    if self._stop_search_flag:
                        return
                    pct = (current / total) * 100 if total > 0 else 0
                    basename = os.path.basename(filepath)
                    self.root.after(0, lambda v=pct, b=basename, c=current, t=total: (
                        self.progress_var.set(v),
                        self.status_bar.configure(text=f"Searching: {b} ({c}/{t})")
                    ))
                except Exception:
                    pass

            results = self.search_engine.search_files(
                all_files, query, case_sensitive,
                progress_callback=update_progress,
                stop_flag=lambda: self._stop_search_flag
            )

            self.root.after(0, lambda r=results: self._display_results(r))
        except Exception as e:
            tb = traceback.format_exc()
            self.root.after(0, lambda msg=f"Error: {e}": self._show_error(msg))

    def _show_error(self, msg):
        self.status_bar.configure(text="Search failed. See error details.")
        self.progress_var.set(0)
        self.search_btn.configure(state=tk.NORMAL)
        self.stop_btn.configure(state=tk.DISABLED)
        self.is_searching = False
        messagebox.showerror("Search Error", str(msg))

    def _display_results(self, results, message=None):
        self._clear_results()
        self.search_results = results

        for i, result in enumerate(results):
            first_context = ""
            if result['matches']:
                first_context = result['matches'][0][1][:100]
            self.result_tree.insert(
                '', tk.END, iid=str(i),
                values=('☐', result['filename'], result['filepath'],
                        result['match_count'], first_context)
            )

        self.count_label.configure(text=f"Results: {len(results)}")

        if message:
            self.status_bar.configure(text=message)
        elif results:
            self.status_bar.configure(
                text=f"Search complete. Found {len(results)} file(s) containing the query.")
        else:
            self.status_bar.configure(
                text="Search complete. No files found containing the query.")

        self.progress_var.set(100)
        self.search_btn.configure(state=tk.NORMAL)
        self.stop_btn.configure(state=tk.DISABLED)
        self.is_searching = False
        self.save_btn.configure(state=tk.NORMAL if results else tk.DISABLED)

    def _clear_results(self):
        for item in self.result_tree.get_children():
            self.result_tree.delete(item)
        self.search_results = []
        self.selected_results.clear()
        self.count_label.configure(text="Results: 0")
        self.save_btn.configure(state=tk.DISABLED)

    def _on_tree_click(self, event):
        region = self.result_tree.identify_region(event.x, event.y)
        if region == "heading":
            col = self.result_tree.identify_column(event.x)
            if col == '#1':
                self._select_all_results()
            return
        if region in ("cell", "tree"):
            col = self.result_tree.identify_column(event.x)
            if col == '#1':
                item = self.result_tree.identify_row(event.y)
                if item:
                    self._toggle_selection(item)

    def _toggle_selection_key(self, event):
        selected = self.result_tree.selection()
        for item in selected:
            self._toggle_selection(item)

    def _toggle_selection(self, item):
        if item in self.selected_results:
            self.selected_results.discard(item)
            self.result_tree.set(item, 'checkbox', '☐')
        else:
            self.selected_results.add(item)
            self.result_tree.set(item, 'checkbox', '☑')
        self._update_save_button()

    def _on_tree_double_click(self, event):
        region = self.result_tree.identify_region(event.x, event.y)
        if region in ("cell", "tree"):
            item = self.result_tree.identify_row(event.y)
            col = self.result_tree.identify_column(event.x)
            if item and col != '#1':
                self._toggle_selection(item)

    def _select_all_results(self, event=None):
        for item in self.result_tree.get_children():
            self.selected_results.add(item)
            self.result_tree.set(item, 'checkbox', '☑')
        self._update_save_button()

    def _select_all(self, event=None):
        self._select_all_results()
        return "break"

    def _deselect_all_results(self):
        for item in self.result_tree.get_children():
            self.selected_results.discard(item)
            self.result_tree.set(item, 'checkbox', '☐')
        self._update_save_button()

    def _update_save_button(self):
        has_selection = len(self.selected_results) > 0
        has_results = len(self.search_results) > 0
        self.save_btn.configure(state=tk.NORMAL if (has_selection and has_results) else tk.DISABLED)

    def _select_output_folder(self):
        folder = filedialog.askdirectory(title="Select destination folder for saved files")
        if folder:
            self.output_folder = folder
            self.output_entry.delete(0, tk.END)
            self.output_entry.insert(0, folder)

    def _save_selected_files(self):
        if not self.selected_results:
            messagebox.showwarning("No Selection", "Please select at least one file to save.")
            return

        output_folder = self.output_entry.get().strip()
        if not output_folder:
            messagebox.showwarning("No Output Folder",
                                   "Please select a destination folder to save files.")
            return

        if not os.path.isdir(output_folder):
            try:
                os.makedirs(output_folder, exist_ok=True)
            except Exception as e:
                messagebox.showerror("Error", f"Cannot create output folder: {e}")
                return

        saved_count = 0
        errors = []

        for item_id in self.selected_results:
            values = self.result_tree.item(item_id, 'values')
            if len(values) < 3:
                continue
            source_path = values[2]

            try:
                dest_path = os.path.join(output_folder, os.path.basename(source_path))
                if os.path.exists(dest_path):
                    base, ext = os.path.splitext(dest_path)
                    counter = 1
                    while os.path.exists(f"{base}_{counter}{ext}"):
                        counter += 1
                    dest_path = f"{base}_{counter}{ext}"
                shutil.copy2(source_path, dest_path)
                saved_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(source_path)}: {e}")

        msg = f"Successfully saved {saved_count} file(s) to:\n{output_folder}"
        if errors:
            msg += f"\n\nErrors ({len(errors)}):\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                msg += f"\n... and {len(errors) - 5} more error(s)."

        self.status_bar.configure(text=f"Saved {saved_count} file(s) to {output_folder}")

        if errors:
            messagebox.showwarning("Save Completed with Errors", msg)
        else:
            messagebox.showinfo("Save Completed", msg)


def main():
    root = tk.Tk()
    app = FuzzyFileSearcherApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()