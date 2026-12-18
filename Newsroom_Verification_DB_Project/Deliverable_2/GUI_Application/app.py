# Newsroom Media Verification System - Desktop GUI (MS SQL Server + pyodbc)
import os
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from docx import Document
from docx.shared import Inches

import db_config

TABLES = [
    "Source",
    "Editor",
    "MediaItem",
    "AICheck",
    "Investigation",
    "Evidence",
    "Platform",
    "Publication",
]

SEARCH_COLUMNS = {
    "Source": "SourceName",
    "Editor": "FullName",
    "MediaItem": "Title",
    "AICheck": "ServiceName",
    "Investigation": "StepsSummary",
    "Evidence": "Description",
    "Platform": "PlatformName",
    "Publication": "CaveatNote",
}


class VerificationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Newsroom Media Verification System - Al-Masdar")
        self.root.geometry("1150x720")
        self.root.minsize(980, 620)

        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
        else:
            style.theme_use("clam")

        self.conn = None
        self.source_map = {}
        self.editor_map = {}
        self.item_map = {}
        self.platform_map = {}
        self.last_report_data = None
        self.report_canvas = None

        self._build_connection_bar()
        self._build_notebook()

    def _build_connection_bar(self):
        bar = ttk.LabelFrame(self.root, text="MS SQL Server Connection", padding=6)
        bar.pack(fill="x", padx=10, pady=(8, 4))

        ttk.Label(bar, text="Server:").pack(side="left", padx=(4, 2))
        self.server_var = tk.StringVar(value=db_config.DEFAULT_SERVER)
        server_box = ttk.Combobox(
            bar,
            textvariable=self.server_var,
            values=[r"localhost\SQLEXPRESS", r".\SQLEXPRESS", "localhost", r"(localdb)\MSSQLLocalDB"],
            width=22,
        )
        server_box.pack(side="left", padx=(0, 8))

        ttk.Label(bar, text="Database:").pack(side="left", padx=(2, 2))
        self.db_var = tk.StringVar(value=db_config.DEFAULT_DATABASE)
        ttk.Entry(bar, textvariable=self.db_var, width=22).pack(side="left", padx=(0, 8))

        self.trusted_var = tk.BooleanVar(value=db_config.USE_WINDOWS_AUTH)
        ttk.Checkbutton(
            bar, text="Windows Auth", variable=self.trusted_var, command=self._toggle_auth
        ).pack(side="left", padx=(0, 8))

        ttk.Label(bar, text="User:").pack(side="left", padx=(2, 2))
        self.user_entry = ttk.Entry(bar, width=12, state="disabled")
        self.user_entry.pack(side="left", padx=(0, 6))

        ttk.Label(bar, text="Pass:").pack(side="left", padx=(2, 2))
        self.pass_entry = ttk.Entry(bar, width=12, show="*", state="disabled")
        self.pass_entry.pack(side="left", padx=(0, 8))

        ttk.Button(bar, text="Connect", command=self.connect_db).pack(side="left", padx=(0, 8))

        self.status_label = ttk.Label(bar, text="Status: Disconnected", foreground="#8b0000")
        self.status_label.pack(side="left", padx=4)

    def _toggle_auth(self):
        state = "disabled" if self.trusted_var.get() else "normal"
        self.user_entry.config(state=state)
        self.pass_entry.config(state=state)

    def _require_connection(self):
        if self.conn is None:
            messagebox.showwarning("Not Connected", "Please connect to MS SQL Server first.")
            return False
        return True

    def connect_db(self):
        try:
            if self.conn is not None:
                self.conn.close()
            self.conn = db_config.get_connection(
                server=self.server_var.get(),
                database=self.db_var.get(),
                trusted=self.trusted_var.get(),
                user=self.user_entry.get(),
                password=self.pass_entry.get(),
            )
            self.status_label.config(text="Status: Connected", foreground="#006400")
            self.refresh_dropdowns()
            self.select_table_data()
            self.select_joined_queue()
            messagebox.showinfo("Connected", "Connected to NewsroomVerificationDB successfully.")
        except Exception as err:
            self.conn = None
            self.status_label.config(text="Status: Disconnected", foreground="#8b0000")
            messagebox.showerror("Connection Failed", str(err))

    def refresh_dropdowns(self):
        if self.conn is None:
            return
        cur = self.conn.cursor()

        cur.execute("SELECT SourceID, SourceName, SourceType FROM Source ORDER BY SourceID")
        rows = cur.fetchall()
        self.source_map = {f"{r[0]} - {r[1]} ({r[2]})": r[0] for r in rows}
        self.mi_source_cb["values"] = list(self.source_map.keys())

        cur.execute("SELECT EditorID, FullName, Role FROM Editor ORDER BY EditorID")
        rows = cur.fetchall()
        self.editor_map = {f"{r[0]} - {r[1]} ({r[2]})": (r[0], r[2]) for r in rows}
        self.upd_editor_cb["values"] = list(self.editor_map.keys())

        cur.execute("SELECT ItemID, Title, VerificationStatus FROM MediaItem ORDER BY ItemID DESC")
        rows = cur.fetchall()
        self.item_map = {f"{r[0]} - {r[1]} [{r[2]}]": r[0] for r in rows}
        item_labels = list(self.item_map.keys())
        self.pub_item_cb["values"] = item_labels
        self.upd_item_cb["values"] = item_labels

        cur.execute("SELECT PlatformID, PlatformName FROM Platform ORDER BY PlatformID")
        rows = cur.fetchall()
        self.platform_map = {f"{r[0]} - {r[1]}": r[0] for r in rows}
        self.pub_plat_cb["values"] = list(self.platform_map.keys())

    def _build_notebook(self):
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=10, pady=(4, 10))

        self.tab_browse = ttk.Frame(self.nb, padding=8)
        self.tab_joins = ttk.Frame(self.nb, padding=8)
        self.tab_insert = ttk.Frame(self.nb, padding=8)
        self.tab_ud = ttk.Frame(self.nb, padding=8)
        self.tab_report = ttk.Frame(self.nb, padding=8)

        self.nb.add(self.tab_browse, text="Browse Tables")
        self.nb.add(self.tab_joins, text="Verification Queue (Joins)")
        self.nb.add(self.tab_insert, text="Add Records")
        self.nb.add(self.tab_ud, text="Update & Delete")
        self.nb.add(self.tab_report, text="Report Generator (Bonus)")

        self._build_browse_tab()
        self._build_joins_tab()
        self._build_insert_tab()
        self._build_ud_tab()
        self._build_report_tab()

    def _make_treeview(self, parent):
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, pady=(6, 0))
        tree = ttk.Treeview(frame, show="headings")
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        return tree

    def _populate_tree(self, tree, columns, rows):
        tree.delete(*tree.get_children())
        tree["columns"] = columns
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=130, anchor="w")
        for row in rows:
            vals = ["" if v is None else str(v) for v in row]
            tree.insert("", "end", values=vals)

    # TAB 1: Single-table SELECT
    def _build_browse_tab(self):
        ctrl = ttk.Frame(self.tab_browse)
        ctrl.pack(fill="x")

        ttk.Label(ctrl, text="Select Table:").pack(side="left", padx=(0, 4))
        self.table_var = tk.StringVar(value="MediaItem")
        ttk.Combobox(
            ctrl, textvariable=self.table_var, values=TABLES, state="readonly", width=18
        ).pack(side="left", padx=(0, 10))

        ttk.Label(ctrl, text="Search Keyword:").pack(side="left", padx=(0, 4))
        self.search_var = tk.StringVar()
        ttk.Entry(ctrl, textvariable=self.search_var, width=26).pack(side="left", padx=(0, 8))

        ttk.Button(ctrl, text="Load Data", command=self.select_table_data).pack(side="left")
        self.browse_tree = self._make_treeview(self.tab_browse)

    def select_table_data(self):
        if not self._require_connection():
            return
        table = self.table_var.get()
        if table not in TABLES:
            return
        keyword = self.search_var.get().strip()
        cur = self.conn.cursor()
        try:
            if keyword:
                col = SEARCH_COLUMNS[table]
                query = f"SELECT * FROM {table} WHERE {col} LIKE ?"
                cur.execute(query, (f"%{keyword}%",))
            else:
                cur.execute(f"SELECT * FROM {table}")
            cols = [d[0] for d in cur.description]
            rows = cur.fetchall()
            self._populate_tree(self.browse_tree, cols, rows)
        except Exception as err:
            messagebox.showerror("Query Error", str(err))

    # TAB 2: Multi-table JOIN SELECT
    def _build_joins_tab(self):
        ctrl = ttk.Frame(self.tab_joins)
        ctrl.pack(fill="x")

        ttk.Label(ctrl, text="View:").pack(side="left", padx=(0, 4))
        self.join_view_var = tk.StringVar(value="Verification Queue (4-Table Join)")
        ttk.Combobox(
            ctrl,
            textvariable=self.join_view_var,
            values=[
                "Verification Queue (4-Table Join)",
                "Published Items Across Platforms (4-Table Join)",
            ],
            state="readonly",
            width=42,
        ).pack(side="left", padx=(0, 10))

        ttk.Label(ctrl, text="Priority:").pack(side="left", padx=(0, 4))
        self.prio_filter_var = tk.StringVar(value="All")
        ttk.Combobox(
            ctrl,
            textvariable=self.prio_filter_var,
            values=["All", "Breaking", "Normal"],
            state="readonly",
            width=12,
        ).pack(side="left", padx=(0, 10))

        ttk.Button(ctrl, text="Run Join Query", command=self.select_joined_queue).pack(side="left")
        self.join_tree = self._make_treeview(self.tab_joins)

    def select_joined_queue(self):
        if not self._require_connection():
            return
        cur = self.conn.cursor()
        view = self.join_view_var.get()
        prio = self.prio_filter_var.get()
        try:
            if view.startswith("Verification Queue"):
                sql = """
                    SELECT
                        m.ItemID,
                        m.Title,
                        m.Priority,
                        s.SourceName,
                        s.SourceType,
                        m.VerificationStatus,
                        ISNULL(e.FullName, 'Not Assigned') AS DecidedBy,
                        MAX(a.FakeScore) AS MaxAIScore
                    FROM MediaItem m
                    INNER JOIN Source s ON m.SourceID = s.SourceID
                    LEFT JOIN Editor e ON m.DecidedByEditorID = e.EditorID
                    LEFT JOIN AICheck a ON m.ItemID = a.ItemID
                """
                params = []
                if prio != "All":
                    sql += " WHERE m.Priority = ?"
                    params.append(prio)
                sql += """
                    GROUP BY m.ItemID, m.Title, m.Priority, s.SourceName,
                             s.SourceType, m.VerificationStatus, e.FullName
                    ORDER BY m.Priority ASC, m.ItemID DESC
                """
                cur.execute(sql, params)
            else:
                sql = """
                    SELECT
                        p.ItemID,
                        m.Title,
                        m.Priority,
                        pl.PlatformName,
                        e.FullName AS DecidedBy,
                        p.PublishedAt,
                        CASE WHEN p.IsWithdrawn = 1 THEN 'Withdrawn' ELSE 'Live' END AS State,
                        p.CaveatNote
                    FROM Publication p
                    INNER JOIN MediaItem m ON p.ItemID = m.ItemID
                    INNER JOIN Platform pl ON p.PlatformID = pl.PlatformID
                    INNER JOIN Editor e ON m.DecidedByEditorID = e.EditorID
                """
                params = []
                if prio != "All":
                    sql += " WHERE m.Priority = ?"
                    params.append(prio)
                sql += " ORDER BY p.PublishedAt DESC"
                cur.execute(sql, params)

            cols = [d[0] for d in cur.description]
            rows = cur.fetchall()
            self._populate_tree(self.join_tree, cols, rows)
        except Exception as err:
            messagebox.showerror("Join Query Error", str(err))

    # TAB 3: INSERT Statements (on 3 tables: Source, MediaItem, Publication)
    def _build_insert_tab(self):
        container = ttk.Frame(self.tab_insert)
        container.pack(fill="both", expand=True)

        # Form A: Insert Source
        f_src = ttk.LabelFrame(container, text="Insert 1: Add New Source (Source Table)", padding=10)
        f_src.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))

        ttk.Label(f_src, text="Source Name:").grid(row=0, column=0, sticky="w", pady=4)
        self.src_name_e = ttk.Entry(f_src, width=30)
        self.src_name_e.grid(row=0, column=1, pady=4, padx=6)

        ttk.Label(f_src, text="Source Type:").grid(row=1, column=0, sticky="w", pady=4)
        self.src_type_cb = ttk.Combobox(
            f_src, values=["Reporter", "Agency", "Public"], state="readonly", width=27
        )
        self.src_type_cb.current(2)
        self.src_type_cb.grid(row=1, column=1, pady=4, padx=6)

        self.src_anon_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f_src,
            text="Anonymous Source (phone set to NULL)",
            variable=self.src_anon_var,
            command=self._toggle_anon_phone,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=4)

        ttk.Label(f_src, text="Contact Phone:").grid(row=3, column=0, sticky="w", pady=4)
        self.src_phone_e = ttk.Entry(f_src, width=30)
        self.src_phone_e.grid(row=3, column=1, pady=4, padx=6)

        ttk.Button(f_src, text="Add Source", command=self.insert_source).grid(
            row=4, column=0, columnspan=2, pady=(10, 2)
        )

        # Form B: Insert MediaItem
        f_mi = ttk.LabelFrame(container, text="Insert 2: Submit Media Item (MediaItem Table)", padding=10)
        f_mi.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))

        ttk.Label(f_mi, text="Title:").grid(row=0, column=0, sticky="w", pady=4)
        self.mi_title_e = ttk.Entry(f_mi, width=34)
        self.mi_title_e.grid(row=0, column=1, pady=4, padx=6)

        ttk.Label(f_mi, text="Media Type:").grid(row=1, column=0, sticky="w", pady=4)
        self.mi_type_cb = ttk.Combobox(
            f_mi, values=["Video", "Photo", "Audio"], state="readonly", width=31
        )
        self.mi_type_cb.current(0)
        self.mi_type_cb.grid(row=1, column=1, pady=4, padx=6)

        ttk.Label(f_mi, text="Priority:").grid(row=2, column=0, sticky="w", pady=4)
        self.mi_prio_cb = ttk.Combobox(
            f_mi, values=["Normal", "Breaking"], state="readonly", width=31
        )
        self.mi_prio_cb.current(0)
        self.mi_prio_cb.grid(row=2, column=1, pady=4, padx=6)

        ttk.Label(f_mi, text="Source:").grid(row=3, column=0, sticky="w", pady=4)
        self.mi_source_cb = ttk.Combobox(f_mi, state="readonly", width=31)
        self.mi_source_cb.grid(row=3, column=1, pady=4, padx=6)

        ttk.Label(f_mi, text="Capture Location:").grid(row=4, column=0, sticky="w", pady=4)
        self.mi_loc_e = ttk.Entry(f_mi, width=34)
        self.mi_loc_e.grid(row=4, column=1, pady=4, padx=6)

        ttk.Label(f_mi, text="Credential Status:").grid(row=5, column=0, sticky="w", pady=4)
        self.mi_cred_cb = ttk.Combobox(
            f_mi, values=["Valid", "Edited", "Invalid", "None"], state="readonly", width=31
        )
        self.mi_cred_cb.current(3)
        self.mi_cred_cb.grid(row=5, column=1, pady=4, padx=6)

        ttk.Button(f_mi, text="Submit Media Item", command=self.insert_media_item).grid(
            row=6, column=0, columnspan=2, pady=(10, 2)
        )

        # Form C: Insert Publication
        f_pub = ttk.LabelFrame(container, text="Insert 3: Publish Verified Item (Publication Table)", padding=10)
        f_pub.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))

        ttk.Label(f_pub, text="Media Item:").grid(row=0, column=0, sticky="w", pady=4)
        self.pub_item_cb = ttk.Combobox(f_pub, state="readonly", width=44)
        self.pub_item_cb.grid(row=0, column=1, padx=6, pady=4)

        ttk.Label(f_pub, text="Platform:").grid(row=0, column=2, sticky="w", padx=(12, 0))
        self.pub_plat_cb = ttk.Combobox(f_pub, state="readonly", width=22)
        self.pub_plat_cb.grid(row=0, column=3, padx=6, pady=4)

        ttk.Label(f_pub, text="Caveat Note (optional):").grid(row=1, column=0, sticky="w", pady=4)
        self.pub_note_e = ttk.Entry(f_pub, width=76)
        self.pub_note_e.grid(row=1, column=1, columnspan=3, sticky="w", padx=6, pady=4)

        ttk.Button(f_pub, text="Publish Item", command=self.insert_publication).grid(
            row=2, column=0, columnspan=4, pady=(8, 2)
        )

        container.columnconfigure(0, weight=1)
        container.columnconfigure(1, weight=1)

    def _toggle_anon_phone(self):
        if self.src_anon_var.get():
            self.src_phone_e.delete(0, "end")
            self.src_phone_e.config(state="disabled")
        else:
            self.src_phone_e.config(state="normal")

    def insert_source(self):
        if not self._require_connection():
            return
        name = self.src_name_e.get().strip()
        stype = self.src_type_cb.get()
        is_anon = 1 if self.src_anon_var.get() else 0
        phone = None if is_anon == 1 else self.src_phone_e.get().strip()

        if not name:
            messagebox.showwarning("Input Required", "Source name is required.")
            return
        if is_anon == 0 and not phone:
            messagebox.showwarning("Input Required", "Contact phone is required for non-anonymous sources.")
            return
        try:
            cur = self.conn.cursor()
            cur.execute(
                "INSERT INTO Source (SourceName, SourceType, ContactPhone, IsAnonymous) VALUES (?, ?, ?, ?)",
                (name, stype, phone, is_anon),
            )
            self.conn.commit()
            self.src_name_e.delete(0, "end")
            self.src_phone_e.delete(0, "end")
            self.refresh_dropdowns()
            messagebox.showinfo("Success", f"Source '{name}' inserted successfully.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Insert Error", str(err))

    def insert_media_item(self):
        if not self._require_connection():
            return
        title = self.mi_title_e.get().strip()
        src_key = self.mi_source_cb.get()
        if not title or src_key not in self.source_map:
            messagebox.showwarning("Input Required", "Please provide a title and select a source.")
            return
        try:
            cur = self.conn.cursor()
            cur.execute(
                """
                INSERT INTO MediaItem
                    (Title, MediaType, Priority, CaptureLocation, CredentialStatus, SourceID)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    title,
                    self.mi_type_cb.get(),
                    self.mi_prio_cb.get(),
                    self.mi_loc_e.get().strip() or None,
                    self.mi_cred_cb.get(),
                    self.source_map[src_key],
                ),
            )
            self.conn.commit()
            self.mi_title_e.delete(0, "end")
            self.mi_loc_e.delete(0, "end")
            self.refresh_dropdowns()
            messagebox.showinfo("Success", f"Media item '{title}' submitted as Pending.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Insert Error", str(err))

    def insert_publication(self):
        if not self._require_connection():
            return
        ikey = self.pub_item_cb.get()
        pkey = self.pub_plat_cb.get()
        if ikey not in self.item_map or pkey not in self.platform_map:
            messagebox.showwarning("Input Required", "Please select both a media item and a platform.")
            return
        item_id = self.item_map[ikey]
        plat_id = self.platform_map[pkey]
        note = self.pub_note_e.get().strip() or None
        try:
            cur = self.conn.cursor()
            cur.execute("SELECT VerificationStatus FROM MediaItem WHERE ItemID = ?", (item_id,))
            status = cur.fetchone()[0]
            if status not in ("Verified", "Verified with Caveats"):
                messagebox.showwarning(
                    "Business Rule",
                    f"Only Verified items can be published. Current status is '{status}'.",
                )
                return
            if status == "Verified with Caveats" and not note:
                messagebox.showwarning(
                    "Business Rule",
                    "Items with status 'Verified with Caveats' require a caveat note when published.",
                )
                return
            cur.execute(
                "INSERT INTO Publication (ItemID, PlatformID, CaveatNote, IsWithdrawn) VALUES (?, ?, ?, 0)",
                (item_id, plat_id, note),
            )
            self.conn.commit()
            self.pub_note_e.delete(0, "end")
            messagebox.showinfo("Success", "Publication record added.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Insert Error", str(err))

    # TAB 4: UPDATE (2 tables) & DELETE (2+ tables) with conditions
    def _build_ud_tab(self):
        container = ttk.Frame(self.tab_ud)
        container.pack(fill="both", expand=True)

        # Update 1: MediaItem decision
        u1 = ttk.LabelFrame(container, text="Update 1: Record Verification Decision (MediaItem)", padding=10)
        u1.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=(0, 10))

        ttk.Label(u1, text="Media Item:").grid(row=0, column=0, sticky="w", pady=4)
        self.upd_item_cb = ttk.Combobox(u1, state="readonly", width=36)
        self.upd_item_cb.grid(row=0, column=1, padx=6, pady=4)

        ttk.Label(u1, text="New Status:").grid(row=1, column=0, sticky="w", pady=4)
        self.upd_status_cb = ttk.Combobox(
            u1,
            values=["Verified", "Verified with Caveats", "Unverifiable", "Fake"],
            state="readonly",
            width=36,
        )
        self.upd_status_cb.current(0)
        self.upd_status_cb.grid(row=1, column=1, padx=6, pady=4)

        ttk.Label(u1, text="Deciding Editor:").grid(row=2, column=0, sticky="w", pady=4)
        self.upd_editor_cb = ttk.Combobox(u1, state="readonly", width=36)
        self.upd_editor_cb.grid(row=2, column=1, padx=6, pady=4)

        ttk.Button(u1, text="Update Decision", command=self.update_item_decision).grid(
            row=3, column=0, columnspan=2, pady=(10, 2)
        )

        # Update 2: Publication withdrawal / caveat
        u2 = ttk.LabelFrame(container, text="Update 2: Withdraw All Publications for Item (Publication)", padding=10)
        u2.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=(0, 10))

        ttk.Label(u2, text="Item ID (WHERE ItemID = ?):").grid(row=0, column=0, sticky="w", pady=4)
        self.wd_itemid_e = ttk.Entry(u2, width=18)
        self.wd_itemid_e.grid(row=0, column=1, sticky="w", padx=6, pady=4)

        ttk.Label(u2, text="Action:").grid(row=1, column=0, sticky="w", pady=4)
        self.wd_action_cb = ttk.Combobox(
            u2, values=["Withdraw (IsWithdrawn = 1)", "Restore (IsWithdrawn = 0)"], state="readonly", width=26
        )
        self.wd_action_cb.current(0)
        self.wd_action_cb.grid(row=1, column=1, sticky="w", padx=6, pady=4)

        ttk.Button(u2, text="Update Publication Status", command=self.update_publication_withdrawal).grid(
            row=3, column=0, columnspan=2, pady=(10, 2)
        )

        # Delete 1: Publication (WHERE ItemID = ? AND PlatformID = ?)
        d1 = ttk.LabelFrame(container, text="Delete 1: Remove Publication Record (Publication)", padding=10)
        d1.grid(row=1, column=0, sticky="nsew", padx=(0, 8))

        ttk.Label(d1, text="Item ID:").grid(row=0, column=0, sticky="w", pady=4)
        self.del_pub_item_e = ttk.Entry(d1, width=18)
        self.del_pub_item_e.grid(row=0, column=1, sticky="w", padx=6, pady=4)

        ttk.Label(d1, text="Platform ID:").grid(row=1, column=0, sticky="w", pady=4)
        self.del_pub_plat_e = ttk.Entry(d1, width=18)
        self.del_pub_plat_e.grid(row=1, column=1, sticky="w", padx=6, pady=4)

        ttk.Button(d1, text="Delete Publication", command=self.delete_publication).grid(
            row=2, column=0, columnspan=2, pady=(10, 2)
        )

        # Delete 2: Investigation (WHERE InvestigationID = ?)
        d2 = ttk.LabelFrame(container, text="Delete 2: Remove Investigation Record (Investigation)", padding=10)
        d2.grid(row=1, column=1, sticky="nsew", padx=(8, 0))

        ttk.Label(d2, text="Investigation ID:").grid(row=0, column=0, sticky="w", pady=4)
        self.del_inv_id_e = ttk.Entry(d2, width=18)
        self.del_inv_id_e.grid(row=0, column=1, sticky="w", padx=6, pady=4)

        ttk.Button(d2, text="Delete Investigation", command=self.delete_investigation).grid(
            row=2, column=0, columnspan=2, pady=(10, 2)
        )

        container.columnconfigure(0, weight=1)
        container.columnconfigure(1, weight=1)

    def update_item_decision(self):
        if not self._require_connection():
            return
        ikey = self.upd_item_cb.get()
        ekey = self.upd_editor_cb.get()
        if ikey not in self.item_map or ekey not in self.editor_map:
            messagebox.showwarning("Input Required", "Select both a media item and an editor.")
            return
        item_id = self.item_map[ikey]
        editor_id, editor_role = self.editor_map[ekey]
        new_status = self.upd_status_cb.get()
        try:
            cur = self.conn.cursor()
            cur.execute("SELECT MAX(FakeScore) FROM AICheck WHERE ItemID = ?", (item_id,))
            max_score = cur.fetchone()[0]
            if max_score is not None and float(max_score) > 70.0 and editor_role != "Senior Editor":
                messagebox.showwarning(
                    "Business Rule",
                    f"This item has an AI score of {max_score}%. Only a Senior Editor can decide on it.",
                )
                return

            cur.execute(
                """
                UPDATE MediaItem
                SET VerificationStatus = ?, DecidedByEditorID = ?, DecisionTime = GETDATE()
                WHERE ItemID = ?
                """,
                (new_status, editor_id, item_id),
            )
            if new_status == "Fake":
                cur.execute("UPDATE Publication SET IsWithdrawn = 1 WHERE ItemID = ?", (item_id,))
            self.conn.commit()
            self.refresh_dropdowns()
            messagebox.showinfo("Updated", f"Item {item_id} updated to '{new_status}'.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Update Error", str(err))

    def update_publication_withdrawal(self):
        if not self._require_connection():
            return
        raw_id = self.wd_itemid_e.get().strip()
        if not raw_id.isdigit():
            messagebox.showwarning("Invalid ID", "Please enter a valid numeric Item ID.")
            return
        flag = 1 if self.wd_action_cb.get().startswith("Withdraw") else 0
        try:
            cur = self.conn.cursor()
            cur.execute(
                "UPDATE Publication SET IsWithdrawn = ? WHERE ItemID = ?",
                (flag, int(raw_id)),
            )
            affected = cur.rowcount
            self.conn.commit()
            messagebox.showinfo("Updated", f"Updated {affected} publication row(s) for Item {raw_id}.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Update Error", str(err))

    def delete_publication(self):
        if not self._require_connection():
            return
        iid = self.del_pub_item_e.get().strip()
        pid = self.del_pub_plat_e.get().strip()
        if not iid.isdigit() or not pid.isdigit():
            messagebox.showwarning("Invalid Input", "Enter numeric Item ID and Platform ID.")
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete publication (Item {iid}, Platform {pid})?"):
            return
        try:
            cur = self.conn.cursor()
            cur.execute(
                "DELETE FROM Publication WHERE ItemID = ? AND PlatformID = ?",
                (int(iid), int(pid)),
            )
            affected = cur.rowcount
            self.conn.commit()
            messagebox.showinfo("Deleted", f"Deleted {affected} row(s) from Publication.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Delete Error", str(err))

    def delete_investigation(self):
        if not self._require_connection():
            return
        inv_id = self.del_inv_id_e.get().strip()
        if not inv_id.isdigit():
            messagebox.showwarning("Invalid Input", "Enter a numeric Investigation ID.")
            return
        if not messagebox.askyesno("Confirm Delete", f"Delete Investigation ID {inv_id}?"):
            return
        try:
            cur = self.conn.cursor()
            cur.execute("DELETE FROM Investigation WHERE InvestigationID = ?", (int(inv_id),))
            affected = cur.rowcount
            self.conn.commit()
            messagebox.showinfo("Deleted", f"Deleted {affected} row(s) from Investigation.")
        except Exception as err:
            self.conn.rollback()
            messagebox.showerror("Delete Error", str(err))

    # TAB 5: Bonus Report Generator
    def _build_report_tab(self):
        top = ttk.Frame(self.tab_report)
        top.pack(fill="x", pady=(0, 6))
        ttk.Button(top, text="Generate Summary Report", command=self.generate_summary_report).pack(
            side="left", padx=(0, 8)
        )
        ttk.Button(top, text="Export Report (.docx)", command=self.export_report_docx).pack(side="left")

        self.kpi_label = ttk.Label(
            self.tab_report,
            text="Click 'Generate Summary Report' after connecting to view live verification statistics.",
            font=("Segoe UI", 10, "bold"),
        )
        self.kpi_label.pack(anchor="w", pady=(4, 6))

        body = ttk.Frame(self.tab_report)
        body.pack(fill="both", expand=True)

        left = ttk.LabelFrame(body, text="AI Disagreement Items (Spread >= 35%)", padding=6)
        left.pack(side="left", fill="both", expand=True, padx=(0, 6))
        self.report_tree = self._make_treeview(left)

        self.chart_frame = ttk.LabelFrame(body, text="Verified vs Fake by Source Type", padding=6)
        self.chart_frame.pack(side="left", fill="both", expand=True, padx=(6, 0))

    def generate_summary_report(self):
        if not self._require_connection():
            return
        cur = self.conn.cursor()
        try:
            cur.execute("""
                SELECT
                    COUNT(*) AS TotalItems,
                    SUM(CASE WHEN VerificationStatus IN ('Verified', 'Verified with Caveats') THEN 1 ELSE 0 END),
                    SUM(CASE WHEN VerificationStatus = 'Fake' THEN 1 ELSE 0 END),
                    AVG(CASE WHEN Priority = 'Breaking' AND VerificationStatus <> 'Pending'
                             THEN 1.0 * DATEDIFF(MINUTE, ReceivedAt, DecisionTime) END)
                FROM MediaItem
            """)
            total, verified, fake, avg_brk = cur.fetchone()
            fake_pct = (100.0 * (fake or 0) / total) if total else 0.0
            avg_brk_txt = f"{avg_brk:.1f} min" if avg_brk is not None else "N/A"

            cur.execute("SELECT COUNT(*) FROM Publication WHERE IsWithdrawn = 1")
            withdrawn = cur.fetchone()[0]

            summary_text = (
                f"Total Items: {total}   |   Verified: {verified}   |   "
                f"Fake: {fake} ({fake_pct:.1f}%)   |   Avg Breaking Turnaround: {avg_brk_txt}   |   "
                f"Withdrawn Publications: {withdrawn}"
            )
            self.kpi_label.config(text=summary_text)

            cur.execute("""
                SELECT
                    s.SourceType,
                    SUM(CASE WHEN m.VerificationStatus IN ('Verified', 'Verified with Caveats') THEN 1 ELSE 0 END) AS VerifiedCnt,
                    SUM(CASE WHEN m.VerificationStatus = 'Fake' THEN 1 ELSE 0 END) AS FakeCnt,
                    COUNT(m.ItemID) AS TotalCnt
                FROM Source s
                INNER JOIN MediaItem m ON s.SourceID = m.SourceID
                GROUP BY s.SourceType
                ORDER BY s.SourceType
            """)
            by_type = cur.fetchall()

            cur.execute("""
                SELECT m.ItemID, m.Title, m.VerificationStatus, d.MinScore, d.MaxScore, d.Spread
                FROM MediaItem m
                INNER JOIN (
                    SELECT ItemID, MIN(FakeScore) AS MinScore, MAX(FakeScore) AS MaxScore,
                           MAX(FakeScore) - MIN(FakeScore) AS Spread
                    FROM AICheck
                    GROUP BY ItemID
                ) d ON m.ItemID = d.ItemID
                WHERE d.Spread >= 35.0
                ORDER BY d.Spread DESC
            """)
            disagree = cur.fetchall()
            self._populate_tree(
                self.report_tree,
                ["ItemID", "Title", "Status", "MinScore", "MaxScore", "Spread"],
                disagree,
            )

            # Render matplotlib grouped bar chart
            if self.report_canvas is not None:
                self.report_canvas.get_tk_widget().destroy()

            fig = Figure(figsize=(5.0, 3.6), dpi=100)
            ax = fig.add_subplot(111)
            labels = [r[0] for r in by_type]
            v_vals = [int(r[1]) for r in by_type]
            f_vals = [int(r[2]) for r in by_type]
            x = list(range(len(labels)))
            w = 0.35
            ax.bar([i - w / 2 for i in x], v_vals, width=w, label="Verified", color="#3b7ddd")
            ax.bar([i + w / 2 for i in x], f_vals, width=w, label="Fake", color="#d9534f")
            ax.set_xticks(x)
            ax.set_xticklabels(labels)
            ax.set_ylabel("Number of Items")
            ax.set_title("Verification Outcome by Source Type")
            ax.legend()
            fig.tight_layout()

            self.report_canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
            self.report_canvas.draw()
            self.report_canvas.get_tk_widget().pack(fill="both", expand=True)

            self.last_report_data = {
                "summary": summary_text,
                "by_type": by_type,
                "disagree": disagree,
                "fig": fig,
            }
        except Exception as err:
            messagebox.showerror("Report Error", str(err))

    def export_report_docx(self):
        if self.last_report_data is None:
            messagebox.showwarning("No Report", "Please generate the report first.")
            return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
            initialfile="Verification_Summary_Report.docx",
        )
        if not save_path:
            return
        try:
            doc = Document()
            doc.add_heading("Al-Masdar Newsroom - Media Verification Report", level=1)
            doc.add_paragraph(f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            doc.add_heading("Key Performance Summary", level=2)
            doc.add_paragraph(self.last_report_data["summary"])

            doc.add_heading("Breakdown by Source Type", level=2)
            tbl = doc.add_table(rows=1, cols=4)
            tbl.style = "Table Grid"
            for i, h in enumerate(["Source Type", "Verified", "Fake", "Total"]):
                tbl.rows[0].cells[i].text = h
            for row in self.last_report_data["by_type"]:
                cells = tbl.add_row().cells
                for i in range(4):
                    cells[i].text = str(row[i])

            chart_tmp = os.path.join(os.path.dirname(save_path), "_tmp_report_chart.png")
            self.last_report_data["fig"].savefig(chart_tmp, dpi=150)
            doc.add_picture(chart_tmp, width=Inches(5.5))
            if os.path.exists(chart_tmp):
                os.remove(chart_tmp)

            doc.add_heading("AI Service Disagreement Cases (Spread >= 35%)", level=2)
            t2 = doc.add_table(rows=1, cols=6)
            t2.style = "Table Grid"
            for i, h in enumerate(["ItemID", "Title", "Status", "MinScore", "MaxScore", "Spread"]):
                t2.rows[0].cells[i].text = h
            for row in self.last_report_data["disagree"]:
                cells = t2.add_row().cells
                for i in range(6):
                    cells[i].text = str(row[i])

            doc.save(save_path)
            messagebox.showinfo("Exported", f"Report saved to:\n{save_path}")
        except Exception as err:
            messagebox.showerror("Export Error", str(err))


if __name__ == "__main__":
    root = tk.Tk()
    app = VerificationApp(root)
    root.mainloop()
