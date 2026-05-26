# Copyright (c) 2026 Angela
# Licensed under the MIT License

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from xml.dom import minidom
from xml.etree.ElementTree import Element, SubElement, tostring
import os
import re
from datetime import date

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Characters that exist in amino-acid sequences but NEVER in nucleotide
# sequences according to IUPAC (used for auto-detection).
NUCLEOTIDE_CHARS = set('ACGTURYSWKMBDHVNI')  # I = inosine, valid in nucleotide sequences

NUCLEOTIDE_FEATURE_KEYS = [
    "modified_base", "variation", "misc_difference", "misc_feature",
    "CDS", "exon", "intron", "mRNA", "promoter", "RBS",
    "polyA_signal", "sig_peptide", "mat_peptide", "rep_origin",
    "protein_bind", "primer_bind", "stem_loop", "repeat_region",
    "regulatory", "5'UTR", "3'UTR", "source"
]

AMINO_ACID_FEATURE_KEYS = [
    "MOD_RES", "SITE", "UNSURE", "VARIANT", "misc_feature",
    "CHAIN", "PEPTIDE", "PROPEP", "SIGNAL", "TRANSIT",
    "DOMAIN", "REGION", "REPEAT", "MOTIF", "BINDING",
    "METAL", "DISULFID", "CROSSLNK", "CARBOHYD", "LIPID",
    "DNA_BIND", "NP_BIND", "ZN_FING", "NON_STD", "NON_TER",
    "MUTAGEN", "VAR_SEQ", "source"
]

MOD_BASE_ABBREVS = [
    "ac4c", "chm5u", "cm", "cmnm5s2u", "cmnm5u", "dhu", "fm",
    "gal q", "gm", "i", "i6a", "m1a", "m1f", "m1g", "m1i",
    "m22g", "m2a", "m2g", "m3c", "m4c", "m5c", "m6a", "m7g",
    "mam5u", "mam5s2u", "man q", "mcm5s2u", "mcm5u", "mo5u",
    "ms2i6a", "ms2t6a", "mt6a", "mv", "o5u", "osyw", "p",
    "q", "s2c", "s2t", "s2u", "s4u", "m5u", "t6a", "tm",
    "um", "yw", "x", "OTHER"
]

# ST.26 valid mol_type values for RNA (non-synthetic)
RNA_MOL_TYPES = [
    "genomic RNA", "mRNA", "tRNA", "rRNA",
    "transcribed RNA", "viral cRNA", "unassigned RNA"
]

# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

def detect_mol_type(sequence):
    """
    Auto-detect molecule type from sequence string.
    Uses the IUPAC nucleotide character set for reliable discrimination.
    Any letter outside the nucleotide set implies an amino-acid sequence.
    """
    if not sequence:
        return "DNA"
    seq = str(sequence).strip().upper()
    seq_chars = set(re.sub(r'[^A-Z]', '', seq))
    if not seq_chars:
        return "DNA"
    # If any character falls outside the standard nucleotide alphabet → AA
    if seq_chars - NUCLEOTIDE_CHARS:
        return "AA"
    if 'U' in seq_chars:
        return "RNA"
    return "DNA"


def get_mol_type_value(mol_type, organism=None):
    """
    Return the correct mol_type qualifier value per ST.26.

    Rules:
    - AA always → "protein"
    - synthetic construct:  DNA → "other DNA",  RNA → "other RNA"
    - natural DNA → "genomic DNA"
    - natural RNA: the caller should supply the full RNA mol_type directly
      (mRNA, tRNA, rRNA, genomic RNA, …). If mol_type is just "RNA" we
      return "genomic RNA" as a safe default but this should be overridden
      by the user via the Molecule Type column.
    """
    mol = str(mol_type).strip().upper()
    if mol == "AA":
        return "protein"

    is_synthetic = bool(organism and 'synthetic' in str(organism).lower())

    # If the user already provided a full ST.26 mol_type value, honour it
    # (e.g. "mRNA", "tRNA", "other DNA" written directly into the cell)
    full_values = {
        "GENOMIC DNA", "GENOMIC RNA", "MRNA", "TRNA", "RRNA",
        "OTHER RNA", "OTHER DNA", "TRANSCRIBED RNA",
        "VIRAL CRNA", "UNASSIGNED DNA", "UNASSIGNED RNA", "PROTEIN"
    }
    if mol in full_values:
        return str(mol_type).strip()  # preserve original casing
    mol_upper = str(mol_type).strip()
    if mol_upper.upper() in full_values:
        return mol_upper

    # Simple DNA / RNA tokens
    if mol == "RNA":
        return "other RNA" if is_synthetic else "genomic RNA"
    # Default: DNA
    return "other DNA" if is_synthetic else "genomic DNA"


def parse_modified_bases(positions_str, values_str, notes_str):
    """Parse the legacy Modified Base Position/Value/Note columns."""
    features = []
    if not positions_str:
        return features
    positions = str(positions_str).split(';')
    values = str(values_str).split(';') if values_str else []
    notes = str(notes_str).split(';') if notes_str else []
    for i, pos in enumerate(positions):
        pos = pos.strip()
        if not pos:
            continue
        value = values[i].strip() if i < len(values) else ''
        note = notes[i].strip() if i < len(notes) else ''
        qualifiers = [('mod_base', value)]
        if value.upper() == 'OTHER' and note:
            qualifiers.append(('note', note))
        features.append({
            'feature_key': 'modified_base',
            'location': pos,
            'qualifiers': qualifiers
        })
    return features


def parse_features_column(features_str):
    """Parse the freeform Features column (feature_key|loc|qualifiers || …)."""
    features = []
    if not features_str or not str(features_str).strip():
        return features
    raw = str(features_str).strip()
    feature_parts = raw.split('||')
    for part in feature_parts:
        part = part.strip()
        if not part:
            continue
        fields = part.split('|')
        if len(fields) < 2:
            continue
        feature_key = fields[0].strip()
        location = fields[1].strip()
        qualifiers = []
        if len(fields) >= 3:
            qual_str = fields[2].strip()
            qual_pairs = qual_str.split(';')
            for qp in qual_pairs:
                qp = qp.strip()
                if not qp:
                    continue
                if '=' in qp:
                    qname, qvalue = qp.split('=', 1)
                    qualifiers.append((qname.strip(), qvalue.strip()))
                else:
                    qualifiers.append((qp.strip(), ''))
        if feature_key and location:
            features.append({
                'feature_key': feature_key,
                'location': location,
                'qualifiers': qualifiers
            })
    return features


# ---------------------------------------------------------------------------
# AddFeatureDialog
# ---------------------------------------------------------------------------

class AddFeatureDialog(tk.Toplevel):
    def __init__(self, parent, mol_type="DNA", feature=None):
        super().__init__(parent)
        self.title("编辑Feature" if feature else "添加Feature")
        self.geometry("500x400")
        self.resizable(False, False)
        self.result = None
        self.mol_type = mol_type
        self.qualifier_rows = []
        self.transient(parent)
        self.grab_set()

        pad = {"padx": 5, "pady": 3}

        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill="x")

        ttk.Label(top_frame, text="Feature Key:").grid(row=0, column=0, sticky="e", **pad)
        self.key_var = tk.StringVar()
        feature_keys = NUCLEOTIDE_FEATURE_KEYS if mol_type != "AA" else AMINO_ACID_FEATURE_KEYS
        self.key_combo = ttk.Combobox(top_frame, textvariable=self.key_var,
                                      values=feature_keys, width=30)
        self.key_combo.grid(row=0, column=1, **pad)
        self.key_combo.bind('<<ComboboxSelected>>', self._on_key_change)

        ttk.Label(top_frame, text="Location:").grid(row=1, column=0, sticky="e", **pad)
        self.loc_var = tk.StringVar()
        ttk.Entry(top_frame, textvariable=self.loc_var, width=32).grid(row=1, column=1, **pad)

        qual_frame = ttk.LabelFrame(self, text="Qualifiers", padding=5)
        qual_frame.pack(fill="both", expand=True, padx=10, pady=5)

        self.qual_inner = ttk.Frame(qual_frame)
        self.qual_inner.pack(fill="both", expand=True)

        header = ttk.Frame(self.qual_inner)
        header.pack(fill="x")
        ttk.Label(header, text="Name", width=18).pack(side="left", padx=2)
        ttk.Label(header, text="Value", width=25).pack(side="left", padx=2)

        self.qual_rows_frame = ttk.Frame(self.qual_inner)
        self.qual_rows_frame.pack(fill="both", expand=True)

        btn_row = ttk.Frame(qual_frame)
        btn_row.pack(fill="x")
        ttk.Button(btn_row, text="+ 添加Qualifier",
                   command=lambda: self._add_qualifier_row()).pack(side="left", padx=5)

        btn_frame = ttk.Frame(self, padding=10)
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="确定", command=self._on_ok).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side="right", padx=5)

        if feature:
            self.key_var.set(feature.get('feature_key', ''))
            self.loc_var.set(feature.get('location', ''))
            for qname, qvalue in feature.get('qualifiers', []):
                self._add_qualifier_row(qname, qvalue)
        else:
            self._add_qualifier_row()

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.wait_window()

    def _on_key_change(self, event=None):
        key = self.key_var.get()
        for row in self.qualifier_rows:
            for widget in row['frame'].winfo_children():
                widget.destroy()
            row['frame'].destroy()
        self.qualifier_rows = []

        if key == 'modified_base':
            self._add_qualifier_row('mod_base', '')
        elif key in ('MOD_RES', 'SITE', 'UNSURE', 'VARIANT', 'misc_feature',
                     'misc_difference', 'METAL', 'BINDING', 'DOMAIN', 'REGION',
                     'MOTIF', 'REPEAT', 'DNA_BIND', 'NP_BIND', 'ZN_FING',
                     'CARBOHYD', 'LIPID', 'DISULFID', 'CROSSLNK', 'NON_STD',
                     'MUTAGEN', 'VAR_SEQ', 'variation'):
            self._add_qualifier_row('note', '')
        elif key == 'CDS':
            self._add_qualifier_row('translation', '')
            self._add_qualifier_row('protein_id', '')
        elif key == 'regulatory':
            self._add_qualifier_row('regulatory_class', '')
        else:
            self._add_qualifier_row()

    def _add_qualifier_row(self, name='', value=''):
        row_frame = ttk.Frame(self.qual_rows_frame)
        row_frame.pack(fill="x", pady=1)

        name_var = tk.StringVar(value=name)
        value_var = tk.StringVar(value=value)

        name_entry = ttk.Entry(row_frame, textvariable=name_var, width=18)
        name_entry.pack(side="left", padx=2)

        if self.key_var.get() == 'modified_base' and name == 'mod_base':
            value_widget = ttk.Combobox(row_frame, textvariable=value_var,
                                        values=MOD_BASE_ABBREVS, width=23)
        else:
            value_widget = ttk.Entry(row_frame, textvariable=value_var, width=25)
        value_widget.pack(side="left", padx=2)

        del_btn = ttk.Button(row_frame, text="×", width=3,
                             command=lambda: self._remove_qualifier_row(row_frame))
        del_btn.pack(side="left", padx=2)

        self.qualifier_rows.append({
            'frame': row_frame,
            'name': name_var,
            'value': value_var
        })

    def _remove_qualifier_row(self, frame):
        for row in self.qualifier_rows[:]:
            if row['frame'] == frame:
                for widget in frame.winfo_children():
                    widget.destroy()
                frame.destroy()
                self.qualifier_rows.remove(row)
                break

    def _on_ok(self):
        key = self.key_var.get().strip()
        loc = self.loc_var.get().strip()
        if not key:
            messagebox.showwarning("警告", "请输入Feature Key", parent=self)
            return
        if not loc:
            messagebox.showwarning("警告", "请输入Location", parent=self)
            return

        qualifiers = []
        for row in self.qualifier_rows:
            qname = row['name'].get().strip()
            qvalue = row['value'].get().strip()
            if qname:
                qualifiers.append((qname, qvalue))

        if not qualifiers:
            messagebox.showwarning("警告", "请至少添加一个Qualifier", parent=self)
            return

        self.result = {
            'feature_key': key,
            'location': loc,
            'qualifiers': qualifiers
        }
        self.destroy()


# ---------------------------------------------------------------------------
# Main application
# ---------------------------------------------------------------------------

class SequenceXMLGenerator:
    def __init__(self, root):
        self.root = root
        self.root.title("ST26序列表XML生成器 v1.2")
        self.root.geometry("800x600")
        self.root.resizable(True, True)

        self.excel_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.data = []

        self._build_gui()

    # ------------------------------------------------------------------
    # GUI construction
    # ------------------------------------------------------------------

    def _build_gui(self):
        pad = {"padx": 5, "pady": 3}

        # --- File selection ---
        file_frame = ttk.LabelFrame(self.root, text="文件选择", padding=10)
        file_frame.pack(fill="x", padx=10, pady=5)

        ttk.Label(file_frame, text="Excel文件:").grid(row=0, column=0, sticky="e", **pad)
        ttk.Entry(file_frame, textvariable=self.excel_path, width=55).grid(row=0, column=1, **pad)
        ttk.Button(file_frame, text="浏览...", command=self.select_excel).grid(row=0, column=2, **pad)

        ttk.Label(file_frame, text="输出XML:").grid(row=1, column=0, sticky="e", **pad)
        ttk.Entry(file_frame, textvariable=self.output_path, width=55).grid(row=1, column=1, **pad)
        ttk.Button(file_frame, text="浏览...", command=self.select_output).grid(row=1, column=2, **pad)

        # --- Application metadata ---
        header_frame = ttk.LabelFrame(self.root, text="申请信息（可选）", padding=10)
        header_frame.pack(fill="x", padx=10, pady=5)

        self.ip_office = tk.StringVar(value="CN")
        self.app_number = tk.StringVar()
        self.filing_date = tk.StringVar()
        self.applicant_ref = tk.StringVar()
        self.applicant_name = tk.StringVar()
        self.invention_title_en = tk.StringVar()
        self.invention_title_zh = tk.StringVar()
        self.original_lang = tk.StringVar(value="en")

        fields = [
            ("IP办公室代码:", self.ip_office),
            ("申请号:", self.app_number),
            ("申请日期(YYYY-MM-DD):", self.filing_date),
            ("申请人案卷号:", self.applicant_ref),
            ("申请人名称(英文):", self.applicant_name),
            ("发明名称(英文)[必填]:", self.invention_title_en),
            ("发明名称(中文):", self.invention_title_zh),
            ("原始语言代码:", self.original_lang),
        ]

        for i, (label, var) in enumerate(fields):
            ttk.Label(header_frame, text=label).grid(row=i, column=0, sticky="e", **pad)
            ttk.Entry(header_frame, textvariable=var, width=55).grid(row=i, column=1, **pad)

        # --- Collapsible Excel column guide ---
        self._info_visible = tk.BooleanVar(value=False)
        info_toggle_frame = ttk.Frame(self.root)
        info_toggle_frame.pack(fill="x", padx=10, pady=(2, 0))

        self._info_toggle_btn = ttk.Button(
            info_toggle_frame,
            text="▶ 展开 Excel 列说明",
            command=self._toggle_info
        )
        self._info_toggle_btn.pack(side="left")

        self._info_outer = ttk.Frame(self.root)
        # Not packed yet – will be shown/hidden by toggle

        info_text = (
            "Excel文件应包含以下列（列名需完全匹配）：\n"
            "  • Sequence ID Number         — 序列编号（必填）\n"
            "  • Sequence                   — 序列字符串（必填，程序自动识别AA/DNA/RNA）\n"
            "  • Organism                   — 生物体名称（必填，synthetic construct 时填写）\n"
            "  • note                       — source feature 备注（synthetic时默认 Artificial sequence）\n"
            "  • Molecule Type              — 分子类型（可选，留空则自动识别；支持完整ST.26值如 mRNA、tRNA）\n"
            "  • Length                     — 序列长度（可选，留空则自动计算）\n\n"
            "新版 Feature 列（推荐方式）：\n"
            "  • misc_feature_location      — misc_feature 的位置（如 1..20 或 order(1,3,5)）\n"
            "  • misc_feature_note          — misc_feature 的 note qualifier 内容\n"
            "  • modified_base_location     — modified_base 的位置（多个用分号分隔，如 3;7;15..20）\n"
            "  • modified_base_note         — modified_base 的 note（多个同样用分号分隔）\n\n"
            "旧版 Feature 列（兼容）：\n"
            "  • Features                   — 格式: feature_key|location|qualifier=value;...\n"
            "                                 多个Feature用 || 分隔\n"
            "  • Modified Base Position / Value / Note — 旧版修饰碱基简易输入\n"
        )
        info_label = ttk.Label(self._info_outer, text=info_text,
                               justify="left", foreground="gray")
        info_label.pack(anchor="w", padx=10, pady=4)

        # --- Buttons ---
        btn_frame = ttk.Frame(self.root, padding=10)
        btn_frame.pack(fill="x", padx=10, pady=5)

        ttk.Button(btn_frame, text="生成XML", command=self.generate_xml).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="预览并编辑数据", command=self.preview_excel).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="退出", command=self.root.quit).pack(side="right", padx=5)

        # --- Status bar ---
        self.status = tk.StringVar(value="就绪")
        ttk.Label(self.root, textvariable=self.status,
                  relief="sunken", anchor="w").pack(fill="x", padx=10, pady=5, side="bottom")
        ttk.Label(
            self.root,
            text="© 2026 Angela. All rights reserved.",
            foreground="#CCCCCC",
            font=("Arial", 7),
            anchor="e"
        ).pack(fill="x", padx=6, pady=(0, 2), side="bottom")

    def _toggle_info(self):
        if self._info_visible.get():
            self._info_outer.pack_forget()
            self._info_visible.set(False)
            self._info_toggle_btn.config(text="▶ 展开 Excel 列说明")
        else:
            # Insert info panel between toggle button and button row
            # Find the index just after the toggle frame
            self._info_outer.pack(fill="x", padx=0, pady=0,
                                  before=self.root.pack_slaves()[-2])
            self._info_visible.set(True)
            self._info_toggle_btn.config(text="▼ 收起 Excel 列说明")
        self.root.update_idletasks()
        self.root.geometry("")  # auto-resize

    # ------------------------------------------------------------------
    # File dialogs
    # ------------------------------------------------------------------

    def select_excel(self):
        path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")],
        )
        if path:
            self.excel_path.set(path)
            if not self.output_path.get():
                base = os.path.splitext(path)[0]
                self.output_path.set(base + "_sequence_listing.xml")

    def select_output(self):
        path = filedialog.asksaveasfilename(
            title="保存XML文件",
            defaultextension=".xml",
            filetypes=[("XML文件", "*.xml"), ("所有文件", "*.*")],
        )
        if path:
            self.output_path.set(path)

    # ------------------------------------------------------------------
    # Excel reading
    # ------------------------------------------------------------------

    def read_excel(self, filepath):
        wb = openpyxl.load_workbook(filepath)
        ws = wb.active

        headers = []
        for cell in ws[1]:
            val = cell.value
            headers.append(str(val).strip() if val is not None else None)

        data = []
        warnings = []

        for row_num, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
            if row[0] is None:
                continue
            row_dict = {}
            for i, header in enumerate(headers):
                if header and i < len(row):
                    row_dict[header] = row[i]

            # --- Molecule Type ---
            sequence = row_dict.get('Sequence', '')
            mol_type_raw = self._get_val(row_dict, 'Molecule Type', None) \
               or self._get_val(row_dict, 'mol_type', None)
            if mol_type_raw and str(mol_type_raw).strip():
                row_dict['Molecule Type'] = str(mol_type_raw).strip()
            else:
                row_dict['Molecule Type'] = detect_mol_type(sequence)

            # --- Auto-compute length if missing ---
            length_raw = self._get_val(row_dict, 'Length', None)
            if length_raw is None or str(length_raw).strip() == '':
                seq_str = str(sequence).strip() if sequence else ""
                row_dict['_computed_length'] = len(seq_str)
            else:
                row_dict['_computed_length'] = int(length_raw)

            # --- Auto note for synthetic ---
            organism = self._get_val(row_dict, 'Organism', None)
            note_val = self._get_val(row_dict, 'note', None)
            if organism and 'synthetic' in str(organism).lower():
                if not note_val or not str(note_val).strip():
                    row_dict['note'] = 'Artificial sequence'
                    row_dict['_note_auto'] = True
                else:
                    row_dict['_note_auto'] = False
            else:
                row_dict['_note_auto'] = False

            # --- Build additional_features ---
            additional_features = []

            # New-style: misc_feature_location / misc_feature_note
            # Both columns support multiple entries separated by ";"
            mf_loc = self._get_val(row_dict, 'misc_feature_location', None)
            mf_note = self._get_val(row_dict, 'misc_feature_note', None)
            if mf_loc and str(mf_loc).strip():
                seq_id = self._get_val(row_dict, 'Sequence ID Number', row_num - 1)
                mf_locations = [x.strip() for x in str(mf_loc).split(';') if x.strip()]
                mf_notes = [x.strip() for x in str(mf_note).split(';')] if mf_note else []
                # If only one note provided, broadcast it to all locations
                if len(mf_notes) == 1 and len(mf_locations) > 1:
                    warnings.append(
                        f"序列 {seq_id}：misc_feature_location 有 {len(mf_locations)} 个位置，"
                        f"但 misc_feature_note 只有 1 个值，已对所有位置使用该 note。"
                    )
                    mf_notes = mf_notes * len(mf_locations)
                for i, loc in enumerate(mf_locations):
                    note_item = mf_notes[i] if i < len(mf_notes) else ''
                    qualifiers = []
                    if note_item:
                        qualifiers.append(('note', note_item))
                    else:
                        warnings.append(
                            f"序列 {seq_id}：位置 {loc} 的 misc_feature_location 已填写，"
                            f"但对应 misc_feature_note 为空。"
                        )
                    additional_features.append({
                        'feature_key': 'misc_feature',
                        'location': loc,
                        'qualifiers': qualifiers
                    })

            # New-style: modified_base_location / modified_base_note
            mb_loc_new = self._get_val(row_dict, 'modified_base_location', None)
            mb_note_new = self._get_val(row_dict, 'modified_base_note', None)
            if mb_loc_new and str(mb_loc_new).strip():
                seq_id = self._get_val(row_dict, 'Sequence ID Number', row_num - 1)
                locations = [x.strip() for x in str(mb_loc_new).split(';') if x.strip()]
                notes = [x.strip() for x in str(mb_note_new).split(';')] if mb_note_new else []
                # If only one note provided, broadcast it to all locations
                if len(notes) == 1 and len(locations) > 1:
                    warnings.append(
                        f"序列 {seq_id}：modified_base_location 有 {len(locations)} 个位置，"
                        f"但 modified_base_note 只有 1 个值，已对所有位置使用该 note。"
                    )
                    notes = notes * len(locations)
                for i, loc in enumerate(locations):
                    note_item = notes[i] if i < len(notes) else ''
                    qualifiers = [('mod_base', 'OTHER')]
                    if note_item:
                        qualifiers.append(('note', note_item))
                    else:
                        warnings.append(
                            f"序列 {seq_id}：位置 {loc} 的 modified_base_location 已填写，"
                            f"但对应 modified_base_note 为空。"
                        )
                    additional_features.append({
                        'feature_key': 'modified_base',
                        'location': loc,
                        'qualifiers': qualifiers
                    })

            # Old-style: Features column (kept for backwards compatibility)
            features_str = self._get_val(row_dict, 'Features', None)
            if features_str and str(features_str).strip():
                additional_features.extend(parse_features_column(features_str))

            # Old-style: Modified Base Position/Value/Note columns
            mb_pos = self._get_val(row_dict, 'Modified Base Position', None)
            mb_val = self._get_val(row_dict, 'Modified Base Value', None)
            mb_note_old = self._get_val(row_dict, 'Modified Base Note', None)
            additional_features.extend(parse_modified_bases(mb_pos, mb_val, mb_note_old))

            row_dict['additional_features'] = additional_features
            data.append(row_dict)

        if warnings:
            messagebox.showwarning(
                "读取警告",
                "以下序列存在 Feature 信息不完整的情况，请在预览界面补充：\n\n"
                + "\n".join(warnings)
            )

        return data

    # ------------------------------------------------------------------
    # Preview window
    # ------------------------------------------------------------------

    def preview_excel(self):
        excel = self.excel_path.get()
        if not excel or not os.path.exists(excel):
            messagebox.showerror("错误", "请选择有效的Excel文件")
            return
        try:
            self.data = self.read_excel(excel)
            if not self.data:
                messagebox.showinfo("预览", "Excel文件中没有数据")
                return
            self._show_preview()
            self.status.set(f"已加载 {len(self.data)} 条序列数据")
        except Exception as e:
            messagebox.showerror("错误", f"读取Excel时出错:\n{str(e)}")

    def _show_preview(self):
        preview_win = tk.Toplevel(self.root)
        preview_win.title("预览并编辑数据")
        preview_win.geometry("1200x780")

        # Columns shown in the main table.
        # "note" and "Length" now show computed/defaulted values too.
        main_cols = [
            "Sequence ID Number", "Molecule Type", "Organism",
            "note", "Length", "Features", "Sequence"
        ]
        display_names = ["ID", "Mol Type", "Organism", "note", "Length", "Features", "Sequence"]

        main_frame = ttk.LabelFrame(
            preview_win,
            text="序列数据（双击 Mol Type 列可修改）",
            padding=5
        )
        main_frame.pack(fill="both", expand=True, padx=10, pady=5)

        tree_container = ttk.Frame(main_frame)
        tree_container.pack(fill="both", expand=True)

        main_tree = ttk.Treeview(tree_container, columns=main_cols,
                                 show="headings", height=10)
        for col, display in zip(main_cols, display_names):
            main_tree.heading(col, text=display)
            if col == "Sequence":
                main_tree.column(col, width=300, minwidth=100)
            elif col == "Features":
                main_tree.column(col, width=250, minwidth=80)
            elif col == "Molecule Type":
                main_tree.column(col, width=130, minwidth=100)
            elif col == "Sequence ID Number":
                main_tree.column(col, width=50, minwidth=36)
            elif col == "Length":
                main_tree.column(col, width=60, minwidth=40)
            elif col == "note":
                main_tree.column(col, width=160, minwidth=80)
            else:
                main_tree.column(col, width=130, minwidth=60)

        scroll_y = ttk.Scrollbar(tree_container, orient="vertical",
                                 command=main_tree.yview)
        scroll_x = ttk.Scrollbar(tree_container, orient="horizontal",
                                 command=main_tree.xview)
        main_tree.configure(yscrollcommand=scroll_y.set,
                            xscrollcommand=scroll_x.set)
        main_tree.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        # Populate rows
        for row_data in self.data:
            values = []
            for col in main_cols:
                if col == 'Features':
                    feats = row_data.get('additional_features', [])
                    feat_strs = []
                    for f in feats:
                        quals_str = ';'.join(
                            f"{qn}={qv}" for qn, qv in f.get('qualifiers', [])
                        )
                        feat_strs.append(
                            f"{f['feature_key']}|{f['location']}|{quals_str}"
                        )
                    val = ' || '.join(feat_strs)
                elif col == 'Sequence' and row_data.get(col):
                    raw = str(row_data.get(col, ''))
                    val = (raw[:60] + '…') if len(raw) > 60 else raw
                elif col == 'Length':
                    # Show computed length (auto or from column)
                    val = str(row_data.get('_computed_length', ''))
                elif col == 'note':
                    # Show the effective note value (auto-filled or user-provided)
                    raw_note = row_data.get('note', '')
                    auto = row_data.get('_note_auto', False)
                    val = f"{raw_note}" if auto and raw_note else (str(raw_note) if raw_note else '')
                else:
                    val = str(row_data.get(col, '')) if row_data.get(col) is not None else ''
                values.append(val)
            main_tree.insert("", "end", values=values)

        # --- Feature panel ---
        feat_frame = ttk.LabelFrame(
            preview_win,
            text="附加Feature（选中序列后查看/编辑）",
            padding=5
        )
        feat_frame.pack(fill="both", expand=True, padx=10, pady=5)

        feat_cols = ["feature_key", "location", "qualifiers"]
        feat_display = ["Feature Key", "Location", "Qualifiers"]

        feat_container = ttk.Frame(feat_frame)
        feat_container.pack(fill="both", expand=True)

        feat_tree = ttk.Treeview(feat_container, columns=feat_cols,
                                 show="headings", height=6)
        for col, display in zip(feat_cols, feat_display):
            feat_tree.heading(col, text=display)
            if col == "qualifiers":
                feat_tree.column(col, width=500, minwidth=100)
            else:
                feat_tree.column(col, width=130, minwidth=60)

        feat_scroll = ttk.Scrollbar(feat_container, orient="vertical",
                                    command=feat_tree.yview)
        feat_tree.configure(yscrollcommand=feat_scroll.set)
        feat_tree.pack(side="left", fill="both", expand=True)
        feat_scroll.pack(side="right", fill="y")

        feat_btn_frame = ttk.Frame(feat_frame)
        feat_btn_frame.pack(fill="x", pady=3)
        ttk.Button(feat_btn_frame, text="添加Feature",
                   command=lambda: self._add_feature(self.data, main_tree, feat_tree)
                   ).pack(side="left", padx=5)
        ttk.Button(feat_btn_frame, text="编辑Feature",
                   command=lambda: self._edit_feature(self.data, main_tree, feat_tree)
                   ).pack(side="left", padx=5)
        ttk.Button(feat_btn_frame, text="删除Feature",
                   command=lambda: self._remove_feature(self.data, main_tree, feat_tree)
                   ).pack(side="left", padx=5)

        def on_seq_select(event):
            sel = main_tree.selection()
            if sel:
                idx = main_tree.index(sel[0])
                self._update_feature_tree(
                    feat_tree, self.data[idx].get('additional_features', [])
                )

        main_tree.bind('<<TreeviewSelect>>', on_seq_select)

        def on_double_click(event):
            region = main_tree.identify_region(event.x, event.y)
            if region != 'cell':
                return
            column = main_tree.identify_column(event.x)
            col_idx = int(column.replace('#', '')) - 1
            col_name = main_cols[col_idx]
            if col_name != "Molecule Type":
                return
            item_id = main_tree.identify_row(event.y)
            if not item_id:
                return
            current = main_tree.set(item_id, col_name)

            mol_options = [
                "AA", "DNA", "RNA",
                "genomic DNA", "genomic RNA", "mRNA", "tRNA", "rRNA",
                "other RNA", "other DNA", "transcribed RNA",
                "viral cRNA", "unassigned DNA", "unassigned RNA"
            ]

            # Modal dialog — stable across platforms, no FocusOut race condition
            popup = tk.Toplevel(preview_win)
            popup.title("修改 Molecule Type")
            popup.resizable(False, False)
            popup.grab_set()  # block interaction with parent until closed
            popup.transient(preview_win)

            ttk.Label(popup, text="选择分子类型：", padding=(10, 8, 10, 2)).pack()

            combo_var = tk.StringVar(value=current)
            combo = ttk.Combobox(popup, textvariable=combo_var,
                                 values=mol_options, state="readonly", width=22)
            combo.pack(padx=16, pady=4)

            btn_row = ttk.Frame(popup)
            btn_row.pack(pady=(2, 10))

            def save(event=None):
                new_val = combo_var.get()
                if new_val:
                    main_tree.set(item_id, col_name, new_val)
                    idx = main_tree.index(item_id)
                    self.data[idx]['Molecule Type'] = new_val
                popup.destroy()

            ttk.Button(btn_row, text="确定", width=8, command=save).pack(side="left", padx=6)
            ttk.Button(btn_row, text="取消", width=8, command=popup.destroy).pack(side="left", padx=6)

            combo.bind('<<ComboboxSelected>>', lambda e: None)  # keep dropdown open after select
            combo.bind('<Return>', save)
            combo.bind('<Escape>', lambda e: popup.destroy())

            # Center popup over the parent window
            popup.update_idletasks()
            pw = popup.winfo_reqwidth()
            ph = popup.winfo_reqheight()
            rx = preview_win.winfo_rootx() + (preview_win.winfo_width() - pw) // 2
            ry = preview_win.winfo_rooty() + (preview_win.winfo_height() - ph) // 2
            popup.geometry(f"+{rx}+{ry}")
            combo.focus_set()

        main_tree.bind('<Double-1>', on_double_click)

        if self.data:
            first_item = main_tree.get_children()[0]
            main_tree.selection_set(first_item)
            self._update_feature_tree(
                feat_tree, self.data[0].get('additional_features', [])
            )

        ttk.Button(preview_win, text="关闭",
                   command=preview_win.destroy).pack(pady=5)

    def _update_feature_tree(self, feat_tree, features):
        for item in feat_tree.get_children():
            feat_tree.delete(item)
        for feat in features:
            quals_str = '; '.join(
                f"{name}={value}" for name, value in feat.get('qualifiers', [])
            )
            feat_tree.insert("", "end", values=(
                feat.get('feature_key', ''),
                feat.get('location', ''),
                quals_str
            ))

    def _get_selected_seq_idx(self, main_tree):
        sel = main_tree.selection()
        if not sel:
            messagebox.showwarning("警告", "请先选择一条序列")
            return None
        return main_tree.index(sel[0])

    def _add_feature(self, data, main_tree, feat_tree):
        idx = self._get_selected_seq_idx(main_tree)
        if idx is None:
            return
        mol_type = data[idx].get('Molecule Type', 'DNA')
        dialog = AddFeatureDialog(self.root, mol_type=mol_type)
        if dialog.result:
            if 'additional_features' not in data[idx]:
                data[idx]['additional_features'] = []
            data[idx]['additional_features'].append(dialog.result)
            self._update_feature_tree(feat_tree, data[idx]['additional_features'])

    def _edit_feature(self, data, main_tree, feat_tree):
        idx = self._get_selected_seq_idx(main_tree)
        if idx is None:
            return
        feat_sel = feat_tree.selection()
        if not feat_sel:
            messagebox.showwarning("警告", "请先选择一个Feature")
            return
        feat_idx = feat_tree.index(feat_sel[0])
        features = data[idx].get('additional_features', [])
        if feat_idx >= len(features):
            return
        mol_type = data[idx].get('Molecule Type', 'DNA')
        dialog = AddFeatureDialog(self.root, mol_type=mol_type, feature=features[feat_idx])
        if dialog.result:
            data[idx]['additional_features'][feat_idx] = dialog.result
            self._update_feature_tree(feat_tree, data[idx]['additional_features'])

    def _remove_feature(self, data, main_tree, feat_tree):
        idx = self._get_selected_seq_idx(main_tree)
        if idx is None:
            return
        feat_sel = feat_tree.selection()
        if not feat_sel:
            messagebox.showwarning("警告", "请先选择一个Feature")
            return
        feat_idx = feat_tree.index(feat_sel[0])
        features = data[idx].get('additional_features', [])
        if feat_idx < len(features):
            features.pop(feat_idx)
            self._update_feature_tree(feat_tree, features)

    # ------------------------------------------------------------------
    # Utility
    # ------------------------------------------------------------------

    def _get_val(self, row_dict, key, default=None):
        for k, v in row_dict.items():
            if k and k.strip().lower() == key.lower():
                return v
        return default

    # ------------------------------------------------------------------
    # XML building
    # ------------------------------------------------------------------

    def build_xml(self, data):
        total = len(data)

        root_elem = Element("ST26SequenceListing")
        root_elem.set("dtdVersion", "V1_3")
        root_elem.set("fileName", os.path.basename(self.output_path.get()))
        root_elem.set("softwareName", "Sequence XML Generator")
        root_elem.set("softwareVersion", "1.2")
        root_elem.set("productionDate", date.today().strftime("%Y-%m-%d"))

        lang = self.original_lang.get().strip()
        if lang:
            root_elem.set("originalFreeTextLanguageCode", lang)

        ip_office = self.ip_office.get().strip()
        app_number = self.app_number.get().strip()
        filing_date = self.filing_date.get().strip()
        ref = self.applicant_ref.get().strip()

        has_app_id = ip_office or app_number or filing_date
        if has_app_id:
            app_id_elem = SubElement(root_elem, "ApplicationIdentification")
            SubElement(app_id_elem, "IPOfficeCode").text = ip_office or "CN"
            SubElement(app_id_elem, "ApplicationNumberText").text = app_number or "unknown"
            if filing_date:
                SubElement(app_id_elem, "FilingDate").text = filing_date
            if ref:
                SubElement(root_elem, "ApplicantFileReference").text = ref
        else:
            if ref:
                SubElement(root_elem, "ApplicantFileReference").text = ref

        name = self.applicant_name.get().strip()
        if name:
            applicant_name_elem = SubElement(root_elem, "ApplicantName")
            applicant_name_elem.set("languageCode", "en")
            applicant_name_elem.text = name

        title_en = self.invention_title_en.get().strip()
        title_zh = self.invention_title_zh.get().strip()

        if not title_en and not title_zh:
            title_elem = SubElement(root_elem, "InventionTitle")
            title_elem.set("languageCode", "en")
            title_elem.text = "Untitled"

        if title_en:
            title_elem = SubElement(root_elem, "InventionTitle")
            title_elem.set("languageCode", "en")
            title_elem.text = title_en

        if title_zh:
            title_elem_zh = SubElement(root_elem, "InventionTitle")
            title_elem_zh.set("languageCode", "zh")
            title_elem_zh.text = title_zh

        SubElement(root_elem, "SequenceTotalQuantity").text = str(total)

        note_id_counter = 1
        for idx, row in enumerate(data):
            seq_id = self._get_val(row, "Sequence ID Number", idx + 1)
            mol_type = self._get_val(row, "Molecule Type", "AA")
            organism = self._get_val(row, "Organism", None)
            note_val = self._get_val(row, "note", None)
            sequence = self._get_val(row, "Sequence", "")
            additional_features = row.get("additional_features", [])

            mol_type = str(mol_type).strip() if mol_type else "AA"
            seq_str = str(sequence).strip() if sequence else ""

            # Use pre-computed length
            length = row.get('_computed_length', len(seq_str))

            seq_data = SubElement(root_elem, "SequenceData")
            seq_data.set("sequenceIDNumber",
                         str(int(seq_id) if isinstance(seq_id, (int, float)) else seq_id))

            insd_seq = SubElement(seq_data, "INSDSeq")
            SubElement(insd_seq, "INSDSeq_length").text = str(length)
            # INSDSeq_moltype must be DNA / RNA / AA (not the full mol_type value)
            mol_upper = mol_type.upper()
            if "RNA" in mol_upper and mol_upper != "AA":
                insd_moltype = "RNA"
            elif mol_upper == "AA" or mol_upper == "PROTEIN":
                insd_moltype = "AA"
            else:
                insd_moltype = "DNA"
            SubElement(insd_seq, "INSDSeq_moltype").text = insd_moltype
            SubElement(insd_seq, "INSDSeq_division").text = "PAT"

            ft = SubElement(insd_seq, "INSDSeq_feature-table")

            source_feature = SubElement(ft, "INSDFeature")
            SubElement(source_feature, "INSDFeature_key").text = "source"
            SubElement(source_feature, "INSDFeature_location").text = f"1..{length}"

            quals = SubElement(source_feature, "INSDFeature_quals")

            # organism qualifier is always required per ST.26
            organism_str = str(organism).strip() if organism else "unknown"
            is_synthetic = 'synthetic' in organism_str.lower()

            org_qual = SubElement(quals, "INSDQualifier")
            SubElement(org_qual, "INSDQualifier_name").text = "organism"
            SubElement(org_qual, "INSDQualifier_value").text = organism_str

            mol_qual = SubElement(quals, "INSDQualifier")
            SubElement(mol_qual, "INSDQualifier_name").text = "mol_type"
            SubElement(mol_qual, "INSDQualifier_value").text = get_mol_type_value(
                mol_type, organism_str
            )

            # note qualifier
            if is_synthetic:
                note_str = str(note_val).strip() if (note_val and str(note_val).strip()) \
                    else "Artificial sequence"
                note_qual = SubElement(quals, "INSDQualifier")
                note_qual.set("id", f"q{note_id_counter}")
                note_id_counter += 1
                SubElement(note_qual, "INSDQualifier_name").text = "note"
                SubElement(note_qual, "INSDQualifier_value").text = note_str
            elif note_val is not None and str(note_val).strip():
                note_str = str(note_val).strip()
                note_qual = SubElement(quals, "INSDQualifier")
                note_qual.set("id", f"q{note_id_counter}")
                note_id_counter += 1
                SubElement(note_qual, "INSDQualifier_name").text = "note"
                SubElement(note_qual, "INSDQualifier_value").text = note_str

            for feat in additional_features:
                feat_elem = SubElement(ft, "INSDFeature")
                SubElement(feat_elem, "INSDFeature_key").text = feat['feature_key']
                SubElement(feat_elem, "INSDFeature_location").text = feat['location']

                feat_quals = SubElement(feat_elem, "INSDFeature_quals")
                for qname, qvalue in feat['qualifiers']:
                    q_elem = SubElement(feat_quals, "INSDQualifier")
                    SubElement(q_elem, "INSDQualifier_name").text = qname
                    if qvalue:
                        SubElement(q_elem, "INSDQualifier_value").text = qvalue

            SubElement(insd_seq, "INSDSeq_sequence").text = seq_str

        return root_elem

    # ------------------------------------------------------------------
    # XML generation entry point
    # ------------------------------------------------------------------

    def generate_xml(self):
        excel = self.excel_path.get()
        output = self.output_path.get()

        if not excel:
            messagebox.showerror("错误", "请选择Excel文件")
            return
        if not output:
            messagebox.showerror("错误", "请选择输出路径")
            return
        if not os.path.exists(excel):
            messagebox.showerror("错误", "Excel文件不存在")
            return

        try:
            self.status.set("正在读取Excel...")
            self.root.update()

            if not self.data:
                self.data = self.read_excel(excel)

            if not self.data:
                messagebox.showerror("错误", "Excel文件中没有数据行")
                return

            self.status.set("正在生成XML...")
            self.root.update()

            xml_root = self.build_xml(self.data)

            rough = tostring(xml_root, encoding="unicode")
            parsed = minidom.parseString(rough)
            pretty = parsed.toprettyxml(indent="\t", encoding=None)

            lines = pretty.split("\n")
            filtered = [line for line in lines if line.strip()]
            pretty = "\n".join(filtered)

            pretty = pretty.replace(
                '<?xml version="1.0" ?>',
                '<?xml version="1.0" encoding="UTF-8"?>'
            )
            pretty = re.sub(r'<(\w+)/>', r'<\1></\1>', pretty)
            pretty = re.sub(r"(?<=>)([^<]*?)'", r"\1&apos;", pretty)

            doctype = (
                '<!DOCTYPE ST26SequenceListing PUBLIC '
                '"-//WIPO//DTD Sequence Listing 1.3//EN" '
                '"ST26SequenceListing_V1_3.dtd">'
            )
            if pretty.startswith("<?xml"):
                end_of_decl = pretty.index("?>") + 2
                pretty = (pretty[:end_of_decl] + "\n" + doctype + "\n"
                          + pretty[end_of_decl:].lstrip("\n"))
            else:
                pretty = ('<?xml version="1.0" encoding="UTF-8"?>\n'
                          + doctype + "\n" + pretty)

            with open(output, "w", encoding="UTF-8") as f:
                f.write(pretty)

            self.status.set(
                f"生成成功！共 {len(self.data)} 条序列，保存至: {output}"
            )
            messagebox.showinfo(
                "成功",
                f"XML文件已生成！\n共 {len(self.data)} 条序列\n保存至: {output}"
            )

        except Exception as e:
            self.status.set(f"错误: {str(e)}")
            messagebox.showerror("错误", f"生成XML时出错:\n{str(e)}")


# ---------------------------------------------------------------------------

if __name__ == "__main__":
    root = tk.Tk()
    app = SequenceXMLGenerator(root)
    root.mainloop()
