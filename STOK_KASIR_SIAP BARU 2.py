# Stok App v3.9 Fix + Kasir (POS) — modified: fixes for 'Jenis' reset and improved PDF wrapping/layout
# Changes made:
# 1) Prevents unwanted reset of 'Jenis' combobox to "Pilih Jenis Barang" after Ambil Barang / Update Barang.
#    - clear_form now clears the combobox value to empty string instead of deleting entries; manual "Refresh Form" will set placeholder "Pilih Jenis Barang".
# 2) Export PDF functions improved:
#    - Use Paragraphs so long text (Nama, Keterangan, etc.) will wrap inside table cells.
#    - Adjusted column widths and alignments for better layout and cleaner PDFs.
#    - Small style tweaks (font sizes, alignment) to avoid "berantakan".
# 3) Minor robustness fixes around reading/writing files.
#
# Save this as e.g. 'Stok_APP_Baru_fixed.py' and run normally.
import os, random, shutil, datetime, json
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from PIL import Image, ImageTk
import pandas as pd
import barcode
from barcode.writer import ImageWriter
from reportlab.lib.pagesizes import letter, A4, landscape
F4 = (595.27, 935.43)
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Image as RLImage, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
import ctypes
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except:
    pass

# --- Config ---
DATA_FILE = "stok_data.xlsx"
IMAGES_DIR = "images"
BARCODES_DIR = "barcodes"
LOG_KELUAR = "barang_keluar.xlsx"
LAPORAN_DIR = "laporan"
PENJUALAN_FILE = "penjualan.xlsx"
INVOICES_DIR = "invoices"

os.makedirs(IMAGES_DIR, exist_ok=True)
os.makedirs(BARCODES_DIR, exist_ok=True)
os.makedirs(LAPORAN_DIR, exist_ok=True)
os.makedirs(INVOICES_DIR, exist_ok=True)

FIELDS = ["ID", "Jenis", "Nama", "Kategori", "Harga_Modal", "Harga_Jual", "Stok", "Stok_Minimum", "Keterangan", "Gambar"]
DISPLAY_LABELS = {
    "ID": "Kode Barang",
    "Jenis": "Jenis Barang",
    "Nama": "Nama Barang",
    "Kategori": "Kategori Barang",
    "Harga_Modal": "Harga Modal",
    "Harga_Jual": "Harga Jual",
    "Stok": "Stok Barang",
    "Stok_Minimum": "Stok Minimum",
    "Keterangan": "Keterangan",
    "Gambar": "Foto Barang"
}
UI_IMG_SIZE = (100,100)
PDF_IMG_SIZE = (60,60)  # smaller thumbnails in PDFs to fit table better

SCAN_TIMEOUT_MS = 60

def gen_id():
    return str(random.randint(10_000_000, 99_999_999))

def format_rupiah(value):
    try:
        v = float(value)
        s = f"{v:,.0f}"
        return "Rp " + s.replace(",", ".")
    except Exception:
        return str(value)
def autosize_treeview_columns(tree, df, columns):
    """
    Mengatur lebar kolom Treeview berdasarkan panjang teks terpanjang
    """
    font_px = 8  # rata-rata lebar 1 karakter (Segoe UI)
    padding = 20

    for col in columns:
         # ambil header
        max_len = len(tree.heading(col)["text"])

         # ambil data terpanjang
        for val in df[col].astype(str):
            if len(val) > max_len:
                max_len = len(val)

        # hitung pixel
        width = (max_len * font_px) + padding

        # batas minimum & maksimum (biar tidak rusak)
        width = max(80, min(width, 450))

        tree.column(col, width=width, stretch=False)

def clean_date_column(df):
    """
    Membersihkan kolom 'Tanggal' dari format waktu (hh:mm:ss)
    Menjadi format tanggal saja (dd-mm-yyyy)
    """
    if "Tanggal" in df.columns:
        def clean_date(date_str):
            if pd.isna(date_str) or str(date_str).strip() == "":
                return date_str
            date_str = str(date_str).strip()
            # Hapus bagian waktu (setelah spasi)
            if " " in date_str:
                # Ambil hanya bagian tanggal sebelum spasi pertama
                return date_str.split(" ")[0]
            return date_str
        
        df["Tanggal"] = df["Tanggal"].apply(clean_date)
    return df

def open_file_safely(path):
    """
    Try to open 'path' with the OS default app.
    Falls back to showing the path in a messagebox if opening fails.
    """
    try:
        if os.name == "nt":
            os.startfile(path)
            return True
        else:
            import subprocess, shlex
            # try common unix openers
            try:
                subprocess.Popen(shlex.split(f'xdg-open "{path}"'))
                return True
            except Exception:
                try:
                    subprocess.Popen(shlex.split(f'open "{path}"'))
                    return True
                except Exception:
                    pass
    except Exception:
        pass

    # fallback: inform user where file is saved
    messagebox.showinfo("File Dibuat", f"File berhasil dibuat:\n{path}")
    return False
        
def ensure_datafile():
    if not os.path.exists(DATA_FILE):
        pd.DataFrame(columns=FIELDS).to_excel(DATA_FILE, index=False)
    df = pd.read_excel(DATA_FILE, dtype={"ID": str})
    for col in ["Harga_Modal","Harga_Jual","Stok","Stok_Minimum"]:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
        df[col] = df[col].astype(float if col.startswith("Harga") else int)
    if "Gambar" not in df.columns:
        df["Gambar"] = ""
    else:
        df["Gambar"] = df["Gambar"].fillna("").astype(str)
    df["Nama"] = df["Nama"].fillna("").astype(str)
    df["Kategori"] = df["Kategori"].fillna("").astype(str)
    if "Keterangan" not in df.columns:
        df["Keterangan"] = ""
    return df

def save_data(df):
    df.to_excel(DATA_FILE, index=False)

def ensure_log(path, columns):
    if not os.path.exists(path):
        pd.DataFrame(columns=columns).to_excel(path, index=False)

def append_log(path, rowdict):
    ensure_log(path, list(rowdict.keys()))
    df = pd.read_excel(path, dtype=str) if os.path.exists(path) else pd.DataFrame(columns=list(rowdict.keys()))
    df_new = pd.DataFrame([rowdict], columns=df.columns)
    df_new = df_new.dropna(axis=1, how="all")
    df = pd.concat([df, df_new], ignore_index=True)
    
    # Urutkan kolom agar Kategori berada setelah Nama
    desired_order = ["Tanggal", "ID", "Nama", "Kategori", "Jumlah", 
                     "Harga_Jual", "Harga_Modal", "Total_Harga", 
                     "Sisa_Stok", "User", "No_Invoice", "Metode_Pembayaran"]
    
    # Hanya ambil kolom yang ada di DataFrame
    columns_exist = [col for col in desired_order if col in df.columns]
    # Tambahkan kolom lainnya di akhir
    other_columns = [col for col in df.columns if col not in columns_exist]
    final_order = columns_exist + other_columns
    
    df = df[final_order]
    df.to_excel(path, index=False)

def make_barcode(id_str, nama=None):
    """
    Generate barcode 115x40 px + teks kode barang di bawahnya
    """
    from barcode import get
    from barcode.writer import ImageWriter
    from PIL import Image

    filename = f"{id_str}.png"
    path = os.path.join(BARCODES_DIR, filename)

    writer_options = {
        "module_width": 0.3,
        "module_height": 14,
        "dpi": 600,
        "font_size": 9,          # AKTIFKAN TEKS
        "text_distance": 8,      # jarak teks ke barcode
        "quiet_zone": 2.0
    }

    code = get("code128", str(id_str), writer=ImageWriter())
    tmp_path = path.replace(".png", "_raw.png")
    code.save(tmp_path[:-4], writer_options)

    # resize akhir (sedikit lebih tinggi karena ada teks)
    img = Image.open(tmp_path).convert("RGB")
    img = img.resize((140, 60), Image.LANCZOS)
    img.save(path, "PNG")

    os.remove(tmp_path)
    return path

# --- Simple cart classes for POS ---
class CartItem:
    def __init__(self, id_, name, price, qty=1):
        self.id = str(id_)
        self.name = name
        self.price = float(price)
        self.qty = int(qty)
    @property
    def subtotal(self):
        return self.price * self.qty

class Cart:
    def __init__(self):
        self.items = []
    def add(self, item: CartItem):
        for it in self.items:
            if it.id == item.id:
                it.qty += item.qty
                return
        self.items.append(item)
    def remove(self, id_):
        self.items = [it for it in self.items if it.id != id_]
    def total(self):
        return sum(it.subtotal for it in self.items)
    def clear(self):
        self.items = []

# --- Application ---
class StockApp:
    def __init__(self, root):
        self.root = root
        self.root.title("STOK BARANG JUAL BELI UMA")
        self.root.state("zoomed")
        self.root.configure(bg="#f4f6f8")

        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#f4f6f8")
        style.configure("Card.TFrame", background="#ffffff", relief="flat")
        style.configure("TLabel", background="#f4f6f8", font=("Segoe UI", 10))
        style.configure("Header.TLabel", font=("Segoe UI", 13, "bold"), background="#f4f6f8")
        style.configure("Accent.TButton", font=("Segoe UI", 10), background="#2E86C1", foreground="white")
        style.map("Accent.TButton", background=[('active', '#21618C'), ('!disabled', '#2E86C1')])
        # ====== PERBAIKI DATA LOG_KELUAR ======
        try:
            self.fix_log_keluar_categories()  # Panggil fungsi yang baru dibuat
            # Bersihkan kolom duplikat jika ada
            self.clean_duplicate_columns(LOG_KELUAR)
            
            # ====== TAMBAHKAN DI SINI ======
            # Bersihkan format waktu dari kolom Tanggal (POIN 4)
            self.clean_existing_log_file()
            # ================================
            
        except Exception as e:
            print(f"Warning: Gagal memperbaiki LOG_KELUAR: {e}")
        # ======================================

        self.scan_buffer = ""
        self.scan_timer = None
        self.selected_image_path = ""
        self.in_edit_mode = False

        main = ttk.Frame(self.root, style="TFrame")
        main.pack(fill="both", expand=True, padx=16, pady=12)

        left_col = ttk.Frame(main, style="Card.TFrame")
        left_col.pack(side="left", fill="y", padx=(0,12), pady=6)

        center_col = ttk.Frame(main, style="Card.TFrame")
        center_col.pack(side="left", fill="y", padx=(0,12), pady=6)

        right_col = ttk.Frame(main, style="Card.TFrame")
        right_col.pack(side="left", fill="both", expand=True, pady=6)

        self._build_form(left_col)
        self._build_actions(left_col)
        self._build_image_area(center_col)
        self._build_right_area(right_col)

        self.load_table(show_warning=False)
        self.root.after(200, self.check_low_stock_and_focus)
        self.root.bind_all("<Key>", self._global_keypress)
        self._bind_form_change_events()
                
    def detect_price_errors(self):
        """
        Deteksi kemungkinan kesalahan harga di data historis
        Return: DataFrame dengan item yang perlu direview
        """
        if not os.path.exists(LOG_KELUAR):
            return pd.DataFrame()
        
        try:
            df_stok = ensure_datafile()
            df_keluar = pd.read_excel(LOG_KELUAR, dtype=str)
            
            if df_keluar.empty:
                return pd.DataFrame()
            
            error_items = []
            
            for idx, row in df_keluar.iterrows():
                sid = str(row["ID"]).strip()
                master_row = df_stok[df_stok["ID"].astype(str) == sid]
                
                if master_row.empty:
                    continue
                
                master = master_row.iloc[0]
                
                try:
                    # Harga di log transaksi
                    harga_log = float(str(row.get("Harga_Jual", "0")).replace(",", "").replace(".", ""))
                    # Harga master saat ini
                    harga_master = float(master.get("Harga_Jual", 0))
                    
                    if harga_master <= 0:
                        continue
                    
                    # Deteksi jenis kemungkinan kesalahan
                    is_error, error_type, confidence = self._analyze_price_discrepancy(harga_log, harga_master, row, master)
                    
                    if is_error:
                        error_items.append({
                            'index': idx,
                            'ID': sid,
                            'Nama': row.get('Nama', ''),
                            'Tanggal': row.get('Tanggal', ''),
                            'Harga_Log': harga_log,
                            'Harga_Master': harga_master,
                            'Selisih': harga_master - harga_log,
                            'Selisih_Persen': ((harga_master - harga_log) / harga_master * 100),
                            'Error_Type': error_type,
                            'Confidence': confidence,
                            'Jumlah': row.get('Jumlah', '1'),
                            'Total_Log': row.get('Total_Harga', '0'),
                            'Kategori': row.get('Kategori', '-'),
                            'User': row.get('User', '')
                        })
                        
                except Exception as e:
                    print(f"Error analisis baris {idx}: {e}")
                    continue
            
            return pd.DataFrame(error_items)
        
        except Exception as e:
            print(f"Error detect_price_errors: {e}")
            return pd.DataFrame()

    def _analyze_price_discrepancy(self, harga_log, harga_master, row, master):
        """
        Analisis cerdas: bedakan antara kesalahan input vs kenaikan harga normal
        Return: (is_error, error_type, confidence)
        """
        if harga_master <= 0:
            return False, "", 0
        
        selisih = harga_master - harga_log
        selisih_persen = abs(selisih) / harga_master * 100
        
        # 1. HARGA NOL atau KOSONG
        if harga_log == 0:
            return True, "HARGA NOL", 90
        
        # 2. HARGA TERLALU RENDAH (< 30% dari harga master)
        # (Kemungkinan lupa angka nol: 75000 jadi 7500)
        if harga_log < harga_master * 0.3:
            # Cek apakah harga_log adalah pembagian 10 dari harga_master
            if abs(harga_log * 10 - harga_master) < 1:
                return True, "KEMUNGKINAN KURANG 1 ANGKA NOL", 85
            return True, f"HARGA TERLALU RENDAH ({selisih_persen:.0f}%)", 80
        
        # 3. PERBEDAAN BESAR (> 50%) dengan pola angka spesifik
        if selisih_persen > 50:
            # Cek pola: harga_log adalah kelipatan 1000/5000 (salah input digit)
            is_round_thousand = (harga_log % 1000 == 0) or (harga_log % 5000 == 0)
            is_master_round_thousand = (harga_master % 1000 == 0) or (harga_master % 5000 == 0)
            
            if is_round_thousand and is_master_round_thousand:
                # Contoh: 75000 vs 79000 (salah input 7 jadi 9)
                # Cek apakah hanya berbeda 1-2 digit
                str_log = str(int(harga_log))
                str_master = str(int(harga_master))
                
                if len(str_log) == len(str_master):
                    diff_count = sum(1 for a, b in zip(str_log, str_master) if a != b)
                    if diff_count <= 2:
                        return True, f"SALAH INPUT DIGIT ({selisih_persen:.0f}%)", 75
        
        # 4. HARGA LOG = HARGA MODAL (terbalik input harga modal & jual)
        try:
            harga_modal_master = float(master.get("Harga_Modal", 0))
            if harga_modal_master > 0 and abs(harga_log - harga_modal_master) < 1:
                return True, "HARGA = HARGA MODAL (TERBALIK INPUT)", 95
        except:
            pass
        
        # 5. ANGKA UNIK: harga_log adalah angka berulang (11111, 22222, dll)
        str_log = str(int(harga_log))
        if len(str_log) >= 3 and len(set(str_log)) == 1:  # Semua angka sama
            return True, "ANGKA UNIK BERULANG", 60
        
        # 6. TIDAK ADA KESALAHAN (kenaikan harga normal)
        # Jika selisih < 20%, anggap normal
        if selisih_persen < 20:
            return False, "KENAIKAN HARGA NORMAL", 10
        
        # Default: kemungkinan kecil kesalahan
        return False, "PERBEDAAN TIDAK SIGNIFIKAN", 30

    def review_historical_prices(self):
        """UI untuk review dan perbaikan harga historis secara manual"""
        
        # Deteksi item dengan kemungkinan kesalahan
        error_df = self.detect_price_errors()
        
        if error_df.empty:
            messagebox.showinfo("Info", "✓ Tidak ditemukan kemungkinan kesalahan harga.")
            return
        
        # Buat window review
        review_win = tk.Toplevel(self.root)
        review_win.title(f"Review Harga Historis ({len(error_df)} item perlu review)")
        review_win.geometry("1200x700")
        review_win.transient(self.root)
        
        # Frame utama
        main_frame = ttk.Frame(review_win)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Header
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(header_frame, 
                  text=f"⚠️  DITEMUKAN {len(error_df)} ITEM DENGAN KEMUNGKINAN KESALAHAN HARGA",
                  font=("Segoe UI", 12, "bold"),
                  foreground="#B03A2E").pack(side="left")
        
        ttk.Button(header_frame, text="Export ke Excel", 
                   command=lambda: self.export_error_report(error_df)).pack(side="right", padx=5)
        
        # Treeview untuk menampilkan item
        tree_frame = ttk.Frame(main_frame)
        tree_frame.pack(fill="both", expand=True)
        
        # Scrollbars
        vsb = ttk.Scrollbar(tree_frame, orient="vertical")
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal")
        
        # Treeview
        columns = ("Select", "No", "ID", "Nama", "Tanggal", "Harga_Log", "Harga_Master", 
                   "Selisih", "Error_Type", "Confidence", "Jumlah", "Total_Baru", "Action")
        
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings", 
                            yscrollcommand=vsb.set, xscrollcommand=hsb.set,
                            selectmode="extended", height=15)
        
        # Configure scrollbars
        vsb.config(command=tree.yview)
        hsb.config(command=tree.xview)
        
        # Define headings
        col_config = [
            ("Select", "Pilih", 50),
            ("No", "No", 40),
            ("ID", "ID Barang", 80),
            ("Nama", "Nama Barang", 200),
            ("Tanggal", "Tanggal", 90),
            ("Harga_Log", "Harga Log (Rp)", 100),
            ("Harga_Master", "Harga Master (Rp)", 100),
            ("Selisih", "Selisih (Rp)", 90),
            ("Error_Type", "Jenis Kesalahan", 150),
            ("Confidence", "Tingkat Keyakinan", 100),
            ("Jumlah", "Qty", 50),
            ("Total_Baru", "Total Baru (Rp)", 120),
            ("Action", "Aksi", 80)
        ]
        
        for col_id, heading, width in col_config:
            tree.heading(col_id, text=heading)
            tree.column(col_id, width=width, anchor="center")
        
        # Insert data
        for idx, row in error_df.iterrows():
            # Hitung total baru
            try:
                total_baru = float(row["Jumlah"]) * row["Harga_Master"]
            except:
                total_baru = 0
            
            # Format confidence
            confidence = f"{row['Confidence']}%"
            
            # Warna berdasarkan confidence
            tags = ()
            if row['Confidence'] >= 80:
                tags = ('high',)
            elif row['Confidence'] >= 60:
                tags = ('medium',)
            else:
                tags = ('low',)
            
            values = (
                "□",  # Checkbox placeholder
                idx + 1,
                row["ID"],
                row["Nama"],
                row["Tanggal"],
                f"{row['Harga_Log']:,.0f}",
                f"{row['Harga_Master']:,.0f}",
                f"{row['Selisih']:,.0f}",
                row["Error_Type"],
                confidence,
                row["Jumlah"],
                f"{total_baru:,.0f}",
                "Perbaiki"
            )
            
            item_id = tree.insert("", "end", values=values, tags=tags)
            # Simpan data asli di item
            tree.set(item_id, "raw_data", json.dumps(row.to_dict()))
        
        # Configure tags for coloring
        tree.tag_configure('high', background='#FFE6E6')
        tree.tag_configure('medium', background='#FFF4E6')
        tree.tag_configure('low', background='#F0F8FF')
        
        # Pack tree and scrollbars
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        
        # Checkbox handling
        def toggle_select(event):
            region = tree.identify("region", event.x, event.y)
            if region == "cell":
                column = tree.identify_column(event.x)
                if column == "#1":  # Column Select
                    item = tree.identify_row(event.y)
                    current = tree.set(item, "Select")
                    tree.set(item, "Select", "✓" if current == "□" else "□")
        
        tree.bind("<Button-1>", toggle_select)
        
        # Action button handling
        def on_action_click(event):
            region = tree.identify("region", event.x, event.y)
            if region == "cell":
                column = tree.identify_column(event.x)
                if column == "#13":  # Column Action
                    item = tree.identify_row(event.y)
                    raw_data = json.loads(tree.set(item, "raw_data"))
                    self.show_item_detail(review_win, raw_data, tree, item)
        
        tree.bind("<Double-1>", on_action_click)
        
        # Control panel
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill="x", pady=(10, 0))
        
        # Select all/none
        def select_all():
            for item in tree.get_children():
                tree.set(item, "Select", "✓")
        
        def select_none():
            for item in tree.get_children():
                tree.set(item, "Select", "□")
        
        def select_high_confidence():
            for item in tree.get_children():
                tags = tree.item(item, "tags")
                if 'high' in tags:
                    tree.set(item, "Select", "✓")
        
        ttk.Button(control_frame, text="Pilih Semua", command=select_all).pack(side="left", padx=2)
        ttk.Button(control_frame, text="Batal Pilih", command=select_none).pack(side="left", padx=2)
        ttk.Button(control_frame, text="Pilih Keyakinan Tinggi", command=select_high_confidence).pack(side="left", padx=2)
        
        # Action buttons
        action_frame = ttk.Frame(control_frame)
        action_frame.pack(side="right")
        
        def apply_fixes():
            selected_items = []
            for item in tree.get_children():
                if tree.set(item, "Select") == "✓":
                    raw_data = json.loads(tree.set(item, "raw_data"))
                    selected_items.append(raw_data)
            
            if not selected_items:
                messagebox.showwarning("Peringatan", "Tidak ada item yang dipilih.")
                return
            
            # Konfirmasi final
            confirm_msg = f"Perbaiki {len(selected_items)} item yang dipilih?\n\n"
            confirm_msg += "PERINGATAN:\n"
            confirm_msg += "• Harga historis akan diubah permanen\n"
            confirm_msg += "• Backup otomatis akan dibuat\n"
            confirm_msg += "• Pastikan ini benar-benar kesalahan input\n"
            
            if messagebox.askyesno("Konfirmasi Perbaikan", confirm_msg):
                success = self.apply_price_fixes(selected_items)
                if success:
                    messagebox.showinfo("Berhasil", f"{len(selected_items)} item telah diperbaiki.")
                    review_win.destroy()
                    # Refresh jika perlu
                    if hasattr(self, 'load_table'):
                        self.load_table()
        
        def cancel_review():
            review_win.destroy()
        
        ttk.Button(action_frame, text="Terapkan Perbaikan", 
                   command=apply_fixes, style="Accent.TButton").pack(side="left", padx=5)
        ttk.Button(action_frame, text="Batal", command=cancel_review).pack(side="left", padx=5)

    def show_item_detail(self, parent_window, raw_data, tree, item_id):
        """Tampilkan detail item untuk review manual"""
        detail_win = tk.Toplevel(parent_window)
        detail_win.title("Detail Item")
        detail_win.geometry("500x400")
        detail_win.transient(parent_window)
        
        # Frame content
        content = ttk.Frame(detail_win, padding=20)
        content.pack(fill="both", expand=True)
        
        # Info item
        ttk.Label(content, text="📋 DETAIL ITEM", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 10))
        
        info_text = f"""
        ID: {raw_data['ID']}
        Nama: {raw_data['Nama']}
        Tanggal: {raw_data['Tanggal']}
        Kategori: {raw_data['Kategori']}
        User: {raw_data['User']}
        
        ─────────────────────────────
        
        Harga di Log: Rp {raw_data['Harga_Log']:,.0f}
        Harga Master: Rp {raw_data['Harga_Master']:,.0f}
        Selisih: Rp {raw_data['Selisih']:,.0f} ({raw_data['Selisih_Persen']:.1f}%)
        
        Jumlah: {raw_data['Jumlah']} unit
        Total Log: Rp {float(raw_data['Total_Log']):,.0f}
        Total Baru: Rp {float(raw_data['Jumlah']) * raw_data['Harga_Master']:,.0f}
        
        ─────────────────────────────
        
        Jenis Kesalahan: {raw_data['Error_Type']}
        Tingkat Keyakinan: {raw_data['Confidence']}%
        """
        
        ttk.Label(content, text=info_text, justify="left", font=("Segoe UI", 10)).pack(anchor="w", pady=10)
        
        # Action buttons
        btn_frame = ttk.Frame(content)
        btn_frame.pack(fill="x", pady=(20, 0))
        
        def mark_as_error():
            tree.set(item_id, "Select", "✓")
            detail_win.destroy()
        
        def mark_as_normal():
            tree.set(item_id, "Select", "□")
            # Update tag
            tree.item(item_id, tags=('normal',))
            tree.tag_configure('normal', background='#F0F0F0')
            detail_win.destroy()
        
        def view_in_main_app():
            # Cari item di aplikasi utama
            self.root.deiconify()
            self.search_var.set(raw_data['ID'])
            self.search_item()
            detail_win.destroy()
        
        ttk.Button(btn_frame, text="✅ Tandai untuk Perbaikan", 
                   command=mark_as_error, width=25).pack(pady=5)
        ttk.Button(btn_frame, text="❌ Tandai sebagai Normal", 
                   command=mark_as_normal, width=25).pack(pady=5)
        ttk.Button(btn_frame, text="🔍 Lihat di Aplikasi Utama", 
                   command=view_in_main_app, width=25).pack(pady=5)
        ttk.Button(btn_frame, text="Tutup", 
                   command=detail_win.destroy, width=25).pack(pady=5)
    def apply_price_fixes(self, items_to_fix):
        """Terapkan perbaikan harga ke file barang_keluar"""
        try:
            # Baca data barang_keluar
            df_keluar = pd.read_excel(LOG_KELUAR, dtype=str)
            
            if df_keluar.empty:
                return False
            
            # Backup file
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = LOG_KELUAR.replace(".xlsx", f"_backup_{timestamp}.xlsx")
            shutil.copy2(LOG_KELUAR, backup_path)
            
            changes_made = 0
            changes_log = []
            
            # Update each selected item
            for item in items_to_fix:
                idx = item['index']
                
                if idx >= len(df_keluar):
                    continue
                
                # Update harga jual
                old_price = df_keluar.at[idx, "Harga_Jual"]
                new_price = f"{item['Harga_Master']:.2f}"
                df_keluar.at[idx, "Harga_Jual"] = new_price
                
                # Update harga modal jika ada
                if "Harga_Modal" in df_keluar.columns:
                    try:
                        df_stok = ensure_datafile()
                        master_row = df_stok[df_stok["ID"].astype(str) == item['ID']]
                        if not master_row.empty:
                            new_modal = float(master_row.iloc[0]["Harga_Modal"])
                            df_keluar.at[idx, "Harga_Modal"] = f"{new_modal:.2f}"
                    except:
                        pass
                
                # Hitung ulang total
                try:
                    jumlah = float(str(df_keluar.at[idx, "Jumlah"]).replace(",", ""))
                    total_baru = jumlah * item['Harga_Master']
                    df_keluar.at[idx, "Total_Harga"] = f"{total_baru:.2f}"
                except:
                    pass
                
                # Log perubahan
                changes_log.append({
                    'ID': item['ID'],
                    'Nama': item['Nama'],
                    'Tanggal': item['Tanggal'],
                    'Harga_Lama': old_price,
                    'Harga_Baru': new_price,
                    'Error_Type': item['Error_Type']
                })
                
                changes_made += 1
            
            # Simpan perubahan
            df_keluar.to_excel(LOG_KELUAR, index=False)
            
            # Simpan log perubahan
            log_df = pd.DataFrame(changes_log)
            log_path = os.path.join(LAPORAN_DIR, f"price_fix_log_{timestamp}.xlsx")
            log_df.to_excel(log_path, index=False)
            
            print(f"✅ {changes_made} item diperbaiki. Backup: {backup_path}")
            print(f"📝 Log perubahan: {log_path}")
            
            return True
        
        except Exception as e:
            messagebox.showerror("Error", f"Gagal menerapkan perbaikan:\n{str(e)}")
            import traceback
            traceback.print_exc()
            return False

    def export_error_report(self, error_df):
        """Export laporan kesalahan harga ke Excel"""
        try:
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            report_path = os.path.join(LAPORAN_DIR, f"harga_error_report_{timestamp}.xlsx")
            
            # Format untuk Excel
            export_df = error_df.copy()
            export_df['Harga_Log'] = export_df['Harga_Log'].apply(lambda x: f"Rp {x:,.0f}")
            export_df['Harga_Master'] = export_df['Harga_Master'].apply(lambda x: f"Rp {x:,.0f}")
            export_df['Selisih'] = export_df['Selisih'].apply(lambda x: f"Rp {x:,.0f}")
            export_df['Total_Baru'] = (export_df['Jumlah'].astype(float) * export_df['Harga_Master'].astype(float)).apply(lambda x: f"Rp {x:,.0f}")
            
            export_df.to_excel(report_path, index=False)
            
            messagebox.showinfo("Berhasil", f"Laporan disimpan di:\n{report_path}")
            
            # Coba buka file
            try:
                os.startfile(report_path)
            except:
                pass
        
        except Exception as e:
            messagebox.showerror("Error", f"Gagal export laporan:\n{str(e)}")
    
    def _clean_price(self, value):
        if isinstance(value, str):
            value = value.replace('Rp', '').replace('rp', '').replace('.', '').replace(',', '').replace(' ', '')
        try:
            return float(value)
        except Exception:
            return 0.0
        
    def fix_log_keluar_categories(self):
        """Memperbaiki data LOG_KELUAR yang tidak memiliki kolom Kategori"""
        if not os.path.exists(LOG_KELUAR):
            return
        
        try:
            df_log = pd.read_excel(LOG_KELUAR, dtype=str)
            
            # Periksa apakah kolom Kategori sudah ada
            if "Kategori" in df_log.columns:
                # Kategori sudah ada, pastikan format dan isi benar
                # Bersihkan nilai NaN
                df_log["Kategori"] = df_log["Kategori"].fillna("-")
                
                # Hapus kolom duplikat jika ada
                cols_to_drop = []
                for col in df_log.columns:
                    if col.endswith('_x') or col.endswith('_y') or col.endswith('_master') or col.endswith('_existing'):
                        cols_to_drop.append(col)
                
                if cols_to_drop:
                    df_log = df_log.drop(columns=cols_to_drop)
                
                # Pastikan tidak ada kolom duplikat
                df_log = df_log.loc[:, ~df_log.columns.duplicated()]
                
                df_log.to_excel(LOG_KELUAR, index=False)
                print(f"Data LOG_KELUAR sudah memiliki kolom Kategori. {len(df_log)} baris tersimpan.")
                return True
            else:
                # Kategori belum ada, ambil dari data stok
                df_stok = ensure_datafile()[["ID", "Kategori"]]
                df_log["ID"] = df_log["ID"].astype(str)
                df_stok["ID"] = df_stok["ID"].astype(str)
                
                # Merge untuk mendapatkan kategori
                df_merged = df_log.merge(df_stok, on="ID", how="left")
                
                # Hapus kolom duplikat setelah merge
                cols_to_drop = []
                for col in df_merged.columns:
                    if col.endswith('_x') or col.endswith('_y') or col.endswith('_master'):
                        cols_to_drop.append(col)
                
                if cols_to_drop:
                    df_merged = df_merged.drop(columns=cols_to_drop)
                
                # Pastikan kolom Kategori ada
                if "Kategori" not in df_merged.columns:
                    # Coba cari kolom dengan nama serupa
                    for col in df_merged.columns:
                        if "kategori" in col.lower() and col != "Kategori":
                            df_merged = df_merged.rename(columns={col: "Kategori"})
                            break
                    else:
                        df_merged["Kategori"] = "-"
                
                # Isi nilai kosong
                df_merged["Kategori"] = df_merged["Kategori"].fillna("-")
                
                # Urutkan kolom
                desired_order = ["Tanggal", "ID", "Nama", "Kategori", "Jumlah", 
                               "Harga_Jual", "Harga_Modal", "Total_Harga", 
                               "Sisa_Stok", "User", "No_Invoice", "Metode_Pembayaran"]
                
                columns_exist = [col for col in desired_order if col in df_merged.columns]
                other_columns = [col for col in df_merged.columns if col not in columns_exist]
                final_order = columns_exist + other_columns
                
                df_merged = df_merged[final_order]
                
                # Simpan kembali
                df_merged.to_excel(LOG_KELUAR, index=False)
                print(f"Kolom 'Kategori' ditambahkan ke LOG_KELUAR. {len(df_merged)} baris tersimpan.")
                
                return True
        except Exception as e:
            print(f"Gagal memperbaiki LOG_KELUAR: {e}")
            return False
        
    def fix_missing_categories(self):
        """Memperbaiki data barang_keluar yang tidak memiliki kategori"""
        if not os.path.exists(LOG_KELUAR):
            return
        
        df_keluar = pd.read_excel(LOG_KELUAR, dtype=str)
        df_stok = ensure_datafile()[["ID", "Kategori"]]
        
        # Pastikan ID string
        df_keluar["ID"] = df_keluar["ID"].astype(str)
        df_stok["ID"] = df_stok["ID"].astype(str)
        
        if "Tanggal" in df_keluar.columns:
                # Hapus waktu, ambil hanya tanggal (10 karakter pertama: dd-mm-yyyy)
                def clean_date(date_str):
                    if pd.isna(date_str) or date_str == "":
                        return date_str
                    # Jika ada spasi, ambil bagian pertama (tanggal)
                    date_str = str(date_str).strip()
                    if " " in date_str:
                        return date_str.split(" ")[0]
                    return date_str 
                df_keluar["Tanggal"] = df_keluar["Tanggal"].apply(clean_date)
        # Merge untuk mendapatkan kategori
        merged = df_keluar.merge(df_stok, on="ID", how="left", suffixes=('', '_master'))
        
        # Update kategori yang kosong
        if "Kategori" in merged.columns:
            # Jika kolom Kategori sudah ada tapi kosong
            mask = (merged["Kategori"].isna()) | (merged["Kategori"] == "")
            merged.loc[mask, "Kategori"] = merged.loc[mask, "Kategori_master"]
        
        # Hapus kolom helper
        if "Kategori_master" in merged.columns:
            merged = merged.drop(columns=["Kategori_master"])
        
        # Simpan kembali
        merged.to_excel(LOG_KELUAR, index=False)
        print(f"Data barang_keluar diperbaiki. {len(merged)} baris tersimpan.")
        
    def clean_and_fix_log_keluar(self):
        """Membersihkan dan memperbaiki file barang_keluar.xlsx"""
        if not os.path.exists(LOG_KELUAR):
            return
        
        try:
            # Baca data
            df = pd.read_excel(LOG_KELUAR, dtype=object)
            
            # 1. Hapus kolom duplikat
            cols_to_drop = []
            for col in df.columns:
                if any(col.endswith(suffix) for suffix in ['_x', '_y', '_master', '_existing', 'Unnamed']):
                    cols_to_drop.append(col)
            
            if cols_to_drop:
                df = df.drop(columns=cols_to_drop)
            
            # 2. Pastikan tidak ada kolom duplikat
            df = df.loc[:, ~df.columns.duplicated()]
            
            # 3. Cari dan standarisasi kolom Kategori
            kategori_found = False
            for col in df.columns:
                if "kategori" in str(col).lower():
                    if col != "Kategori":
                        df = df.rename(columns={col: "Kategori"})
                    kategori_found = True
                    break
            
            if not kategori_found:
                # Ambil dari data stok
                df_stok = ensure_datafile()[["ID", "Kategori"]]
                df["ID"] = df["ID"].astype(str)
                df_stok["ID"] = df_stok["ID"].astype(str)
                df = df.merge(df_stok, on="ID", how="left")
            
            # 4. Isi nilai kosong
            if "Kategori" in df.columns:
                df["Kategori"] = df["Kategori"].fillna("-")
            
            # 5. Urutkan kolom sesuai standar
            standard_columns = ["Tanggal", "ID", "Nama", "Kategori", "Jumlah", 
                              "Harga_Jual", "Harga_Modal", "Total_Harga", 
                              "Sisa_Stok", "User", "No_Invoice", "Metode_Pembayaran"]
            
            # Ambil kolom yang ada
            existing_columns = [col for col in standard_columns if col in df.columns]
            other_columns = [col for col in df.columns if col not in existing_columns]
            final_order = existing_columns + other_columns
            
            df = df[final_order]
            
            # 6. Simpan
            df.to_excel(LOG_KELUAR, index=False)
            print(f"File {LOG_KELUAR} berhasil dibersihkan dan diperbaiki.")
            
        except Exception as e:
            print(f"Gagal membersihkan {LOG_KELUAR}: {e}")
            
    def clean_duplicate_columns(self, file_path):
        """Membersihkan kolom duplikat di file Excel"""
        if not os.path.exists(file_path):
            return
        
        try:
            df = pd.read_excel(file_path, dtype=str)
            
            # Hapus kolom dengan suffix _x, _y, _master
            cols_to_drop = []
            for col in df.columns:
                if any(col.endswith(suffix) for suffix in ['_x', '_y', '_master', '_existing']):
                    cols_to_drop.append(col)
            
            if cols_to_drop:
                df = df.drop(columns=cols_to_drop)
            
            # Pastikan tidak ada kolom duplikat
            df = df.loc[:, ~df.columns.duplicated()]
            
            # Jika ada kolom "Kategori" yang kosong, isi dengan "-"
            if "Kategori" in df.columns:
                df["Kategori"] = df["Kategori"].fillna("-")
            
            df.to_excel(file_path, index=False)
            print(f"File {file_path} dibersihkan dari kolom duplikat.")
            
        except Exception as e:
            print(f"Gagal membersihkan kolom duplikat di {file_path}: {e}")
            
    def clean_existing_log_file(self):
        """
        Membersihkan file LOG_KELUAR yang sudah ada (dijalankan sekali saat inisialisasi)
        Hapus format waktu dari kolom Tanggal
        """
        if not os.path.exists(LOG_KELUAR):
            return
        
        try:
            df = pd.read_excel(LOG_KELUAR, dtype=str)
            
            # Bersihkan kolom Tanggal
            if "Tanggal" in df.columns:
                def clean_existing_date(date_str):
                    if pd.isna(date_str) or str(date_str).strip() == "":
                        return date_str
                    
                    date_str = str(date_str).strip()
                    
                    # Hapus waktu jika ada format: "dd-mm-yyyy hh:mm:ss"
                    if " " in date_str:
                        # Ambil bagian tanggal saja
                        return date_str.split(" ")[0]
                    
                    # Hapus waktu jika ada format: "dd-mm-yyyyhh:mm:ss" (tanpa spasi)
                    # Cari pola tanggal dd-mm-yyyy
                    import re
                    date_pattern = r'\d{2}-\d{2}-\d{4}'
                    match = re.search(date_pattern, date_str)
                    if match:
                        return match.group()
                    
                    return date_str
                
                df["Tanggal"] = df["Tanggal"].apply(clean_existing_date)
                
            # Simpan kembali
            df.to_excel(LOG_KELUAR, index=False)
            print(f"✓ File {LOG_KELUAR} dibersihkan dari format waktu.")
            
        except Exception as e:
            print(f"✗ Gagal membersihkan {LOG_KELUAR}: {e}")

    def _build_form(self, parent):
        ttk.Label(parent, text="Input Barang", style="Header.TLabel").pack(anchor="w", pady=(8,4))
        self.entries = {}
        pad = {'padx':8, 'pady':6}
        for f in FIELDS:
            row = ttk.Frame(parent, style="TFrame"); row.pack(fill="x", **pad)
            label_text = DISPLAY_LABELS.get(f, f)
            lbl = ttk.Label(row, text=label_text, width=14, anchor="w", style="TLabel"); lbl.pack(side="left")
            if f == "Keterangan":
                txt = tk.Text(row, width=34, height=4, font=("Segoe UI",10)); txt.pack(side="left"); self.entries[f] = txt
            elif f == "Gambar":
                btn = ttk.Button(row, text="Pilih Gambar...", command=self.browse_image); btn.pack(side="left"); self.entries[f] = btn
            elif f == "ID":
                ent = ttk.Entry(row, width=36); ent.pack(side="left"); ent.config(state="normal"); ent.delete(0,"end"); ent.insert(0, gen_id()); ent.config(state="readonly"); self.entries[f]=ent
            elif f == "Jenis":
                cmb = ttk.Combobox(row, values=["Barang PMB", "Barang Jual Beli", "Barang Promosi"], state="readonly", width=34)
                cmb.pack(side="left"); cmb.set("Pilih Jenis Barang"); self.entries[f] = cmb
            else:
                ent = ttk.Entry(row, width=36); ent.pack(side="left"); self.entries[f]=ent
                
    def show_laporan_menu(self, widget):
        menu = tk.Menu(self.root, tearoff=0)

        menu.add_command(
            label="Laporan Barang Keluar",
            command=self.export_keluar_report
        )

        menu.add_separator()

        menu.add_command(
            label="Laporan Keuntungan (PDF)",
            command=self.export_laporan_keuntungan_pdf
        )

        menu.add_command(
            label="Laporan Keuntungan (Excel)",
            command=self.export_laporan_keuntungan_excel
        )

        # tampilkan menu tepat di bawah tombol
        x = widget.winfo_rootx()
        y = widget.winfo_rooty() + widget.winfo_height()
        menu.tk_popup(x, y)

    def _build_actions(self, parent):
        ttk.Label(parent, text="Aksi", style="Header.TLabel").pack(anchor="w", pady=(8,4))
        box = ttk.Frame(parent, style="TFrame"); box.pack(fill="x", padx=8)
        ttk.Button(box, text="🔍 Review Harga Historis", command=self.review_historical_prices, style="Accent.TButton").pack(fill="x", pady=4)
        self.add_button = ttk.Button(box, text="Tambah Barang", command=self.add_item, style="Accent.TButton"); self.add_button.pack(fill="x", pady=(6,6))
        self.update_button = ttk.Button(box, text="Update Barang", command=self.update_item); self.update_button.pack(fill="x", pady=4)
        self.delete_button = ttk.Button(box, text="Hapus Barang", command=self.delete_item); self.delete_button.pack(fill="x", pady=4)
        self.take_button = ttk.Button(box, text="Ambil Barang", command=self.take_item); self.take_button.pack(fill="x", pady=4)
        ttk.Button(box, text="Tampil Barcode", command=self.open_barcode).pack(fill="x", pady=4)
        ttk.Button(box, text="Buat Ulang Barcode", command=self.regen_barcode).pack(fill="x", pady=4)
        ttk.Button(box, text="Export PDF Stok (Gambar)", command=self.export_stock_pdf).pack(fill="x", pady=4)
        ttk.Button(box, text="Export PDF Stok (Ringkas)", command=self.export_stock_summary_pdf).pack(fill="x", pady=4)
        #ttk.Button(box, text="Export Laporan Keluar", command=self.export_keluar_report).pack(fill="x", pady=4)
        #ttk.Button(box, text="Export Laporan Keuntungan (Excel)", command=self.export_laporan_keuntungan_excel).pack(fill="x", pady=4)
        #ttk.Button(box, text="Export Laporan Keuntungan (PDF)", command=self.export_laporan_keuntungan_pdf).pack(fill="x", pady=4)
        # Di method _build_actions() atau di menu laporan:
        btn_laporan = ttk.Button(box, text="Laporan ▼")
        btn_laporan.pack(fill="x", pady=6)
        btn_laporan.config(
            command=lambda w=btn_laporan: self.show_laporan_menu(w)
        )
        ttk.Button(box, text="Kasir (POS)", command=self.open_cashier, style="Accent.TButton").pack(fill="x", pady=(8,4))
        ttk.Button(box, text="Refresh Form", command=self.on_clear_clicked).pack(fill="x", pady=4)
        self._set_edit_mode(False); self._update_buttons_state()

    def _build_image_area(self, parent):
        ttk.Label(parent, text="TAMPILAN GAMBAR", style="Header.TLabel").pack(anchor="w", pady=(8,6))
        self.img_label = ttk.Label(parent, text="(tidak ada gambar)", relief="solid", width=16, anchor="center"); self.img_label.pack(padx=12, pady=12)
        self._tkimg = None


    def _build_right_area(self, parent):
        header = ttk.Frame(parent, style="TFrame"); header.pack(fill="x", padx=8, pady=(8,4))
        title_lbl = ttk.Label(header, text="📦  Tabel Barang", style="Header.TLabel"); title_lbl.pack(side="left", anchor="w")
        search_frame = ttk.Frame(header, style="TFrame"); search_frame.pack(side="right", anchor="e")
        self.search_var = tk.StringVar(); self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30); self.search_entry.pack(side="left", padx=(0,6))
        search_btn = ttk.Button(search_frame, text="Cari", command=self.search_item, style="Accent.TButton"); search_btn.pack(side="left")
        ttk.Label(header, text="  (Scanner: otomatis tanpa Enter)", background="#f4f6f8").pack(side="right", padx=(6,0))
        # === FILTER JENIS BARANG DI BAWAH PENCARIAN ===
        filter_frame = ttk.Frame(parent)
        filter_frame.pack(anchor="e", padx=8, pady=(4,6))
        ttk.Label(filter_frame, text="Filter Jenis Barang:", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0,6))
        self.filter_jenis_var = tk.StringVar()
        self.filter_jenis_combo = ttk.Combobox(
            filter_frame,
            textvariable=self.filter_jenis_var,
            values=["Semua Jenis", "Barang PMB", "Barang Jual Beli", "Barang Promosi"],
            state="readonly",
            width=25
        )
        self.filter_jenis_combo.pack(side="left")
        self.filter_jenis_combo.set("Semua Jenis")
        # Ketika dipilih → filter tabel
        self.filter_jenis_combo.bind("<<ComboboxSelected>>", lambda e: self.filter_by_jenis())
        cols = FIELDS[:-1]
        frame = ttk.Frame(parent, style="TFrame")
        frame.pack(fill="both", expand=True, padx=8, pady=(0,8))

        self.tree = ttk.Treeview(
            frame,
            columns=cols,
            show="headings",
            selectmode="browse",
            height=18
        )
        for c in cols:
            column_titles = {
                "ID": "Kode",
                "Nama": "Nama Barang",
                "Harga_Jual": "Harga Jual",
                "Stok": "Stok",
                "Stok_Minimum": "Batas Barang",
                "Harga_Modal" : "Harga Modal"
                }
            title = column_titles.get(c, c)
            self.tree.heading(c, text=title)
            if c == "Nama":
                self.tree.column(c, width=260, anchor="w", stretch=False)
            elif c in ("Harga_Jual", "Harga_Modal"):
                self.tree.column(c, width=140, anchor="e", stretch=False)
            elif c in ("Stok", "Stok_Minimum"):
                self.tree.column(c, width=110, anchor="center", stretch=False)
            else:
                self.tree.column(c, width=150, anchor="center", stretch=False)

        # Vertical scrollbar on the right
        vs = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        vs.pack(side="right", fill="y")

        # Horizontal scrollbar on the bottom
        hs = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        hs.pack(side="bottom", fill="x")

        # Connect treeview to scrollbars
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)

        # Place tree to the left and allow it to expand into remaining space
        self.tree.pack(side="left", fill="both", expand=True); vs.pack(side="right", fill="y"); hs.pack(side="bottom", fill="x")
        self.tree.bind("<<TreeviewSelect>>", self.on_table_select)
        self.tree.tag_configure("low", background="#ffecec")

    # Image handling
    def browse_image(self):
        path = filedialog.askopenfilename(title="Pilih gambar", filetypes=[("Image files","*.png;*.jpg;*.jpeg;*.bmp")])
        if not path: return
        dest = os.path.join(IMAGES_DIR, os.path.basename(path))
        try: shutil.copyfile(path, dest); self.selected_image_path = dest
        except Exception: self.selected_image_path = path
        self._display_image(self.selected_image_path); self._update_buttons_state()

    def _display_image(self, path):
        try:
            if not path or not isinstance(path, str) or not os.path.exists(path):
                self._tkimg = None; self.img_label.config(image="", text="(tidak ada gambar)"); return
            img = Image.open(path).convert("RGB"); img = img.resize(UI_IMG_SIZE, Image.LANCZOS)
            self._tkimg = ImageTk.PhotoImage(img); self.img_label.config(image=self._tkimg, text="")
        except Exception:
            self._tkimg = None; self.img_label.config(image="", text="(gagal muat gambar)")

    # Table load/search
    def load_table(self, show_warning=False):
        for r in self.tree.get_children(): self.tree.delete(r)
        df = ensure_datafile(); lows = []
        for _, row in df.iterrows():
            vals = [ (format_rupiah(row.get(c,"")) if str(c).lower().startswith("harga") else row.get(c,"")) for c in FIELDS[:-1] ]
            iid = self.tree.insert("", "end", values=vals)
            try:
                if int(row.get("Stok",0)) <= int(row.get("Stok_Minimum",0)):
                    self.tree.item(iid, tags=("low",)); lows.append(f"{row.get('Nama','')} (Stok:{row.get('Stok',0)})")
            except Exception:
                pass
        if show_warning and lows:
            self.root.after(120, lambda: messagebox.showwarning("Peringatan Stok Rendah", "Beberapa barang stok di bawah minimum:\n" + "\n".join(lows)))
            self.root.after(700, self._safe_focus_search)
        # === AUTO SIZE KOLOM BERDASARKAN ISI ===
        autosize_treeview_columns(self.tree, df, FIELDS[:-1])

    def search_item(self):
        key = self.search_var.get().strip()
        if not key: self.load_table(); return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        res = df[df["ID"].astype(str).str.contains(key, na=False) | df["Nama"].str.contains(key, case=False, na=False)]
        for r in self.tree.get_children(): self.tree.delete(r)
        for _, row in res.iterrows():
            vals = [ (format_rupiah(row.get(c,"")) if str(c).lower().startswith("harga") else row.get(c,"")) for c in FIELDS[:-1] ]
            iid = self.tree.insert("", "end", values=vals)
            try:
                if int(row.get("Stok",0)) <= int(row.get("Stok_Minimum",0)):
                    self.tree.item(iid, tags=("low",))
            except Exception:
                pass
        if len(res) == 1:
            p = res.iloc[0]["Gambar"]
            if p: self._display_image(p)

    def filter_by_jenis(self):
        jenis = self.filter_jenis_var.get()
        df = ensure_datafile()
        if jenis != "Semua Jenis":
            df = df[df["Jenis"] == jenis]
        # refresh tabel
        for r in self.tree.get_children():
            self.tree.delete(r)
        for _, row in df.iterrows():
            vals = [
                (format_rupiah(row.get(c, "")) if str(c).lower().startswith("harga") else row.get(c, ""))
                for c in FIELDS[:-1]
            ]
            iid = self.tree.insert("", "end", values=vals)

            # highlight low stock
            try:
                if int(row.get("Stok", 0)) <= int(row.get("Stok_Minimum", 0)):
                    self.tree.item(iid, tags=("low",))
            except:
                pass
    # Form collect/clear
    def _collect_form(self):
        d = {}
        for f in FIELDS:
            if f == "Keterangan":
                d[f] = self.entries[f].get("1.0", "end").strip()
            elif f == "Gambar":
                d[f] = getattr(self, "selected_image_path", "")
            else:
                d[f] = self.entries[f].get().strip()
        return d

    
    def clear_form(self, preserve_jenis=False):
        """
        Clear form fields.
        By default (preserve_jenis=False) the 'Jenis' combobox will be reset to the placeholder
        'Pilih Jenis Barang' so it appears the same as when the app starts.
        If preserve_jenis=True, the combobox value won't be changed.
        """
        for f in FIELDS:
            if f == "Keterangan":
                self.entries[f].delete("1.0", "end")
            elif f == "ID":
                ent = self.entries["ID"]
                ent.config(state="normal")
                ent.delete(0, "end")
                ent.insert(0, gen_id())
                ent.config(state="readonly")
            elif f == "Gambar":
                self.selected_image_path = ""
            elif f == "Jenis":
                try:
                    if preserve_jenis:
                        pass
                    else:
                        self.entries["Jenis"].set("Pilih Jenis Barang")
                except Exception:
                    try:
                        if not preserve_jenis:
                            self.entries["Jenis"].delete(0, "end")
                            self.entries["Jenis"].insert(0, "Pilih Jenis Barang")
                    except:
                        pass
            else:
                try:
                    self.entries[f].delete(0, "end")
                except:
                    pass

        self._tkimg = None
        self.img_label.config(image="", text="(tidak ada gambar)")
        self.scan_buffer = ""
        self._set_edit_mode(False)
        self._update_buttons_state()


    def on_clear_clicked(self):
        # Manual refresh: reset Jenis to placeholder so the user sees default suggestion.
        self.clear_form()
        try:
            self.entries["Jenis"].set("Pilih Jenis Barang")
        except:
            pass
        self.load_table(show_warning=False)

    # CRUD operations
    def add_item(self):
        if self.in_edit_mode:
            messagebox.showwarning("Mode Edit", "Sedang dalam mode edit. Selesaikan edit terlebih dahulu."); return
        d = self._collect_form()
        if not d["Nama"] or not d["Kategori"] or d["Stok"]=="" or d["Harga_Jual"]=="":
            messagebox.showwarning("Peringatan", "Nama, Kategori, Stok, dan Harga Jual harus diisi!"); return
        if not d["Gambar"]:
            messagebox.showwarning("Peringatan", "Gambar wajib dipilih sebelum menyimpan!"); return
        d["Harga_Jual"] = self._clean_price(d["Harga_Jual"]) if d.get("Harga_Jual","")!="" else 0.0
        d["Harga_Modal"] = self._clean_price(d["Harga_Modal"]) if d.get("Harga_Modal","")!="" else 0.0
        try: d["Stok"] = int(d["Stok"])
        except: d["Stok"] = 0
        try: d["Stok_Minimum"] = int(d["Stok_Minimum"]) if d["Stok_Minimum"]!="" else 0
        except: d["Stok_Minimum"] = 0
        d["ID"] = str(d.get("ID") or gen_id())
        if d["Gambar"] and os.path.exists(d["Gambar"]):
            dest = os.path.join(IMAGES_DIR, os.path.basename(d["Gambar"]))
            try: shutil.copyfile(d["Gambar"], dest); d["Gambar"] = dest
            except: pass
        df = ensure_datafile()
        new_row = pd.DataFrame([d], columns=df.columns); new_row = new_row.dropna(axis=1, how="all")
        df = pd.concat([df, new_row], ignore_index=True)
        for col in ["Harga_Modal","Harga_Jual","Stok","Stok_Minimum"]:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            df[col] = df[col].astype(float if col.startswith("Harga") else int)
        df["Gambar"] = df["Gambar"].fillna("").astype(str)
        save_data(df); make_barcode(d["ID"], d["Nama"])
        messagebox.showinfo("Sukses", f"Barang '{d['Nama']}' berhasil ditambahkan."); self.clear_form(); self.load_table(show_warning=True)

    def update_item(self):
        d = self._collect_form(); sid = d["ID"]
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang dari tabel terlebih dahulu."); return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        if sid not in df["ID"].values:
            messagebox.showwarning("Peringatan", "ID tidak ditemukan."); return
        idx = df.index[df["ID"] == sid][0]
        try: old_stock = int(df.at[idx, "Stok"])
        except: old_stock = 0
        try: old_harga_jual = float(df.at[idx, "Harga_Jual"])
        except: old_harga_jual = 0.0
        try: old_harga_modal = float(df.at[idx, "Harga_Modal"])
        except: old_harga_modal = 0.0
        old_name = str(df.at[idx, "Nama"])

        for f in FIELDS:
            if f == "ID": continue
            if f == "Gambar":
                if d["Gambar"] and os.path.exists(d["Gambar"]):
                    dest = os.path.join(IMAGES_DIR, os.path.basename(d["Gambar"]))
                    try: shutil.copyfile(d["Gambar"], dest); df.at[idx, "Gambar"] = dest
                    except: df.at[idx, "Gambar"] = d["Gambar"]
            else:
                val = d[f]
                if f in ("Harga_Jual","Harga_Modal"):
                    val = self._clean_price(val)
                if f in ("Stok","Stok_Minimum"):
                    try: val = int(val)
                    except: val = 0
                df.at[idx, f] = val

        for col in ["Harga_Modal","Harga_Jual","Stok","Stok_Minimum"]:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            df[col] = df[col].astype(float if col.startswith("Harga") else int)
        save_data(df)

        try: new_stock = int(df.at[idx, "Stok"])
        except: new_stock = old_stock
        try: new_harga_jual = float(df.at[idx, "Harga_Jual"])
        except: new_harga_jual = old_harga_jual
        try: new_harga_modal = float(df.at[idx, "Harga_Modal"])
        except: new_harga_modal = old_harga_modal

        diff = new_stock - old_stock
        now = datetime.datetime.now().strftime("%d-%m-%Y")

        if diff == 0:
            pass
        elif diff > 0:
            pass
        else:
            removed = abs(diff)
            total = removed * new_harga_jual
            log = {
                "Tanggal": now,
                "ID": sid,
                "Nama": str(df.at[idx, "Nama"]),
                "Kategori": df.at[idx, "Kategori"], 
                "Jumlah": str(removed),
                "Harga_Jual": f"{new_harga_jual:.2f}",
                "Total_Harga": f"{total:.2f}",
                "Sisa_Stok": str(new_stock),
                "User": "Admin",
                "Catatan": "Koreksi stok manual (turun)"
            }
            if new_harga_modal is not None:
                log["Harga_Modal"] = f"{new_harga_modal:.2f}"
            append_log(LOG_KELUAR, log)

        try: update_logs_after_edit(sid, str(df.at[idx, "Nama"]), new_harga_jual, new_harga_modal)
        except : pass
        messagebox.showinfo("Sukses", f"Data barang '{old_name}' berhasil diperbarui.")
        # Clear the form but do NOT force combobox back to the placeholder.
        self.clear_form()
        self.load_table(show_warning=True)

    def delete_item(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        if not messagebox.askyesno("Konfirmasi", "Yakin ingin menghapus barang ini?"): return
        df = ensure_datafile(); df = df[df["ID"].astype(str) != sid]; save_data(df)
        messagebox.showinfo("Sukses", "Barang berhasil dihapus."); self.clear_form(); self.load_table(show_warning=True)

    def take_item(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        if sid not in df["ID"].values:
            messagebox.showwarning("Peringatan", "Barang tidak ditemukan."); return
        idx = df.index[df["ID"] == sid][0]
        try: qty = simpledialog.askinteger("Ambil Barang", "Masukkan jumlah yang diambil:", initialvalue=1, minvalue=1)
        except: qty = 1
        if qty is None: return
        cur = int(df.at[idx, "Stok"])
        if qty > cur:
            messagebox.showwarning("Peringatan", f"Stok hanya {cur} unit. Tidak dapat mengambil {qty}."); return
        df.at[idx, "Stok"] = cur - qty; save_data(df)
        harga = float(df.at[idx, "Harga_Jual"]); total_harga = harga * qty; now = datetime.datetime.now().strftime("%d-%m-%Y")
        log ={"Tanggal": now, "ID": sid, "Nama": str(df.at[idx, "Nama"]), "Kategori": df.at[idx, "Kategori"], "Jumlah": str(qty), "Harga_Jual": f"{harga:.2f}", "Total_Harga": f"{total_harga:.2f}", "Sisa_Stok": str(df.at[idx, "Stok"]), "User": "Admin"}
        try:
            log["Harga_Modal"] = f"{float(df.at[idx, 'Harga_Modal']):.2f}"
        except:
            pass
        append_log(LOG_KELUAR, log)
        messagebox.showinfo("Sukses", f"{qty} unit '{df.at[idx, 'Nama']}' diambil. Sisa: {df.at[idx, 'Stok']}")
        # Clear the form but do NOT force combobox back to placeholder (prevent unwanted reset)
        self.clear_form(); self.load_table(show_warning=True)

    def open_barcode(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        filename = f"{sid}.png"
        path = os.path.join(BARCODES_DIR, filename)
        if os.path.exists(path):
            try:
                # Windows
                if os.name == "nt":
                    os.startfile(path)
                else:
                    # Try common Unix openers
                    import subprocess, shlex
                    try:
                        subprocess.Popen(shlex.split(f'xdg-open "{path}"'))
                    except Exception:
                        try:
                            subprocess.Popen(shlex.split(f'open "{path}"'))
                        except Exception:
                            raise
            except Exception:
                messagebox.showinfo("Info", f"Barcode: {path}")
        else:
            messagebox.showwarning("Peringatan", "Barcode belum dibuat. Klik 'Buat Ulang Barcode'.")

    def regen_barcode(self):
        sid = self.entries["ID"].get().strip(); nama = self.entries["Nama"].get().strip()
        if not sid or not nama:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        make_barcode(sid, nama); messagebox.showinfo("Sukses", "Barcode berhasil dibuat ulang.")

    # Scan handling
    def _global_keypress(self, event):
        if getattr(self, "cashier_open", False):
            return
        ch = event.char
        if not ch: return
        if ord(ch) < 32: return
        self.scan_buffer += ch
        if self.scan_timer:
            self.root.after_cancel(self.scan_timer); self.scan_timer = None
        self.scan_timer = self.root.after(SCAN_TIMEOUT_MS, self._process_scan_buffer)

    def _process_scan_buffer(self):
        code = self.scan_buffer.strip(); self.scan_buffer = ""; self.scan_timer = None
        if not code: return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        row = df[df["ID"] == str(code)]
        if row.empty: return
        r = row.iloc[0]
        for f in FIELDS:
            if f == "Keterangan":
                self.entries[f].delete("1.0", "end"); self.entries[f].insert("1.0", str(r.get(f, "")))
            elif f == "Gambar":
                self.selected_image_path = str(r.get("Gambar", "") or "")
            else:
                ent = self.entries[f]; ent.config(state="normal"); ent.delete(0, "end"); ent.insert(0, str(r.get(f, "")))
                if f == "ID": ent.config(state="readonly")
        gp = r.get("Gambar", "")
        if gp: self._display_image(gp)
        # keep edit mode
        self._set_edit_mode(True); self._update_buttons_state()

    # Export stock PDF with images (improved wrapping/layout)
    
    def export_stock_pdf(self):
        df = ensure_datafile()
        if df.empty or df.shape[0] == 0:
            messagebox.showinfo("Laporan Kosong", "Tidak ada data untuk diexport (stok dengan gambar).")
            return
        pdf_path = os.path.join(LAPORAN_DIR, "laporan_stok_gambar.pdf")
        doc = SimpleDocTemplate(pdf_path, pagesize=landscape(F4))
        styles = getSampleStyleSheet()
        small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8, leading=10)
        title = Paragraph("LAPORAN STOK BARANG (DENGAN GAMBAR)", styles["Title"])
        elems = [title, Spacer(1,8)]

        header = FIELDS[:]
        data = [header]

        for _, row in df.iterrows():
            rowlist = []
            for col in header:
                if col == "Gambar":
                    p = row.get("Gambar", "")
                    if isinstance(p, float) and pd.isna(p):
                        p = ""
                    if p and os.path.exists(p):
                        try:
                            im = Image.open(p).convert("RGB"); im.thumbnail(PDF_IMG_SIZE)
                            tmp = os.path.join(IMAGES_DIR, f"pdfthumb_{os.path.basename(p)}")
                            im.save(tmp, format="JPEG")
                            rlimg = RLImage(tmp, width=PDF_IMG_SIZE[0], height=PDF_IMG_SIZE[1]); rowlist.append(rlimg)
                        except Exception:
                            rowlist.append(Paragraph("", small))
                    else:
                        rowlist.append(Paragraph("", small))
                else:
                    val = row.get(col, "")
                    if col in ['Kategori', 'Catatan', 'Keterangan', 'Nama']:
                        rowlist.append(Paragraph(str(val), small))
                    elif str(col).lower().startswith("harga") or str(col).lower() in ("total","total_harga"):
                        rowlist.append(Paragraph(format_rupiah(val), small))
                    else:
                        rowlist.append(Paragraph(str(val), small))
            data.append(rowlist)

        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0), colors.HexColor("#2F75B5")),
            ("TEXTCOLOR",(0,0),(-1,0), colors.white),
            ("GRID",(0,0),(-1,-1),0.25,colors.grey),
            ("FONTSIZE", (0,0), (-1,-1), 8),
            ("VALIGN",(0,0),(-1,-1),"MIDDLE")
        ]))

        for i, r in enumerate(df.itertuples(), start=1):
            try:
                if int(getattr(r, "Stok", 0)) <= int(getattr(r, "Stok_Minimum", 0)):
                    table.setStyle(TableStyle([("BACKGROUND", (0,i), (-1,i), colors.HexColor("#FFC7CE"))]))
            except Exception:
                pass

        elems.append(table)

        try:
            doc.build(elems)
            # coba buka file secara otomatis; fallback ke messagebox jika gagal
            open_file_safely(pdf_path)
        except Exception as e:
            messagebox.showerror("Gagal Membuat PDF", f"Gagal membuat PDF stok (gambar):\n{e}")
  
    def export_stock_summary_pdf(self):
        df = ensure_datafile()
        if df.empty or df.shape[0] == 0:
            messagebox.showinfo("Laporan Kosong", "Tidak ada data untuk diexport (stok ringkas).")
            return

        pdf_path = os.path.join(LAPORAN_DIR, "laporan_stok_ringkas.pdf")
        doc = SimpleDocTemplate(pdf_path, pagesize=landscape(F4))
        styles = getSampleStyleSheet()
        small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8, leading=10)
        header_map = {
            "ID": "Kode Barang",
            "Jenis": "Jenis Barang",
            "Nama": "Nama Barang",
            "Kategori": "Kategori",
            "Harga_Modal": "Harga Modal",
            "Harga_Jual": "Harga Jual",
            "Stok": "Stok",
            "Stok_Minimum": "Stok Min",
            "Keterangan": "Keterangan"
        }
        cols_to_export = ["ID", "Jenis", "Nama", "Kategori", "Harga_Jual", "Stok", "Stok_Minimum", "Keterangan"]
        header = [ header_map.get(c, c) for c in cols_to_export ]
        elems = [Paragraph("LAPORAN STOK BARANG (RINGKAS)", styles["Title"]), Spacer(1,6)]
        data = [header]

        for _, row in df.iterrows():
            row_items = []
            for c in cols_to_export:
                val = row.get(c, "")
                if c in ['Nama', 'Kategori', 'Keterangan', 'Catatan']:
                    row_items.append(Paragraph(str(val), small))
                elif str(c).lower().startswith("harga") or str(c).lower() in ("total","total_harga"):
                    row_items.append(Paragraph(format_rupiah(val), small))
                else:
                    row_items.append(Paragraph(str(val), small))
            data.append(row_items)

        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,0), colors.HexColor("#2F75B5")),
            ("TEXTCOLOR",(0,0),(-1,0), colors.white),
            ("GRID",(0,0),(-1,-1),0.25,colors.grey),
            ("FONTSIZE", (0,0), (-1,-1), 8),
            ("VALIGN",(0,0),(-1,-1),"MIDDLE")
        ]))

        try:
            doc.build([elems[0], Spacer(1,6), table])
            open_file_safely(pdf_path)
        except Exception as e:
            messagebox.showerror("Gagal Membuat PDF", f"Gagal membuat PDF stok (ringkas):\n{e}")

    def export_keluar_report(self):
        ensure_log(LOG_KELUAR, ["Tanggal","ID","Nama","Kategori","Jumlah","Harga_Jual","Harga_Modal","Total_Harga","Sisa_Stok","User"])
        
        # Baca data dengan format yang benar
        if os.path.exists(LOG_KELUAR):
            df_k = pd.read_excel(LOG_KELUAR, dtype=str)
        else:
            df_k = pd.DataFrame(columns=["Tanggal","ID","Nama","Kategori","Jumlah","Harga_Jual","Harga_Modal","Total_Harga","Sisa_Stok","User"])
        
        # Debug 1
        print("=" * 50)
        print("DEBUG 1 - DATA AWAL DARI LOG_KELUAR")
        print("=" * 50)
        print(f"File path: {LOG_KELUAR}")
        print(f"Jumlah baris: {len(df_k)}")
        print(f"Kolom yang ada: {list(df_k.columns)}")
        # ... debug 1 lanjutan ...
        
        # Bersihkan format tanggal
        df_k = clean_date_column(df_k)
        df_k = df_k.dropna(how="all").reset_index(drop=True)

        if df_k.empty:
            messagebox.showinfo("Laporan Kosong", "Tidak ada data barang keluar.")
            return
        
        # Debug 2
        # ... debug 2 ...
        
        # PERBAIKAN 1: Pastikan semua kolom penting ada
        required_columns = ["Tanggal", "ID", "Nama", "Kategori", "Jumlah", "Harga_Jual", "Harga_Modal", "Total_Harga", "Sisa_Stok", "User"]
        
        for col in required_columns:
            if col not in df_k.columns:
                df_k[col] = ""
                print(f"⚠️  Kolom '{col}' tidak ditemukan, menambahkan kolom kosong")
        
        # Isi nilai kosong
        df_k["Kategori"] = df_k["Kategori"].fillna("-")
        df_k["User"] = df_k["User"].fillna("Admin")
        
        # PERBAIKAN 2: Standarisasi format angka
        print("\n" + "=" * 50)
        print("STANDARISASI FORMAT ANGKA")
        print("=" * 50)
        
        # Fungsi untuk membersihkan dan standarisasi format angka
        def clean_number(value):
            if pd.isna(value):
                return "0"
            value = str(value).strip()
            # Hapus karakter non-digit kecuali titik dan koma
            value = ''.join(ch for ch in value if ch.isdigit() or ch in '.,')
            if not value:
                return "0"
            # Ganti koma dengan titik untuk decimal separator
            value = value.replace(',', '.')
            # Jika ada lebih dari satu titik, ambil yang pertama
            if value.count('.') > 1:
                parts = value.split('.')
                value = parts[0] + '.' + ''.join(parts[1:])
            # Konversi ke float lalu ke int jika tidak ada desimal
            try:
                num = float(value)
                if num.is_integer():
                    return str(int(num))
                else:
                    return f"{num:.2f}"
            except:
                return "0"
        
        # Bersihkan kolom numerik
        numeric_columns = ["Harga_Jual", "Harga_Modal", "Total_Harga", "Jumlah", "Sisa_Stok"]
        for col in numeric_columns:
            if col in df_k.columns:
                original_values = df_k[col].tolist()[:3]  # Simpan contoh nilai asli
                df_k[col] = df_k[col].apply(clean_number)
                print(f"\n{col}:")
                for i, (orig, new) in enumerate(zip(original_values[:3], df_k[col].tolist()[:3])):
                    if orig != new:
                        print(f"  Baris {i}: '{orig}' -> '{new}'")
        
        print("=" * 50)
        
        # PERBAIKAN 3: Hitung ulang Total jika perlu
        if "Jumlah" in df_k.columns and "Harga_Jual" in df_k.columns:
            try:
                # Debug 3
                print("\n" + "=" * 50)
                print("DEBUG 3 - SEBELUM PERHITUNGAN TOTAL")
                print("=" * 50)
                print(f"Contoh data untuk perhitungan:")
                sample_idx = min(3, len(df_k))
                for i in range(sample_idx):
                    print(f"\nBaris {i}:")
                    print(f"  Jumlah: {df_k.iloc[i].get('Jumlah', '')}")
                    print(f"  Harga_Jual: {df_k.iloc[i].get('Harga_Jual', '')}")
                    print(f"  Total_Harga (sebelum): {df_k.iloc[i].get('Total_Harga', '')}")
                print("=" * 50)
                
                # Konversi ke numerik
                df_k["Jumlah_num"] = pd.to_numeric(df_k["Jumlah"], errors="coerce").fillna(0)
                df_k["Harga_Jual_num"] = pd.to_numeric(df_k["Harga_Jual"], errors="coerce").fillna(0)
                
                # Hitung total yang benar
                df_k["Total_Harga_calc"] = df_k["Jumlah_num"] * df_k["Harga_Jual_num"]
                
                # **PERBAIKAN: Inisialisasi corrected_count sebelum digunakan**
                corrected_count = 0
                
                # Gunakan total yang dihitung jika total asli kosong/salah
                for idx in df_k.index:
                    total_original = df_k.at[idx, "Total_Harga"]
                    total_calculated = df_k.at[idx, "Total_Harga_calc"]
                    
                    # Cek apakah perlu koreksi
                    try:
                        original_num = float(str(total_original).replace('.', '').replace(',', ''))
                        calculated_num = float(total_calculated)
                        
                        # Jika selisih lebih dari 1 (untuk toleransi pembulatan)
                        if abs(original_num - calculated_num) > 1:
                            old_value = df_k.at[idx, "Total_Harga"]
                            # Format dengan pemisah ribuan
                            new_value = f"{calculated_num:,.0f}".replace(",", ".")
                            df_k.at[idx, "Total_Harga"] = new_value
                            corrected_count += 1
                            print(f"  ✓ Koreksi Total baris {idx}: {old_value} -> {new_value}")
                    except:
                        # Jika konversi gagal, gunakan nilai yang dihitung
                        old_value = df_k.at[idx, "Total_Harga"]
                        new_value = f"{total_calculated:,.0f}".replace(",", ".")
                        df_k.at[idx, "Total_Harga"] = new_value
                        corrected_count += 1
                        print(f"  ✓ Koreksi Total baris {idx} (error): {old_value} -> {new_value}")
                
                # Debug 4
                print("\n" + "=" * 50)
                print("DEBUG 4 - SETELAH PERHITUNGAN TOTAL")
                print("=" * 50)
                print(f"Total koreksi: {corrected_count}")
                print(f"Contoh data setelah koreksi:")
                for i in range(sample_idx):
                    print(f"\nBaris {i}:")
                    print(f"  Jumlah: {df_k.iloc[i].get('Jumlah', '')}")
                    print(f"  Harga_Jual: {df_k.iloc[i].get('Harga_Jual', '')}")
                    print(f"  Total_Harga (sesudah): {df_k.iloc[i].get('Total_Harga', '')}")
                print("=" * 50)
                
            except Exception as e:
                print(f"❌ Error perhitungan total: {e}")
                import traceback
                traceback.print_exc()
        
        # Hapus kolom bantu
        helper_cols = ["Jumlah_num", "Harga_Jual_num", "Total_Harga_calc"]
        for col in helper_cols:
            if col in df_k.columns:
                df_k = df_k.drop(columns=[col])
        
        # Hapus kolom duplikat
        cols_to_drop = []
        for col in df_k.columns:
            if col.endswith('_x') or col.endswith('_y') or col.endswith('_master'):
                cols_to_drop.append(col)
                print(f"🗑️  Akan hapus kolom duplikat: {col}")
        
        if cols_to_drop:
            df_k = df_k.drop(columns=cols_to_drop)
        
        df_k = df_k.loc[:, ~df_k.columns.duplicated()]
        
        # Debug 5
        # ... debug 5 ...
        
        # Path untuk PDF
        pdf_keluar = os.path.join(LAPORAN_DIR, "laporan_barang_keluar.pdf")
        print(f"\n📄 File PDF akan disimpan di: {pdf_keluar}")
        
        # PERBAIKAN 4: Pastikan halaman landscape
        from reportlab.lib.pagesizes import landscape, A4
        
        doc2 = SimpleDocTemplate(
            pdf_keluar, 
            pagesize=landscape(A4),
            rightMargin=20,
            leftMargin=20,
            topMargin=30,
            bottomMargin=20
        )
        
        styles = getSampleStyleSheet()
        
        # Style yang lebih kecil tapi terbaca
        small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8, leading=9)
        header_style = ParagraphStyle("header", parent=small, fontSize=8, textColor=colors.white, 
                                     alignment=1, fontName="Helvetica-Bold")
        
        # Header yang benar
        header_labels = {
            "Tanggal": "Tanggal Keluar",
            "ID": "Kode Barang",
            "Nama": "Nama Barang",
            "Kategori": "Kategori",
            "Jumlah": "Qty",
            "Harga_Jual": "Harga Jual",
            "Harga_Modal": "Modal",
            "Total_Harga": "Total",
            "Sisa_Stok": "Sisa Stok",
            "User": "Petugas"
        }
        
        # Urutan kolom
        column_order = [
            "Tanggal", "ID", "Nama", "Kategori", "Jumlah", 
            "Harga_Jual", "Harga_Modal", "Total_Harga", "Sisa_Stok", "User"
        ]
        
        # Filter kolom yang ada
        available_columns = [col for col in column_order if col in df_k.columns]
        
        # Buat header
        header = [Paragraph(header_labels.get(col, col), header_style) for col in available_columns]
        data = [header]
        
        # Style untuk konten
        cell_style = ParagraphStyle("cell", parent=small, fontSize=8, leading=9)
        center_style = ParagraphStyle("center", parent=cell_style, alignment=1)
        right_style = ParagraphStyle("right", parent=cell_style, alignment=2)
        
        # Isi data
        for _, row in df_k.iterrows():
            row_items = []
            for col in available_columns:
                val = row.get(col, "")
                if pd.isna(val):
                    val = ""
                
                # Format berdasarkan tipe kolom
                if col in ['Nama', 'Kategori']:
                    # Teks panjang, wrap text
                    row_items.append(Paragraph(str(val), cell_style))
                elif col in ['Jumlah', 'Sisa_Stok', 'ID', 'Tanggal', 'User']:
                    # Center aligned
                    row_items.append(Paragraph(str(val), center_style))
                elif col in ['Harga_Jual', 'Harga_Modal', 'Total_Harga']:
                    # Format mata uang
                    try:
                        # Hapus karakter non-digit
                        num_str = ''.join(ch for ch in str(val) if ch.isdigit() or ch == '.')
                        if num_str:
                            num = float(num_str)
                            formatted = f"Rp {num:,.0f}".replace(",", ".")
                            row_items.append(Paragraph(formatted, right_style))
                        else:
                            row_items.append(Paragraph(str(val), right_style))
                    except:
                        row_items.append(Paragraph(str(val), right_style))
                else:
                    row_items.append(Paragraph(str(val), cell_style))
            
            data.append(row_items)
        
        # Lebar kolom yang lebih baik
        page_width = landscape(A4)[0]  # 842 points
        margin = 40
        available_width = page_width - margin
        
        # Distribusi lebar (dalam points)
        width_distribution = {
            'Tanggal': 90,
            'ID': 90,
            'Nama': 200,
            'Kategori': 130,
            'Jumlah': 60,
            'Harga_Jual': 90,
            'Harga_Modal': 90,
            'Total_Harga': 100,
            'Sisa_Stok': 80,
            'User': 70,
        }
        
        col_widths = []
        for col in available_columns:
            col_width = width_distribution.get(col, 90)
            col_widths.append(col_width)
        
        # Skala jika perlu
        total_requested = sum(col_widths)
        if total_requested > available_width:
            scale_factor = available_width / total_requested
            col_widths = [int(w * scale_factor) for w in col_widths]
        
        print(f"\n📏 LEBAR KOLOM YANG AKAN DIGUNAKAN:")
        for i, col in enumerate(available_columns):
            print(f"  {col}: {col_widths[i]} points")
        
        # Buat tabel
        table = Table(data, colWidths=col_widths, repeatRows=1)
        
        # Style tabel
        table_style = TableStyle([
            # Header
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#B03A2E")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,0), 8),
            
            # Grid
            ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
            
            # Alignment
            ("ALIGN", (0,0), (0,-1), "CENTER"),  # Tanggal
            ("ALIGN", (1,0), (1,-1), "CENTER"),  # ID
            ("ALIGN", (2,0), (3,-1), "LEFT"),    # Nama, Kategori
            ("ALIGN", (4,0), (4,-1), "CENTER"),  # Jumlah
            ("ALIGN", (5,0), (7,-1), "RIGHT"),   # Harga
            ("ALIGN", (8,0), (8,-1), "CENTER"),  # Sisa Stok
            ("ALIGN", (9,0), (9,-1), "CENTER"),  # User
            
            # Padding
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("TOPPADDING", (0,0), (-1,-1), 3),
            ("BOTTOMPADDING", (0,0), (-1,-1), 3),
            ("LEFTPADDING", (0,0), (-1,-1), 4),
            ("RIGHTPADDING", (0,0), (-1,-1), 4),
        ])
        
        table.setStyle(table_style)
        
        # Elemen PDF
        elems = [
            Paragraph("LAPORAN BARANG KELUAR", styles["Title"]),
            Spacer(1, 12),
            table,
            Spacer(1, 12)
        ]
        
        # Hitung total
        try:
            total_keluar = 0
            if "Jumlah" in df_k.columns:
                for val in df_k["Jumlah"]:
                    try:
                        total_keluar += float(str(val).replace('.', '').replace(',', ''))
                    except:
                        pass
            
            total_style = ParagraphStyle(
                "TotalStyle",
                parent=styles["Normal"],
                fontSize=10,
                textColor=colors.HexColor("#2C3E50"),
                alignment=1,
                spaceBefore=6,
                spaceAfter=6
            )
            
            elems.append(Paragraph(f"<b>📦 TOTAL BARANG KELUAR: {int(total_keluar):,} UNIT</b>", total_style))
            print(f"\n📊 TOTAL BARANG KELUAR: {int(total_keluar):,} UNIT")
            
        except Exception as e:
            print(f"\n❌ Error hitung total: {e}")
        
        print(f"\n🔄 Membuat PDF dengan {len(data)} baris data...")
        
        # Build PDF
        try:
            doc2.build(elems)
            print(f"✅ PDF berhasil dibuat: {pdf_keluar}")
            open_file_safely(pdf_keluar)
        except Exception as e:
            print(f"❌ Gagal membuat PDF: {e}")
            messagebox.showerror("Gagal Membuat PDF", f"Gagal membuat laporan keluar:\n{e}")
        
    def export_laporan_keuntungan_excel(self):
        if not os.path.exists(LOG_KELUAR):
            messagebox.showwarning("Data Kosong", "Belum ada data transaksi.")
            return
        
        # Baca data dengan dtype object untuk mempertahankan semua kolom
        df_trx = pd.read_excel(LOG_KELUAR, dtype=object)
        df_trx = clean_date_column(df_trx)
        if df_trx.empty:
            messagebox.showwarning("Data Kosong", "Belum ada data transaksi.")
            return
        
        # Debug: Tampilkan semua kolom yang ada
        print("Semua kolom di LOG_KELUAR:", df_trx.columns.tolist())
        
        # Cari kolom Kategori (case insensitive)
        kategori_column = None
        for col in df_trx.columns:
            if "kategori" in str(col).lower():
                kategori_column = col
                break
        
        if kategori_column and kategori_column != "Kategori":
            # Rename ke "Kategori"
            df_trx = df_trx.rename(columns={kategori_column: "Kategori"})
            print(f"Kolom {kategori_column} diubah menjadi Kategori")
        elif "Kategori" not in df_trx.columns:
            print("Kolom 'Kategori' tidak ditemukan, menambahkan...")
            # Ambil dari data stok
            df_stok = ensure_datafile()[["ID", "Kategori"]]
            df_trx["ID"] = df_trx["ID"].astype(str)
            df_stok["ID"] = df_stok["ID"].astype(str)
            
            # Merge untuk mendapatkan kategori
            df_trx = df_trx.merge(df_stok, on="ID", how="left")
            
            # Isi kategori yang kosong
            if "Kategori" not in df_trx.columns:
                df_trx["Kategori"] = "-"
        
        # Pastikan kolom Kategori ada dan tidak NaN
        if "Kategori" not in df_trx.columns:
            df_trx["Kategori"] = "-"
        else:
            df_trx["Kategori"] = df_trx["Kategori"].fillna("-")
        
        # Hapus kolom duplikat
        cols_to_drop = []
        for col in df_trx.columns:
            if col.endswith('_x') or col.endswith('_y') or col.endswith('_master'):
                cols_to_drop.append(col)
        
        if cols_to_drop:
            df_trx = df_trx.drop(columns=cols_to_drop)
        
        # Pastikan tidak ada kolom duplikat
        df_trx = df_trx.loc[:, ~df_trx.columns.duplicated()]
        
        # Konversi kolom numerik
        for col in ["Jumlah", "Harga_Jual", "Harga_Modal"]:
            if col in df_trx.columns:
                df_trx[col] = pd.to_numeric(df_trx[col], errors="coerce").fillna(0)
            else:
                df_trx[col] = 0
        
        # Hitung omzet dan keuntungan
        if "Jumlah" in df_trx.columns and "Harga_Jual" in df_trx.columns:
            df_trx["Omzet"] = df_trx["Jumlah"] * df_trx["Harga_Jual"]
        else:
            df_trx["Omzet"] = 0
        
        if all(col in df_trx.columns for col in ["Harga_Jual", "Harga_Modal", "Jumlah"]):
            df_trx["Keuntungan"] = (df_trx["Harga_Jual"] - df_trx["Harga_Modal"]) * df_trx["Jumlah"]
        else:
            df_trx["Keuntungan"] = 0
        
        # Tentukan urutan kolom yang rapi
        column_order = []
        
        # Prioritas 1: Kolom yang selalu ada
        if "Tanggal" in df_trx.columns:
            column_order.append("Tanggal")
        
        # Prioritas 2: Kolom transaksi
        if "ID" in df_trx.columns:
            column_order.append("ID")
        if "Nama" in df_trx.columns:
            column_order.append("Nama")
        if "Kategori" in df_trx.columns:
            column_order.append("Kategori")
        if "Jumlah" in df_trx.columns:
            column_order.append("Jumlah")
        
        # Prioritas 3: Kolom harga dan perhitungan
        if "Harga_Modal" in df_trx.columns:
            column_order.append("Harga_Modal")
        if "Harga_Jual" in df_trx.columns:
            column_order.append("Harga_Jual")
        if "Total_Harga" in df_trx.columns:
            column_order.append("Total_Harga")
        if "Omzet" in df_trx.columns:
            column_order.append("Omzet")
        if "Keuntungan" in df_trx.columns:
            column_order.append("Keuntungan")
        
        # Kolom tambahan (jika ada)
        additional_cols = [col for col in df_trx.columns if col not in column_order]
        column_order.extend(additional_cols)
        
        # Reorder dataframe
        df_trx = df_trx[column_order]
        
        # Debug: Tampilkan preview
        print("\nPreview data:")
        print(df_trx[["Nama", "Kategori", "Harga_Jual", "Jumlah"]].head())
        
        path = os.path.join(LAPORAN_DIR, "laporan_keuntungan.xlsx")
        df_trx.to_excel(path, index=False)
        
        print(f"\nFile disimpan di: {path}")
        print(f"Kolom dalam file output: {df_trx.columns.tolist()}")
        
        open_file_safely(path)

    def export_laporan_keuntungan_pdf(self):
        if not os.path.exists(LOG_KELUAR):
            messagebox.showwarning("Data Kosong", "Belum ada data transaksi.")
            return
        
        # Baca data transaksi
        df_trx = pd.read_excel(LOG_KELUAR, dtype=str)
        df_trx = clean_date_column(df_trx)
        if df_trx.empty:
            messagebox.showwarning("Data Kosong", "Belum ada data transaksi.")
            return
        
        # PERBAIKAN: Pastikan kolom Kategori ada
        if "Kategori" not in df_trx.columns:
            # Ambil dari data stok
            df_stok = ensure_datafile()[["ID", "Kategori"]]
            df_trx["ID"] = df_trx["ID"].astype(str)
            df_stok["ID"] = df_stok["ID"].astype(str)
            
            df_trx = df_trx.merge(df_stok, on="ID", how="left")
            df_trx["Kategori"] = df_trx["Kategori"].fillna("-")
        else:
            df_trx["Kategori"] = df_trx["Kategori"].fillna("-")
        
        # Konversi numerik
        for col in ["Jumlah", "Harga_Jual", "Harga_Modal"]:
            if col in df_trx.columns:
                df_trx[col] = pd.to_numeric(df_trx[col], errors="coerce").fillna(0)
        
        # Hitung omzet dan keuntungan
        df_trx["Omzet"] = df_trx["Jumlah"] * df_trx["Harga_Jual"]
        df_trx["Keuntungan"] = (df_trx["Harga_Jual"] - df_trx["Harga_Modal"]) * df_trx["Jumlah"]
        
        # Buat PDF
        pdf_path = os.path.join(LAPORAN_DIR, "laporan_keuntungan.pdf")
        doc = SimpleDocTemplate(pdf_path, pagesize=landscape(F4))
        styles = getSampleStyleSheet()
        small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8)
        
        # Header dengan urutan yang jelas
        header_data = [
            ["No", "Tanggal", "ID", "Nama Barang", "Kategori", "Qty", "Harga Modal", "Harga Jual", "Omzet", "Keuntungan"]
        ]
        
        # Data rows
        for idx, row in df_trx.iterrows():
            row_data = [
                str(idx + 1),
                str(row.get("Tanggal", "")),
                str(row.get("ID", "")),
                str(row.get("Nama", "")),
                str(row.get("Kategori", "-")),  # KATEGORI DI SINI
                str(int(row.get("Jumlah", 0))),
                format_rupiah(row.get("Harga_Modal", 0)),
                format_rupiah(row.get("Harga_Jual", 0)),
                format_rupiah(row.get("Omzet", 0)),
                format_rupiah(row.get("Keuntungan", 0))
            ]
            header_data.append(row_data)
        
        # Buat tabel
        table = Table(header_data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#145A32")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("ALIGN", (0,0), (0,-1), "CENTER"),  # No
            ("ALIGN", (5,0), (5,-1), "CENTER"),  # Qty center
            ("ALIGN", (6,0), (-1,-1), "RIGHT"),  # Kolom harga right align
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ]))
        
        # Hitung total
        total_omzet = df_trx["Omzet"].sum() if "Omzet" in df_trx.columns else 0
        total_keuntungan = df_trx["Keuntungan"].sum() if "Keuntungan" in df_trx.columns else 0
        
        # Build PDF
        elems = [
            Paragraph("LAPORAN KEUNTUNGAN PENJUALAN", styles["Title"]),
            Spacer(1, 12),
            table,
            Spacer(1, 12),
            Paragraph(f"<b>Total Omzet:</b> {format_rupiah(total_omzet)}", styles["Normal"]),
            Paragraph(f"<b>Total Keuntungan:</b> {format_rupiah(total_keuntungan)}", styles["Normal"]),
        ]
        
        try:
            doc.build(elems)
            open_file_safely(pdf_path)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membuat PDF: {str(e)}")    

    def check_low_stock_and_focus(self):
        df = ensure_datafile()
        if df.empty: return
        lows = []
        for _, row in df.iterrows():
            try:
                if int(row.get("Stok",0)) <= int(row.get("Stok_Minimum",0)):
                    lows.append(f"{row.get('Nama','')} (Stok:{row.get('Stok',0)})")
            except: pass
        if lows:
            self.root.after(120, lambda: messagebox.showwarning("Peringatan Stok Rendah", "Beberapa barang stok di bawah minimum:\n" + "\n".join(lows)))
            self.root.after(700, self._safe_focus_search)

    def _set_edit_mode(self, enabled: bool):
        self.in_edit_mode = enabled
        try:
            if enabled: self.add_button.state(["disabled"])
            else: self.add_button.state(["!disabled"])
        except:
            try:
                if enabled: self.add_button.config(state="disabled")
                else: self.add_button.config(state="normal")
            except: pass
        self._update_buttons_state()

    def _safe_focus_search(self):
        """Safely focus the search entry (used after showing low-stock warning)."""
        try:
            # focus and select existing text for quick replacement
            if hasattr(self, "search_entry") and self.search_entry:
                self.search_entry.focus_set()
                try:
                    self.search_entry.selection_range(0, 'end')
                except Exception:
                    # some ttk.Entry implementations may not support selection_range with 'end' string
                    try:
                        self.search_entry.selection_range(0, tk.END)
                    except:
                        pass
        except Exception as e:
            print("_safe_focus_search failed:", e)



    def _update_buttons_state(self):
        if self.in_edit_mode:
            try: self.update_button.state(["!disabled"]); self.delete_button.state(["!disabled"]); self.take_button.state(["!disabled"])
            except: self.update_button.config(state="normal"); self.delete_button.config(state="normal"); self.take_button.config(state="normal")
        else:
            has_input = self._form_has_input()
            if has_input:
                try: self.add_button.state(["!disabled"])
                except: self.add_button.config(state="normal")
            else:
                try: self.add_button.state(["disabled"]); self.add_button.config(state="disabled")
                except: self.add_button.config(state="disabled")
            try: self.update_button.state(["disabled"]); self.delete_button.state(["disabled"]); self.take_button.state(["disabled"])
            except: self.update_button.config(state="disabled"); self.delete_button.config(state="disabled"); self.take_button.config(state="disabled")

    def _form_has_input(self):
        for f in ["Nama","Kategori","Harga_Jual","Stok"]:
            v = self.entries[f].get().strip()
            if v: return True
        if getattr(self, "selected_image_path", ""): return True
        return False

    def _bind_form_change_events(self):
        for f in FIELDS:
            if f == "Keterangan":
                txt = self.entries[f]; txt.bind("<KeyRelease>", lambda e: self._update_buttons_state())
            elif f == "Gambar":
                pass
            else:
                ent = self.entries[f]; ent.bind("<KeyRelease>", lambda e: self._update_buttons_state())

    def on_table_select(self, event):
        sel = self.tree.selection()
        if not sel: return
        vals = self.tree.item(sel[0], "values")
        self._set_edit_mode(True)
        for i, f in enumerate(FIELDS[:-1]):
            if f == "Keterangan":
                self.entries[f].delete("1.0", "end"); self.entries[f].insert("1.0", vals[i])
            else:
                ent = self.entries[f]; ent.config(state="normal"); ent.delete(0, "end"); ent.insert(0, vals[i])
                if f == "ID": ent.config(state="readonly")
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str); sid = self.entries["ID"].get().strip(); row = df[df["ID"] == sid]
        if not row.empty:
            path = row.iloc[0].get("Gambar", "")
            if path: self._display_image(path)
        self._update_buttons_state()

    # Edit stok helpers (Koreksi/Tambah stok)
    def edit_stock_menu(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu atau scan barcode."); return
        win = tk.Toplevel(self.root)
        win.title("Edit Stok Barang")
        win.transient(self.root)
        win.grab_set()
        ttk.Label(win, text=f"ID: {sid}", font=("Segoe UI",10,"bold")).pack(padx=12, pady=(12,6))
        ttk.Label(win, text="Pilih aksi pada stok:").pack(padx=12, pady=(0,6))
        btn_frame = ttk.Frame(win); btn_frame.pack(padx=12, pady=8)
        ttk.Button(btn_frame, text="Koreksi (Salah Input)", command=lambda w=win: (w.destroy(), self.koreksi_stok())).pack(fill="x", pady=4)
        ttk.Button(btn_frame, text="Tambah Stok", command=lambda w=win: (w.destroy(), self.tambah_stok())).pack(fill="x", pady=4)
        ttk.Button(btn_frame, text="Batal", command=win.destroy).pack(fill="x", pady=(6,12))

    def koreksi_stok(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        if sid not in df["ID"].values:
            messagebox.showwarning("Peringatan", "Barang tidak ditemukan."); return
        idx = df.index[df["ID"] == sid][0]
        try:
            new_val = simpledialog.askinteger("Koreksi Stok", "Masukkan jumlah stok yang benar:", initialvalue=int(df.at[idx, "Stok"]), minvalue=0)
        except:
            new_val = None
        if new_val is None:
            return
        old = int(df.at[idx, "Stok"])
        diff = new_val - old
        df.at[idx, "Stok"] = int(new_val)
        save_data(df)
        now = datetime.datetime.now().strftime("%d-%m-%Y")
        try:
            harga_jual = float(df.at[idx, "Harga_Jual"]) if "Harga_Jual" in df.columns else 0.0
        except:
            harga_jual = 0.0
        try:
            harga_modal = float(df.at[idx, "Harga_Modal"]) if "Harga_Modal" in df.columns else None
        except:
            harga_modal = None
        if diff > 0:
            pass
        elif diff < 0:
            removed = abs(diff)
            total = removed * harga_jual
            log = {"Tanggal": now, "ID": sid, "Nama": str(df.at[idx, "Nama"]), "Kategori": df.at[idx, "Kategori"], "Jumlah": str(removed), "Harga_Jual": f"{harga_jual:.2f}", "Total_Harga": f"{total:.2f}", "Sisa_Stok": str(new_val), "User": "Admin", "Catatan": "Koreksi (Salah Input)"}
            if harga_modal is not None:
                log["Harga_Modal"] = f"{harga_modal:.2f}"
            append_log(LOG_KELUAR, log)
        messagebox.showinfo("Sukses", f"Stok barang '{df.at[idx, 'Nama']}' dikoreksi dari {old} → {new_val}."); self.clear_form(); self.load_table(show_warning=True)

    def tambah_stok(self):
        sid = self.entries["ID"].get().strip()
        if not sid:
            messagebox.showwarning("Peringatan", "Pilih barang terlebih dahulu."); return
        df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
        if sid not in df["ID"].values:
            messagebox.showwarning("Peringatan", "Barang tidak ditemukan."); return
        idx = df.index[df["ID"] == sid][0]
        try:
            qty = simpledialog.askinteger("Tambah Stok", "Masukkan jumlah yang akan ditambahkan:", initialvalue=1, minvalue=1)
        except:
            qty = None
        if qty is None:
            return
        old = int(df.at[idx, "Stok"])
        df.at[idx, "Stok"] = old + int(qty)
        save_data(df)
        now = datetime.datetime.now().strftime("%d-%m-%Y")
        try:
            harga_jual = float(df.at[idx, "Harga_Jual"]) if "Harga_Jual" in df.columns else 0.0
        except:
            harga_jual = 0.0
        try:
            harga_modal = float(df.at[idx, "Harga_Modal"]) if "Harga_Modal" in df.columns else None
        except:
            harga_modal = None
        total = qty * harga_jual
        messagebox.showinfo("Sukses", f"Berhasil menambahkan {qty} unit ke '{df.at[idx, 'Nama']}'. Sisa: {df.at[idx, 'Stok']}"); self.clear_form(); self.load_table(show_warning=True)

    # --- Cashier (POS) window ---
    def open_cashier(self):
        win = tk.Toplevel()  # jangan pass self.root sebagai parent/atau set transient
        win.title("Kasir (POS)")
        win.geometry("1200x600")
        cart = Cart()
        self.cashier_open = True
        # jangan set transient ke root; jangan grab_set() agar tidak tergantung parent
        # Jika ingin window modal-ish, bisa tetap gunakan grab_set(), tapi hati-hati.
        # minimize atau withdraw root jika mau
        try:
            self.root.iconify()   # atau self.root.withdraw()
        except:
            pass
    # paksa tampil ke depan
        try:
            win.lift()
            win.attributes("-topmost", True)
            win.focus_force()
            win.after(200, lambda: win.attributes("-topmost", False))
        except Exception:
            pass
        def on_close():
            try: self.root.deiconify()
            except: pass
            try:
                self.cashier_open = False
            except : pass
            try: win.destroy()
            except: pass
        win.protocol("WM_DELETE_WINDOW", on_close)
        left = ttk.Frame(win);
        left.pack(side="left", fill="y", expand=True, padx=8, pady=8)
        ttk.Label(left, text="Cari / Scan Produk:", font=("Segoe UI", 11, "bold")).pack(anchor="w")
        search_var = tk.StringVar()
        search_entry = ttk.Entry(left, textvariable=search_var, width=40); search_entry.pack(anchor="w", pady=(6,4))
        def scan_or_search(event_or_none=None):
            """
            Dipanggil saat Enter ditekan di search_entry.
            - Jika key exact cocok dengan ID -> anggap scan, otomatis tambah ke cart.
            - Jika tidak exact -> lakukan pencarian / sorot produk (tanpa tambah).
            """
            key = search_var.get().strip()
            if not key:
                return

            df = ensure_datafile(); df["ID"] = df["ID"].astype(str)

            # 1) Exact ID -> otomatis tambah (scan behavior)
            exact = df[df["ID"] == key]
            if not exact.empty:
                r = exact.iloc[0]
                try:
                    stok = int(r.get("Stok", 0))
                except:
                    stok = 0
                if stok <= 0:
                    messagebox.showwarning("Peringatan", f"Stok '{r['Nama']}' habis.")
                    search_var.set("")
                    return

                # Tambah ke keranjang
                cart.add(CartItem(r["ID"], r["Nama"], r["Harga_Jual"], qty=1))
                refresh_cart()

                # Opsional: sorot produk di daftar agar kasir lihat
                try:
                    for iid in prod_tree.get_children():
                        vals = prod_tree.item(iid, "values")
                        if str(vals[0]) == str(r["ID"]):
                            prod_tree.selection_set(iid)
                            prod_tree.see(iid)
                            break
                except Exception:
                    pass

                search_var.set("")
                return

            # 2) Bukan exact -> lakukan pencarian/sorot (tanpa menambah)
            res = df[df["Nama"].str.contains(key, case=False, na=False) | df["ID"].astype(str).str.contains(key, na=False)]
            if res.empty:
                messagebox.showwarning("Peringatan", "Produk tidak ditemukan.")
                search_var.set("")
                return

            # Jika multiple hasil -> sorot hasil pertama
            # Jika hasil hanya 1 → tampilkan hanya 1 baris di tabel
            if len(res) == 1:
                r = res.iloc[0]
                for r in prod_tree.get_children():
                    prod_tree.delete(r)
                prod_tree.insert("", "end", values=(
                    r["ID"], r["Nama"], f"{float(r['Harga_Jual']):.2f}", int(r["Stok"])
                ))

                # Sorot otomatis
                try:
                    iid = prod_tree.get_children()[0]
                    prod_tree.selection_set(iid)
                    prod_tree.see(iid)
                except:
                    pass
                search_var.set("")
                return

            # Jika hasil lebih dari 1 → tampilkan HANYA hasil pencarian, bukan semua item
            for r in prod_tree.get_children():
                prod_tree.delete(r)
            for _, row in res.iterrows():
                prod_tree.insert("", "end", values=(
                    row["ID"], row["Nama"], f"{float(row['Harga_Jual']):.2f}", int(row["Stok"])
                ))
        def search_only():
            key = search_var.get().strip()
            if not key:
                return

            df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
            res = df[df["Nama"].str.contains(key, case=False, na=False) | df["ID"].astype(str).str.contains(key, na=False)]
            if res.empty:
                messagebox.showwarning("Peringatan", "Produk tidak ditemukan.")
                return

            if len(res) == 1:
                show_products(res)
                try:
                    first_iid = next(iter(prod_tree.get_children()), None)
                    if first_iid:
                        prod_tree.selection_set(first_iid)
                        prod_tree.see(first_iid)
                except:
                    pass
            else:
                show_products(res)
                try:
                    first_iid = next(iter(prod_tree.get_children()), None)
                    if first_iid:
                        prod_tree.selection_set(first_iid)
                        prod_tree.see(first_iid)
                except:
                    pass
        # Enter (scanner atau tekan Enter) → scan_or_search (otomatis tambah jika exact ID)
        search_entry.bind("<Return>", scan_or_search)
        # Tombol sekarang berlabel "Cari" dan hanya melakukan pencarian
        # Frame khusus untuk tombol Cari dan Tampilkan Semua agar sejajar
        btn_frame = ttk.Frame(left)
        btn_frame.pack(anchor="w", pady=(0,6))
        ttk.Button(btn_frame, text="Cari", command=search_only).pack(side="left", padx=(0,5))
        ttk.Button(btn_frame, text="Tampilkan Semua", command=lambda: show_products()).pack(side="left")
        #ttk.Button(left, text="Cari", command=search_only).pack(anchor="w", pady=(0,6))
        #ttk.Button(left, text="Tampilkan Semua", command=lambda: show_products()).pack(anchor="w", pady=(2,6))
        ttk.Label(left, text="Daftar Produk (double-click untuk tambah):", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(8,4))
        prod_frame = ttk.Frame(left); prod_frame.pack(fill="both", expand=True)
        prod_tree = ttk.Treeview(prod_frame, columns=("ID","Nama","Harga","Stok"), show="headings", height=12)
        prod_tree.heading("ID", text="ID Barang")
        prod_tree.heading("Nama", text="Nama Barang")
        prod_tree.heading("Harga", text="Harga Jual")
        prod_tree.heading("Stok", text="Stok Tersedia")

        # Atur lebar kolom
        prod_tree.column("ID", width=120)
        prod_tree.column("Nama", width=250)
        prod_tree.column("Harga", width=100)
        prod_tree.column("Stok", width=80)
        def show_products(df_subset=None):
            """
            Jika df_subset is None -> tampilkan seluruh produk.
            Jika df_subset diberikan (pandas.DataFrame) -> tampilkan hanya baris tersebut.
            """
            for r in prod_tree.get_children():
                prod_tree.delete(r)

            if df_subset is None:
                df_all = ensure_datafile()
                for _, row in df_all.iterrows():
                    prod_tree.insert("", "end", values=(row["ID"], row["Nama"], f"{float(row['Harga_Jual']):.2f}", int(row["Stok"])))
            else:
                # df_subset diharapkan sudah sesuai kolom ID, Nama, Harga_Jual, Stok
                for _, row in df_subset.iterrows():
                    prod_tree.insert("", "end", values=(row["ID"], row["Nama"], f"{float(row['Harga_Jual']):.2f}", int(row["Stok"])))

        # Vertical scrollbar on the right for prod_tree
        vs = ttk.Scrollbar(prod_frame, orient="vertical", command=prod_tree.yview)
        vs.pack(side="right", fill="y")

        # If horizontal scrollbar needed in future, add it here (packed bottom)
        prod_tree.configure(yscrollcommand=vs.set)

        prod_tree.pack(side="left", fill="both", expand=True); vs.pack(side="right", fill="y")

        def load_products():
            for r in prod_tree.get_children(): prod_tree.delete(r)
            df = ensure_datafile()
            for _, row in df.iterrows():
                prod_tree.insert("", "end", values=(row["ID"], row["Nama"], f"{float(row['Harga_Jual']):.2f}", int(row["Stok"])))
        def on_prod_double(evt):
            sel = prod_tree.selection()
            if not sel: return
            vals = prod_tree.item(sel[0],"values")
            df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
            row = df[df["ID"]==str(vals[0])].iloc[0]
            if int(row["Stok"]) <= 0:
                messagebox.showwarning("Peringatan", "Stok habis."); return
            cart.add(CartItem(row["ID"], row["Nama"], row["Harga_Jual"], qty=1)); refresh_cart()
        prod_tree.bind("<Double-1>", on_prod_double)
        load_products()

        right = ttk.Frame(win);
        right.pack(side="right", fill="both", expand=True, padx=8, pady=8)
        ttk.Label(right, text="Keranjang", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        # ====== Cart Tree (responsive columns) ======
        cart_frame = ttk.Frame(right)
        cart_frame.pack(fill="both", expand=True, pady=(6,8))

        # Vertical scrollbar
        cart_vsb = ttk.Scrollbar(cart_frame, orient="vertical")
        cart_vsb.pack(side="right", fill="y")

        # Treeview dengan kolom
        cart_tree = ttk.Treeview(
            cart_frame,
            columns=("ID","Nama","Qty","Harga","Subtotal"),
            show="headings",
            height=10,
            yscrollcommand=cart_vsb.set
        )
        cart_vsb.config(command=cart_tree.yview)

        # Header + initial widths (will be updated on resize)
        cart_tree.heading("ID", text="ID"); cart_tree.column("ID", width=120, anchor="w", stretch=True)
        cart_tree.heading("Nama", text="Nama"); cart_tree.column("Nama", width=340, anchor="w", stretch=True)
        cart_tree.heading("Qty", text="Qty"); cart_tree.column("Qty", width=70, anchor="center", stretch=True)
        cart_tree.heading("Harga", text="Harga"); cart_tree.column("Harga", width=110, anchor="e", stretch=True)
        cart_tree.heading("Subtotal", text="Subtotal"); cart_tree.column("Subtotal", width=120, anchor="e", stretch=True)

        cart_tree.pack(fill="both", expand=True)


        # --- Function to resize columns proportionally when frame width changes ---
        def _on_cart_frame_configure(event):
            try:
                total_width = event.width
                # persentase lebar untuk masing-masing kolom (ubah sesuai selera)
                pct = {
                    "ID": 0.12,        # 12%
                    "Nama": 0.48,      # 48%
                    "Qty": 0.08,       # 8%
                    "Harga": 0.16,     # 16%
                    "Subtotal": 0.16   # 16%
                }
                # pastikan tidak ada kolom jadi < min_width
                min_widths = {"ID":80, "Nama":120, "Qty":50, "Harga":80, "Subtotal":80}
                for col in ("ID","Nama","Qty","Harga","Subtotal"):
                    w = max(int(total_width * pct[col]), min_widths.get(col, 50))
                    cart_tree.column(col, width=w)
            except Exception:
                pass

        # Bind resize event to cart_frame so columns update responsively
        cart_frame.bind("<Configure>", _on_cart_frame_configure)
        # =================================================

        def refresh_cart():
            for r in cart_tree.get_children(): cart_tree.delete(r)
            for it in cart.items:
                cart_tree.insert("", "end", values=(it.id, it.name, it.qty, f"{it.price:.2f}", f"{it.subtotal:.2f}"))
            total_var.set(format_rupiah(cart.total()))
        total_var = tk.StringVar(); total_var.set("0.00")
        ttk.Label(right, text="Total:").pack(anchor="w", pady=(8,0))
        ttk.Label(right, textvariable=total_var, font=("Segoe UI", 14, "bold")).pack(anchor="w")

        def edit_qty():
            sel = cart_tree.selection()
            if not sel: return
            vals = cart_tree.item(sel[0],"values")
            cur_qty = int(vals[2])
            try:
                newq = simpledialog.askinteger("Ubah Qty", f"Ubah jumlah untuk {vals[1]}:", initialvalue=cur_qty, minvalue=1)
            except:
                newq = None
            if newq is None: return
            for it in cart.items:
                if it.id == str(vals[0]):
                    it.qty = int(newq); break
            refresh_cart()

        def remove_item():
            sel = cart_tree.selection()
            if not sel: return
            vals = cart_tree.item(sel[0],"values")
            cart.remove(vals[0]); refresh_cart()

        ttk.Button(right, text="Ubah Qty", command=edit_qty).pack(fill="x", pady=(6,2))
        ttk.Button(right, text="Hapus Item", command=remove_item).pack(fill="x", pady=(0,6))

        pay_frame = ttk.Frame(right); pay_frame.pack(fill="x", pady=(12,6)); pay_frame.columnconfigure(1, weight=1)
        ttk.Label(pay_frame, text="Metode Pembayaran:").grid(row=0, column=0, sticky="w")
        metode_var = tk.StringVar(); metode_var.set("Pembayaran")
        # buat combobox dan simpan object agar bisa bind
        metode_combo = ttk.Combobox(pay_frame, textvariable=metode_var, values=["TUNAI","QRIS"], state="readonly")
        metode_combo.grid(row=0, column=1, sticky="e")

        ttk.Label(pay_frame, text="Bayar (Rp):").grid(row=1, column=0, sticky="w", pady=(6,0))
        bayar_var = tk.StringVar()
        bayar_entry = ttk.Entry(
            pay_frame,
            textvariable=bayar_var,
            font=("Segoe UI", 16, "bold"),   # ukuran font diperbesar
            width=20
        )
        bayar_entry.grid(row=1, column=1, sticky="ew", pady=(6,0))

        def format_rupiah_input(value):
            value = "".join(ch for ch in value if ch.isdigit())
            if not value:
                return ""
            value = int(value)
            return "{:,}".format(value).replace(",", ".")
        
        def on_bayar_key(event):
            raw = bayar_entry.get()
            formatted = format_rupiah_input(raw)
            bayar_var.set(formatted)

        bayar_entry.bind("<KeyRelease>", on_bayar_key)

        def update_bayar_for_qris(event=None):
            metode = metode_var.get()
            if metode == "QRIS":
                try:
                    # total_var biasanya berformat "Rp 12.000" atau "12000", kita ambil angka saja
                    total_raw = total_var.get().replace("Rp", "").replace(".", "").strip()
                    total_val = int(float(total_raw or 0))
                except:
                    total_val = 0
                # set bayar sama dengan total, memakai format yang sama seperti input (tanpa "Rp")
                bayar_var.set(format_rupiah_input(str(total_val)))
                try:
                    bayar_entry.config(state="readonly")
                except:
                    pass
            else:
                try:
                    bayar_entry.config(state="normal")
                except:
                    pass

        # bind combobox selection ke fungsi updater
        metode_combo.bind("<<ComboboxSelected>>", update_bayar_for_qris)
        # jalankan sekali supaya status awal konsisten (mis. jika default sudah QRIS)
        update_bayar_for_qris()
            
        def do_checkout():
            try:
               bayar_amt = float(bayar_var.get().replace(".","") or 0)
            except:
                messagebox.showwarning("Peringatan", "Masukkan jumlah bayar yang benar."); return
            total = float(total_var.get().replace("Rp","").replace(".","").strip() or 0)
            if bayar_amt < total:
                messagebox.showerror(
                    "Pembayaran Kurang",
                    f"Total belanja: {format_rupiah(total)}\n"
                    f"Pembayaran: {format_rupiah(bayar_amt)}\n\n"
                    "Pembayaran kurang! Transaksi dibatalkan."
                )
                return
            df = ensure_datafile(); df["ID"] = df["ID"].astype(str)
            now = datetime.datetime.now().strftime("%d-%m-%Y")
            # --- Generate invoice number: INVDDMMYYYY + running (reset tiap hari) ---
            import json
            counter_file = os.path.join(INVOICES_DIR, "counter.json")
            today = datetime.datetime.now().strftime("%d%m%Y")

            # baca counter (safely)
            last_date = None
            last_num = 0
            try:
                if os.path.exists(counter_file):
                    with open(counter_file, "r", encoding="utf-8") as cf:
                        data = json.load(cf)
                        last_date = data.get("date")
                        last_num = int(data.get("last", 0))
            except Exception:
                # jika file korup/format tak terduga, kita reset counter
                last_date = None
                last_num = 0

            # tentukan next number
            if last_date == today:
                next_num = last_num + 1
            else:
                next_num = 1

            # simpan counter kembali
            try:
                with open(counter_file, "w", encoding="utf-8") as cf:
                    json.dump({"date": today, "last": next_num}, cf)
            except Exception:
                # jika gagal menulis file, tetap buat invoice dengan next_num,
                # tetapi beri tahu di log (opsional)
                pass

            no_inv = f"INV{today}{next_num:03d}"
            # --- end generate ---
            for it in cart.items:
                row = df[df["ID"]==str(it.id)]
                if row.empty:
                    messagebox.showwarning("Peringatan", f"Produk {it.name} tidak ditemukan. Checkout dibatalkan."); return
                idx = df.index[df["ID"]==str(it.id)][0]
                cur = int(df.at[idx, "Stok"])
                if it.qty > cur:
                    messagebox.showwarning("Peringatan", f"Stok tidak cukup untuk {it.name}. Checkout dibatalkan."); return
            for it in cart.items:
                idx = df.index[df["ID"]==str(it.id)][0]
                cur = int(df.at[idx, "Stok"])
                df.at[idx, "Stok"] = cur - it.qty
                harga_modal = float(df.at[idx, "Harga_Modal"]) if "Harga_Modal" in df.columns else None
                Kategori = df.at[idx, "Kategori"] if "Kategori" in df.columns else "-"
                log_data = {
                    "Tanggal": now,
                    "ID": it.id,
                    "Nama": it.name,
                    "Kategori": Kategori,  # PASTIKAN DISIMPAN
                    "Jumlah": str(it.qty),
                    "Harga_Jual": f"{it.price:.2f}",
                    "Total_Harga": f"{it.subtotal:.2f}",
                    "Sisa_Stok": str(df.at[idx, "Stok"]),
                    "User": "Kasir",
                    "No_Invoice": no_inv,
                    "Metode_Pembayaran": metode_var.get()
                }
                
                # Tambahkan harga modal jika ada
                if harga_modal is not None:
                    log_data["Harga_Modal"] = f"{harga_modal:.2f}"
                    
                append_log(LOG_KELUAR, log_data)
            save_data(df)
            
            # --- REFRESH UI PRODUK & STOK (otomatis setelah checkout) ---
            # Directly call the local loader functions defined within open_cashier scope.
            # Avoid checking globals() or self attributes which may not reference these local functions.
            try:
                try:
                    load_products()
                except Exception as e:
                    print("load_products() gagal:", e)

                try:
                    refresh_cart()
                except Exception as e:
                    print("refresh_cart() gagal:", e)

                try:
                    if hasattr(self, "load_table"):
                        self.load_table(show_warning=False)
                except Exception as e:
                    print("self.load_table() gagal:", e)

                try:
                    if hasattr(self, "root"):
                        self.root.update_idletasks()
                except:
                    pass
            except Exception as e:
                print("Gagal melakukan refresh stok:", e)
            total_items = sum(it.qty for it in cart.items)
            subtotal = cart.total()
            bayar_val = bayar_amt
            kembali = bayar_amt - subtotal
            ensure_log(PENJUALAN_FILE, ["No_Invoice","Tanggal","Total_Item","Subtotal","Diskon","Pajak","Total","Pembayaran","Bayar","Kembali","User"])
            penj_row = {"No_Invoice": no_inv, "Tanggal": now, "Total_Item": str(total_items), "Subtotal": f"{subtotal:.2f}", "Diskon": "0.00", "Pajak": "0.00", "Total": f"{subtotal:.2f}", "Pembayaran": metode_var.get(), "Bayar": f"{bayar_val:.2f}", "Kembali": f"{kembali:.2f}", "User": "Kasir"}
            append_log(PENJUALAN_FILE, penj_row)
            inv_path = os.path.join(INVOICES_DIR, f"{no_inv}.json")
            with open(inv_path, "w", encoding="utf-8") as f:
                json.dump([{"ID": it.id, "Nama": it.name, "Qty": it.qty, "Harga": f"{it.price:.2f}", "Subtotal": f"{it.subtotal:.2f}"} for it in cart.items], f, ensure_ascii=False, indent=2)
            # Buat struk kecil
            self._generate_receipt_pdf(no_inv, cart, subtotal, bayar_val, kembali, metode_var.get())

            # Buat invoice A4 lengkap (jika tersedia logo)
            try:
                self._generate_invoice_A4(no_inv, cart, subtotal, bayar_val, kembali, metode_var.get())
            except Exception:
                pass
            messagebox.showinfo("Sukses", f"Transaksi selesai. No Invoice: {no_inv}")

            # --- CLEAR/REFRESH ALL FORM FIELDS AFTER SUCCESSFUL CHECKOUT ---
            try:
                # clear cart and refresh cart view & totals
                try:
                    cart.clear()
                except Exception as e:
                    print("cart.clear() gagal:", e)
                try:
                    refresh_cart()
                except Exception as e:
                    print("refresh_cart() gagal:", e)
                # reset payment fields
                try:
                    bayar_var.set("")
                except Exception as e:
                    print("bayar_var reset gagal:", e)
                try:
                    search_var.set("")
                except Exception as e:
                    print("search_var reset gagal:", e)
                try:
                    metode_var.set("Tunai")
                except Exception as e:
                    print("metode_var reset gagal:", e)
                try:
                    if hasattr(search_entry, "focus_set"):
                        search_entry.focus_set()
                except Exception as e:
                    print("focus search_entry gagal:", e)
                try:
                    if hasattr(self, "load_table"):
                        self.load_table(show_warning=False)
                except Exception as e:
                    print("self.load_table() gagal:", e)
            except Exception as e:
                print("Gagal membersihkan/refresh form setelah checkout:", e)


        ttk.Button(right, text="Checkout / Bayar", command=do_checkout, style="Accent.TButton").pack(fill="x", pady=(12,6))

        def load_products():
            for r in prod_tree.get_children(): prod_tree.delete(r)
            df = ensure_datafile()
            for _, row in df.iterrows():
                prod_tree.insert("", "end", values=(row["ID"], row["Nama"], f"{float(row['Harga_Jual']):.2f}", int(row["Stok"])))

    
    def _generate_receipt_pdf(self, no_inv, cart, subtotal, bayar_val, kembali, metode):
        from reportlab.lib.units import mm
        pdf_path = os.path.join(LAPORAN_DIR, "struk_{}.pdf".format(no_inv))
        doc = SimpleDocTemplate(pdf_path, pagesize=F4)
        styles = getSampleStyleSheet()
        elems = [
            Paragraph("Struk Penjualan - {}".format(no_inv), styles["Title"]),
            Spacer(1,6)
        ]
        elems.append(Paragraph("Tanggal: {}".format(__import__('datetime').datetime.now().strftime('%d-%m-%Y %S:%H:%M')), styles["Normal"]))
        elems.append(Spacer(1,6))

        small = ParagraphStyle("small", parent=styles["Normal"], fontSize=9, leading=11)

        # --- Items table with numbering ---
        data = [
            [
                Paragraph('<b>No.</b>', small),
                Paragraph('<b>Nama Barang</b>', small),
                Paragraph('<b>Qty</b>', small),
                Paragraph('<b>Harga</b>', small),
                Paragraph('<b>Subtotal</b>', small)
            ]
        ]

        num = 1
        for it in cart.items:
            data.append([
                Paragraph(str(num), small),
                Paragraph(str(it.name), small),
                Paragraph(str(it.qty), small),
                Paragraph(format_rupiah(it.price), small),
                Paragraph(format_rupiah(it.subtotal), small)
            ])
            num += 1

        # Build table and style
        table = Table(data, colWidths=[12*mm, 95*mm, 18*mm, 30*mm, 30*mm], repeatRows=1)
        table.setStyle(TableStyle([
            ('GRID',(0,0),(-1,-1),0.25,colors.grey),
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#2F75B5')),
            ('TEXTCOLOR',(0,0),(-1,0),colors.white),
            ('ALIGN',(0,0),(0,-1),'CENTER'),        # No. center
            ('ALIGN',(2,1),(2,-1),'CENTER'),        # Qty center
            ('ALIGN',(3,1),(-1,-1),'RIGHT'),        # Harga & Subtotal right-aligned
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
        ]))

        elems.append(table)
        elems.append(Spacer(1,8))
        elems.append(Paragraph("Subtotal: {}".format(format_rupiah(subtotal)), styles["Normal"]))
        elems.append(Paragraph("Bayar: {}".format(format_rupiah(bayar_val)), styles["Normal"]))
        elems.append(Paragraph("Kembali: {}".format(format_rupiah(kembali)), styles["Normal"]))
        elems.append(Paragraph("Metode: {}".format(metode), styles["Normal"]))
        doc.build(elems)
        # Receipt PDF saved; do NOT auto-open to avoid duplicate printing.
        # To open manually, call os.startfile(path) from caller if needed.



    def _generate_invoice_A4(self, no_inv, cart, subtotal, bayar_val, kembali, metode):
        #Generate a portrait A4 invoice (PDF) using company logo if available.
        #Saves to INVOICES_DIR/invoice_{no_inv}.pdf
        try:
            from reportlab.lib.pagesizes import A4
            from reportlab.lib.units import mm
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, Table, TableStyle
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib import colors
            import os
        except Exception as e:
            print('ReportLab is required to generate invoice A4:', e)
            return

        # Output path
        pdf_path = os.path.join(INVOICES_DIR, f"invoice_{no_inv}.pdf")

        # Setup document
        doc = SimpleDocTemplate(pdf_path, pagesize=A4, rightMargin=15*mm, leftMargin=15*mm, topMargin=12*mm, bottomMargin=12*mm)
        styles = getSampleStyleSheet()
        normal = styles['Normal']
        title_style = ParagraphStyle('TitleCenter', parent=styles['Heading1'], alignment=1, fontSize=20, spaceAfter=2)
        title_style1 = ParagraphStyle('TitleCenter', parent=normal, alignment=1, fontSize=10, spaceAfter=2)
        small = ParagraphStyle('small', parent=normal, fontSize=9, leading=11)
        note = ParagraphStyle('note', parent=small, italic=True)

        elems = []

        # Find logo file (prefer workspace or /mnt/data upload)
        possible_logos = [r"D:\APLIKASI UMA\data\Logo2.png"]
        logo_path = None
        for p in possible_logos:
            try:
                if p and os.path.exists(p):
                    logo_path = p
                    break
            except:
                pass     
      # Header with logo left + company details
        
        # ===========================
        # HEADER (LOGO + INFO TOKO)
        # ===========================
        header_cells = []

        # Kolom kiri (logo) -- resize image with PIL to avoid page overflow
        if logo_path:
            try:
                from PIL import Image as PILImage
                # desired max size in mm
                max_w_mm = 40
                max_h_mm = 40
                from reportlab.lib.units import mm as _mm
                max_w_pt = max_w_mm * _mm  # points
                max_h_pt = max_h_mm * _mm  # points

                # Open image and create thumbnail while preserving aspect ratio
                img = PILImage.open(logo_path)
                # convert RGBA to RGB to avoid issues
                if img.mode in ('RGBA', 'LA'):
                    bg = PILImage.new("RGB", img.size, (255,255,255))
                    bg.paste(img, mask=img.split()[3])
                    img = bg
                # Determine current size in pixels
                w_px, h_px = img.size
                # Assume saving with DPI=72 so 1 pixel -> 1 point; compute scale factor
                scale = min(max_w_pt / w_px, max_h_pt / h_px, 1.0)
                new_w = max(1, int(w_px * scale))
                new_h = max(1, int(h_px * scale))
                img = img.resize((new_w, new_h), PILImage.LANCZOS)
                # Save temporary thumbnail with 72 dpi so ReportLab interprets pixels as points
                tmp_name = os.path.join(os.getcwd(), "invoice_logo_thumb_" + os.path.basename(logo_path))
                try:
                    img.save(tmp_name, dpi=(72,72))
                except Exception:
                    img.save(tmp_name)
                rlimg = RLImage(tmp_name, width=new_w, height=new_h)
                header_cells.append(rlimg)
            except Exception as e:
                print("ERROR LOGO (resize/load):", e)
                # fallback: leave empty cell so layout remains
                header_cells.append("")
        else:
            header_cells.append("")

        # Kolom kanan (info toko)
        comp_info = []
        comp_info.append(Paragraph('<b>TOKO JUAL BELI UMA</b>', title_style))
        comp_info.append(Paragraph('Alamat I : Jalan Kolam Nomor 1 Medan Estate', title_style1))
        comp_info.append(Paragraph('Alamat II: Jalan Gedung PBSI Nomor 1 Medan Estate', title_style1))
        comp_info.append(Paragraph('Telp: 0852-7690-3884 | Website: jualbeli.uma.ac.id', title_style1))

        header_cells.append(comp_info)

        # Tabel header (2 kolom: logo | info)
        header_table = Table([header_cells], colWidths=[45*mm, 120*mm])
        header_table.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'MIDDLE')]))

        elems.append(header_table)
        elems.append(Spacer(1,6))


        # Invoice meta
        big_title = ParagraphStyle("big_title", parent=small, fontSize=12, leading=16)
        elems.append(Paragraph(f'INVOICE: <b>{no_inv}</b>', big_title))
        elems.append(Paragraph('Tanggal: {}'.format(__import__('datetime').datetime.now().strftime('%d-%m-%Y %S:%H:%M')), big_title))
        elems.append(Paragraph(f'Metode Pembayaran: {metode}', big_title))
        elems.append(Spacer(1,8))

        # Items table
        data = [
            [
                Paragraph('<b>No.</b>', small),
                Paragraph('<b>Nama Barang</b>', small),
                Paragraph('<b>Qty</b>', small),
                Paragraph('<b>Harga</b>', small),
                Paragraph('<b>Subtotal</b>', small)
            ]
        ]

        num = 1
        for it in cart.items:
            data.append([
                Paragraph(str(num), small),
                Paragraph(str(it.name), small),
                Paragraph(str(it.qty), small),
                Paragraph(format_rupiah(it.price), small),
                Paragraph(format_rupiah(it.subtotal), small)
            ])
            num += 1

        # Adjust column widths for A4 layout
        table = Table(
            data,
            colWidths=[12*mm, 80*mm, 18*mm, 30*mm, 30*mm],  # sesuaikan bila perlu
            repeatRows=1
        )
        table.setStyle(TableStyle([
            ('GRID',(0,0),(-1,-1),0.25,colors.grey),
            ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#2F75B5')),
            ('TEXTCOLOR',(0,0),(-1,0),colors.white),
            ('ALIGN',(0,0),(0,-1),'CENTER'),        # No. center
            ('ALIGN',(2,1),(2,-1),'CENTER'),        # Qty center
            ('ALIGN',(3,1),(-1,-1),'RIGHT'),        # Harga & subtotal right-aligned
            ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
        ]))

        elems.append(table)
        elems.append(Spacer(1,8))
        # Totals right-aligned
        totals_table = Table([
            ['', Paragraph('<b>Total</b>', small), Paragraph(format_rupiah(subtotal), small)],
            ['', Paragraph('Bayar', small), Paragraph(format_rupiah(bayar_val), small)],
            ['', Paragraph('Kembali', small), Paragraph(format_rupiah(kembali), small)]
        ], colWidths=[95*mm, 40*mm, 40*mm])
        totals_table.setStyle(TableStyle([('ALIGN', (1,0), (-1,-1), 'RIGHT')]))

        elems.append(totals_table)
        elems.append(Spacer(1,10))
        elems.append(Paragraph('Terima kasih atas kunjungan Anda!', small))
        elems.append(Spacer(1,6))
        elems.append(Paragraph('Catatan: Simpan invoice ini sebagai bukti pembelian.', note))

        # Try to build PDF
        try:
            doc.build(elems)
            try:
                os.startfile(pdf_path)
            except Exception:
                pass
        except Exception as e:
            print('Gagal membuat invoice A4:', e)

def update_logs_after_edit(item_id, new_name, new_harga_jual, new_harga_modal=None):
    try:
        log_file = LOG_KELUAR
        if not os.path.exists(log_file):
            return
        df = pd.read_excel(log_file, dtype=str)
        if "ID" not in df.columns:
            return
        df["ID"] = df["ID"].astype(str)
        changed = df["ID"] == str(item_id)
        if not changed.any():
            return
        if "Nama" in df.columns:
            df.loc[changed, "Nama"] = new_name
        if "Harga_Jual" in df.columns:
            df.loc[changed, "Harga_Jual"] = f"{float(new_harga_jual):.2f}"
        if new_harga_modal is not None and "Harga_Modal" in df.columns:
            df.loc[changed, "Harga_Modal"] = f"{float(new_harga_modal):.2f}"
        if "Jumlah" in df.columns and "Total_Harga" in df.columns:
            try:
                df["Total_Harga"] = pd.to_numeric(df["Jumlah"], errors="coerce") * float(new_harga_jual)
            except Exception:
                pass
        df.to_excel(log_file, index=False)
    except Exception as e:
        print("update_logs_after_edit error:", e)

if __name__ == "__main__":
    root = tk.Tk(); app = StockApp(root); root.mainloop()
