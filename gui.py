import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
from backend import menu, ilce, tad_p, araziVasfi, redkabul, who, m2Olcer, buyukova, load_file


class ArsaAnalizGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Tarimsal Yapi Analiz Programı")
        self.root.geometry("800x600")
        self.root.configure(bg="#f0f0f0")
        
        self.rf = None
        self.excel_path = None
        self.secili_yil = 0
        
        self.setup_gui()
        
    def setup_gui(self):
        baslik = tk.Label(
            self.root,
            text="TARIMSAL YAPI ANALİZ PROGRAMI",
            font=("Arial", 20, "bold"),
            bg="#f0f0f0",
            fg="#2c3e50"
        )
        baslik.pack(pady=20)
        
        self.dosya_button = tk.Button(
            self.root,
            text="📁 EXCEL DOSYASI SEÇ",
            font=("Arial", 14, "bold"),
            bg="#3498db",
            fg="white",
            height=2,
            width=25,
            command=self.dosya_sec
        )
        self.dosya_button.pack(pady=10)
        
        self.dosya_label = tk.Label(
            self.root,
            text="Henüz dosya seçilmedi",
            font=("Arial", 11),
            bg="#f0f0f0",
            fg="#7f8c8d"
        )
        self.dosya_label.pack(pady=5)
        
        yil_frame = tk.Frame(self.root, bg="#f0f0f0")
        yil_frame.pack(pady=15)
        
        tk.Label(
            yil_frame,
            text="Yıl Seçiniz:",
            font=("Arial", 12),
            bg="#f0f0f0"
        ).pack(side=tk.LEFT, padx=5)
        
        self.yil_combobox = ttk.Combobox(
            yil_frame,
            font=("Arial", 11),
            state="readonly",
            width=10
        )
        self.yil_combobox.pack(side=tk.LEFT, padx=5)
        self.yil_combobox.bind("<<ComboboxSelected>>", self.yil_secildi)
        
        tk.Button(
            yil_frame,
            text="Tüm Yıllar",
            font=("Arial", 10),
            bg="#95a5a6",
            fg="white",
            command=self.tum_yillar
        ).pack(side=tk.LEFT, padx=5)
        
        buton_frame = tk.Frame(self.root, bg="#f0f0f0")
        buton_frame.pack(pady=20)
        
        butonlar = [
            ("📍 İLÇE SAYISI", "ilce", "#27ae60"),
            ("🔢 TAD PORTAL NO", "tadportal", "#e74c3c"),
            ("🏞️ ARAZİ VASFI", "arazi vasfi", "#f39c12"),
            ("✅ DURUM DAĞILIMI", "durum", "#9b59b6"),
            ("👥 KİMDE GÖRÜNÜYOR", "kim", "#1abc9c"),
            ("📏 BASVURU METREKARELERI", "m2", "#34495e"),
            ("📐 BÜYÜKOVA SAYISI", "buyukova", "#d35400")
        ]
        
        for i, (text, komut, renk) in enumerate(butonlar):
            btn = tk.Button(
                buton_frame,
                text=text,
                font=("Arial", 12, "bold"),
                bg=renk,
                fg="white",
                height=2,
                width=18,
                command=lambda k=komut: self.analiz_yap(k)
            )
            btn.grid(row=i//3, column=i%3, padx=10, pady=8)
        
        tk.Button(
            buton_frame,
            text="➕ YENİ KAYIT EKLE",
            font=("Arial", 12, "bold"),
            bg="#2ecc71",
            fg="white",
            height=2,
            width=18,
            command=self.yeni_kayit_ekle
        ).grid(row=len(butonlar)//3 + 1, column=0, columnspan=3, pady=15)
        
        sonuc_frame = tk.Frame(self.root, bg="#ecf0f1", relief=tk.RIDGE, borderwidth=2)
        sonuc_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        tk.Label(
            sonuc_frame,
            text="SONUÇLAR",
            font=("Arial", 14, "bold"),
            bg="#ecf0f1",
            fg="#2c3e50"
        ).pack(pady=5)
        
        self.sonuc_text = scrolledtext.ScrolledText(
            sonuc_frame,
            font=("Arial", 11),
            height=10,
            wrap=tk.WORD
        )
        self.sonuc_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
    def dosya_sec(self):
        file_path = filedialog.askopenfilename(
            title="Excel Dosyası Seç",
            filetypes=[("Excel dosyaları", "*.xlsx *.xls")]
        )
        
        if file_path:
            result = load_file(file_path)
            if result["status"] == "ok":
                self.rf = result["rf"]
                self.excel_path = file_path
                self.dosya_label.config(text=f"✅ Dosya yüklendi: {file_path.split('/')[-1]}")
                self.yil_doldur()
                messagebox.showinfo("Başarılı", "Dosya başarıyla yüklendi!")
            else:
                messagebox.showerror("Hata", f"Dosya yüklenemedi:\n{result['message']}")
    
    def yil_doldur(self):
        if self.rf is not None:
            yillar = sorted(self.rf["YIL"].unique().tolist())
            self.yil_combobox['values'] = yillar
            if yillar:
                self.yil_combobox.set(yillar[-1])
                self.secili_yil = yillar[-1]
    
    def yil_secildi(self, event):
        if self.yil_combobox.get():
            self.secili_yil = int(self.yil_combobox.get())
    
    def tum_yillar(self):
        self.secili_yil = 0
        self.yil_combobox.set("")
        self.sonuc_text.delete(1.0, tk.END)
        self.sonuc_text.insert(tk.END, "Tüm yıllar için analiz yapılacak\n")
    
    def analiz_yap(self, komut):
        if self.rf is None:
            messagebox.showwarning("Uyarı", "Lütfen önce bir Excel dosyası seçin!")
            return
        
        self.sonuc_text.delete(1.0, tk.END)
        yil_text = "Tüm Yıllar" if self.secili_yil == 0 else f"{self.secili_yil} Yılı"
        self.sonuc_text.insert(tk.END, f"📊 {yil_text} için {komut.upper()} Analizi\n")
        self.sonuc_text.insert(tk.END, "="*50 + "\n\n")
        
        try:
            if komut == "ilce":
                result = ilce(self.rf, self.secili_yil)
                self.sonuc_text.insert(tk.END, f"📍 Toplam İlçe Sayısı: {result['value']}\n")
                
            elif komut == "tadportal":
                result = tad_p(self.rf, self.secili_yil)
                if result["type"] == "data":
                    self.sonuc_text.insert(tk.END, f"🔢 Toplam TAD Portal Sayısı: {len(result['value'])}\n")
                    self.sonuc_text.insert(tk.END, "Portal Numaraları:\n")
                    for i, no in enumerate(result['value'][:20], 1):
                        self.sonuc_text.insert(tk.END, f"{i:2d}. {no}\n")
                    if len(result['value']) > 20:
                        self.sonuc_text.insert(tk.END, f"... ve {len(result['value'])-20} tane daha\n")
                        
            elif komut == "arazi vasfi":
                result = araziVasfi(self.rf, self.secili_yil)
                self.sonuc_text.insert(tk.END, f"🏞️ Toplam Kayıt: {result['toplam']}\n\n")
                self.sonuc_text.insert(tk.END, "Arazi Vasfı Dağılımı:\n")
                for vasif, sayi in sorted(result['value'].items(), key=lambda x: x[1], reverse=True):
                    yuzde = (sayi / result['toplam']) * 100
                    self.sonuc_text.insert(tk.END, f"• {vasif}: {sayi} (%{yuzde:.1f})\n")
                    
            elif komut == "durum":
                result = redkabul(self.rf, self.secili_yil)
                self.sonuc_text.insert(tk.END, f"✅ Toplam Kayıt: {result['toplam']}\n\n")
                self.sonuc_text.insert(tk.END, "Durum Dağılımı:\n")
                for durum, sayi in result['value'].items():
                    yuzde = (sayi / result['toplam']) * 100
                    self.sonuc_text.insert(tk.END, f"• {durum}: {sayi} (%{yuzde:.1f})\n")
                    
            elif komut == "kim":
                result = who(self.rf, self.secili_yil)
                self.sonuc_text.insert(tk.END, f"👥 Genel Toplam: {result['genel_toplam']}\n\n")
                self.sonuc_text.insert(tk.END, "Kimde Görünüyor Dağılımı:\n")
                df = result['value']
                self.tablo_penceresi_goster(df, "Kimde Görünüyor Dağılımı")
                    
            elif komut == "m2":
                self.m2_penceresi()
                return
                
            elif komut == "buyukova":
                result = buyukova(self.rf, self.secili_yil)
                self.sonuc_text.insert(tk.END, f"📐 Toplam BÜYÜKOVA Sayısı: {result['toplam']}\n")
                
        except Exception as e:
            self.sonuc_text.insert(tk.END, f"❌ Hata: {str(e)}\n")
    
    def m2_penceresi(self):
        pencere = tk.Toplevel(self.root)
        pencere.title("Başvuru Metrekareleri")
        pencere.geometry("400x300")
        pencere.configure(bg="#f0f0f0")
        
        tk.Label(
            pencere,
            text="Metrekare hesaplanacak sütunu seçin:",
            font=("Arial", 12),
            bg="#f0f0f0"
        ).pack(pady=20)
        
        sutun_listesi = list(self.rf.columns)
        sutun_listbox = tk.Listbox(
            pencere,
            font=("Arial", 10),
            height=10
        )
        sutun_listbox.pack(pady=10, padx=30, fill=tk.BOTH, expand=True)
        
        for sutun in sutun_listesi:
            sutun_listbox.insert(tk.END, sutun)
        
        def hesapla():
            secili = sutun_listbox.curselection()
            if secili:
                sutun_adi = sutun_listesi[secili[0]]
                result = m2Olcer(self.rf, self.secili_yil, sutun_adi)
                
                if result["type"] == "error":
                    messagebox.showerror("Hata", result["message"])
                else:
                    self.sonuc_text.delete(1.0, tk.END)
                    yil_text = "Tüm Yıllar" if self.secili_yil == 0 else f"{self.secili_yil} Yılı"
                    self.sonuc_text.insert(tk.END, f"📏 {yil_text} için Metrekare Analizi\n")
                    self.sonuc_text.insert(tk.END, "="*50 + "\n\n")
                    self.sonuc_text.insert(tk.END, f"📐 Sütun: {sutun_adi}\n")
                    self.sonuc_text.insert(tk.END, f"📊 Başvuru Metrekareleri: {result['value']:,.2f} m²\n")
                    
                pencere.destroy()
        
        tk.Button(
            pencere,
            text="HESAPLA",
            font=("Arial", 12, "bold"),
            bg="#27ae60",
            fg="white",
            command=hesapla
        ).pack(pady=10)
    
    def tablo_penceresi_goster(self, df, baslik):
        pencere = tk.Toplevel(self.root)
        pencere.title(baslik)
        pencere.geometry("800x500")
        pencere.configure(bg="#f0f0f0")
        
        tk.Label(
            pencere,
            text=baslik,
            font=("Arial", 14, "bold"),
            bg="#f0f0f0",
            fg="#2c3e50"
        ).pack(pady=10)
        
        frame = tk.Frame(pencere, bg="#f0f0f0")
        frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        scrollbar_y = ttk.Scrollbar(frame)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        
        scrollbar_x = ttk.Scrollbar(frame, orient=tk.HORIZONTAL)
        scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        tree = ttk.Treeview(
            frame,
            yscrollcommand=scrollbar_y.set,
            xscrollcommand=scrollbar_x.set,
            show="headings"
        )
        
        scrollbar_y.config(command=tree.yview)
        scrollbar_x.config(command=tree.xview)
        
        sutunlar = ['KİŞİ'] + list(df.columns)
        tree['columns'] = sutunlar
        
        tree.column('KİŞİ', width=150, minwidth=100)
        tree.heading('KİŞİ', text='KİŞİ')
        
        for col in df.columns:
            tree.column(col, width=100, minwidth=50)
            tree.heading(col, text=col)
        
        for idx, row in df.iterrows():
            values = [str(idx)] + [row[col] for col in df.columns]
            tree.insert('', tk.END, values=values)
        
        tree.pack(fill=tk.BOTH, expand=True)
        
        tk.Button(
            pencere,
            text="KAPAT",
            font=("Arial", 11),
            bg="#e74c3c",
            fg="white",
            command=pencere.destroy
        ).pack(pady=10)
    
    def yeni_kayit_ekle(self):
        if self.rf is None:
            messagebox.showwarning("Uyarı", "Önce bir Excel dosyası yükleyin!")
            return
        
        pencere = tk.Toplevel(self.root)
        pencere.title("Yeni Kayıt Ekle")
        pencere.geometry("600x700")
        pencere.configure(bg="#f0f0f0")
        
        tk.Label(
            pencere,
            text="Yeni kayıt bilgilerini girin",
            font=("Arial", 14, "bold"),
            bg="#f0f0f0",
            fg="#2c3e50"
        ).pack(pady=15)
        
        canvas = tk.Canvas(pencere, bg="#f0f0f0")
        scrollbar = ttk.Scrollbar(pencere, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#f0f0f0")
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True, padx=20, pady=10)
        scrollbar.pack(side="right", fill="y")
        
        self.entry_widgets = {}
        for col in self.rf.columns:
            frame = tk.Frame(scrollable_frame, bg="#f0f0f0")
            frame.pack(fill="x", pady=6)
            
            tk.Label(
                frame,
                text=f"{col}:",
                font=("Arial", 11),
                bg="#f0f0f0",
                width=50,
                anchor="e"
            ).pack(side="left", padx=10)
            
            entry = tk.Entry(frame, font=("Arial", 11), width=40)
            entry.pack(side="left", padx=10, fill="x", expand=True)
            
            self.entry_widgets[col] = entry
        
        def kaydet():
            yeni_veri = {}
            for col, entry in self.entry_widgets.items():
                deger = entry.get().strip()
                yeni_veri[col] = deger if deger else pd.NA

            # Convert known numeric columns to correct type
            numeric_columns = ["YIL"]  # add others if needed, e.g. "ALAN_m2", "PARSEL_ALANI", etc.
            for col in numeric_columns:
                if col in yeni_veri and pd.notna(yeni_veri[col]):
                    try:
                        yeni_veri[col] = int(yeni_veri[col])   # or float() if decimals possible
                    except (ValueError, TypeError):
                        messagebox.showerror("Geçersiz Veri", f"'{col}' alanı sayısal olmalıdır (ör: 2025).")
                        return

            try:
                yeni_satir = pd.DataFrame([yeni_veri], columns=self.rf.columns)

                # Optional: force YIL column to be integer in the whole dataframe
                if "YIL" in self.rf.columns:
                    self.rf["YIL"] = pd.to_numeric(self.rf["YIL"], errors="coerce").astype("Int64")

                self.rf = pd.concat([self.rf, yeni_satir], ignore_index=True)

                save_path = self.excel_path
                if not save_path:
                    save_path = filedialog.asksaveasfilename(
                        defaultextension=".xlsx",
                        filetypes=[("Excel dosyaları", "*.xlsx")],
                        title="Dosyayı kaydet"
                    )

                if save_path:
                    self.rf.to_excel(save_path, index=False)
                    self.excel_path = save_path
                    self.dosya_label.config(text=f"✅ Dosya: {save_path.split('/')[-1]} (güncellendi)")
                    messagebox.showinfo("Başarılı", "Yeni kayıt eklendi ve dosya kaydedildi.")
                    self.yil_doldur()
                    pencere.destroy()
                else:
                    messagebox.showinfo("İptal", "Kayıt eklendi ancak dosya kaydedilmedi.")

            except Exception as e:
                messagebox.showerror("Hata", f"Kayıt eklenemedi:\n{str(e)}")
        
        tk.Button(
            pencere,
            text="KAYDET",
            font=("Arial", 12, "bold"),
            bg="#27ae60",
            fg="white",
            width=20,
            command=kaydet
        ).pack(pady=20)


def main():
    root = tk.Tk()
    app = ArsaAnalizGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
