"""
Emin Dosya - Eğitim ve Rapor Takip Sistemi
--------------------------------------------
Birden fazla eğitimi tek panelden yönetmeyi, katılımcı listesi ile
teslim edilen belgeleri karşılaştırmayı ve eksik listesini Excel'e
aktarmayı sağlayan masaüstü uygulaması.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import os
import re
import json
import difflib
from datetime import datetime

# openpyxl, güzel formatlanmış Excel raporu için kullanılıyor
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

VERI_DOSYASI = "egitimler_veri.json"

# Bulanık eşleşme (yazım hatası toleransı) için benzerlik eşiği.
# 1.0 = birebir aynı, 0.0 = alakasız. 0.80 pratikte 1-2 harflik farkları yakalar.
BULANIK_ESIK = 0.80


# ---------------------------------------------------------------------------
# Türkçe karakterlere duyarlı normalleştirme
# ---------------------------------------------------------------------------
def turkce_normallestir(metin):
    """
    Python'un standart .lower() fonksiyonu Türkçe İ/I harflerini yanlış
    küçültür (İ -> 'i̇' iki karakter, I -> 'i' - oysa 'ı' olmalı).
    Bu yüzden karşılaştırma öncesi bu harfleri elle çeviriyoruz, ayrıca
    fazladan boşlukları ve noktalama işaretlerini de sadeleştiriyoruz.
    """
    if metin is None:
        return ""
    metin = str(metin).strip()
    metin = metin.replace("İ", "i").replace("I", "ı")
    metin = metin.lower()
    metin = re.sub(r"[._\-]+", " ", metin)   # noktalama -> boşluk
    metin = re.sub(r"\s+", " ", metin).strip()
    return metin


def dosya_govdesi(dosya_adi):
    """Dosya adından uzantıyı atar (Ahmet Yılmaz.pdf -> Ahmet Yılmaz)."""
    return os.path.splitext(dosya_adi)[0]


def kelime_benzerligi(isim_norm, dosya_govde_norm):
    """
    İsmin, bir dosya adı gövdesiyle ne kadar benzediğini 0-1 arası döner.
    Kelime kelime en iyi eşleşmeye bakar; böylece dosya adında
    'Egitim Raporu' gibi fazladan kelimeler olsa da isim kelimeleri
    doğru şekilde karşılaştırılır.
    """
    isim_kelimeler = isim_norm.split()
    dosya_kelimeler = dosya_govde_norm.split()
    if not isim_kelimeler or not dosya_kelimeler:
        return 0.0

    toplam = 0.0
    for ik in isim_kelimeler:
        en_iyi = max(
            (difflib.SequenceMatcher(None, ik, dk).ratio() for dk in dosya_kelimeler),
            default=0.0,
        )
        toplam += en_iyi
    return toplam / len(isim_kelimeler)


def belge_eslestir(isim, dosyalar):
    """
    Bir katılımcı adını klasördeki dosyalarla karşılaştırır.
    Dönüş: ("kesin", dosya_adi, 1.0) | ("olasi", dosya_adi, oran) | ("yok", None, 0.0)
    """
    isim_norm = turkce_normallestir(isim)

    # 1) Kesin eşleşme: isim, dosya adının içinde birebir geçiyor mu?
    for dosya in dosyalar:
        if isim_norm in turkce_normallestir(dosya_govdesi(dosya)):
            return ("kesin", dosya, 1.0)

    # 2) Kesin yoksa: yazım hatalarına toleranslı bulanık eşleşme dene
    en_iyi_dosya, en_iyi_oran = None, 0.0
    for dosya in dosyalar:
        oran = kelime_benzerligi(isim_norm, turkce_normallestir(dosya_govdesi(dosya)))
        if oran > en_iyi_oran:
            en_iyi_oran, en_iyi_dosya = oran, dosya

    if en_iyi_dosya is not None and en_iyi_oran >= BULANIK_ESIK:
        return ("olasi", en_iyi_dosya, en_iyi_oran)

    return ("yok", None, 0.0)

# ---------------------------------------------------------------------------
# Renk / stil sabitleri
# ---------------------------------------------------------------------------
RENK_ARKAPLAN = "#f4f6f9"
RENK_SIDEBAR = "#1e2a3a"
RENK_SIDEBAR_SECILI = "#2563eb"
RENK_KART = "#ffffff"
RENK_MAVI = "#2563eb"
RENK_MAVI_KOYU = "#1d4ed8"
RENK_YESIL = "#16a34a"
RENK_KIRMIZI = "#dc2626"
RENK_TURUNCU = "#d97706"
RENK_METIN = "#1e293b"
RENK_METIN_SOFT = "#64748b"

FONT_BASLIK = ("Segoe UI", 15, "bold")
FONT_ALT_BASLIK = ("Segoe UI", 10)
FONT_NORMAL = ("Segoe UI", 10)
FONT_KUCUK = ("Segoe UI", 9)
FONT_BUTON = ("Segoe UI", 10, "bold")


# ---------------------------------------------------------------------------
# Veri okuma / yazma
# ---------------------------------------------------------------------------
def veri_yukle():
    if os.path.exists(VERI_DOSYASI):
        try:
            with open(VERI_DOSYASI, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return []
    return []


def veri_kaydet(egitimler):
    with open(VERI_DOSYASI, "w", encoding="utf-8") as f:
        json.dump(egitimler, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Ana Uygulama
# ---------------------------------------------------------------------------
class EgitimTakipUygulamasi(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Emin Dosya - Eğitim ve Rapor Takip Sistemi")
        self.geometry("1050x650")
        self.minsize(900, 560)
        self.configure(bg=RENK_ARKAPLAN)

        self.egitimler = veri_yukle()          # tüm eğitimlerin listesi (dict)
        self.secili_index = None                # şu an açık olan eğitim
        self.aktif_filtre = "tumu"              # tumu / teslim / eksik
        self.arama_metni = tk.StringVar()
        self.arama_metni.trace_add("write", lambda *a: self._listeyi_guncelle())

        self._stil_ayarla()
        self._arayuzu_kur()
        self._sidebar_doldur()

    # ------------------------------------------------------------------
    # Stil
    # ------------------------------------------------------------------
    def _stil_ayarla(self):
        stil = ttk.Style(self)
        stil.theme_use("clam")

        stil.configure("Sidebar.Treeview",
                        background=RENK_SIDEBAR, fieldbackground=RENK_SIDEBAR,
                        foreground="#e2e8f0", borderwidth=0, rowheight=40,
                        font=FONT_NORMAL)
        stil.map("Sidebar.Treeview",
                  background=[("selected", RENK_SIDEBAR_SECILI)],
                  foreground=[("selected", "#ffffff")])
        stil.layout("Sidebar.Treeview", [('Treeview.treearea', {'sticky': 'nswe'})])

        stil.configure("Detay.Treeview", rowheight=30, font=FONT_NORMAL,
                        background="white", fieldbackground="white")
        stil.configure("Detay.Treeview.Heading", font=("Segoe UI", 10, "bold"),
                        background="#e2e8f0", foreground=RENK_METIN)

        stil.configure("TNotebook", background=RENK_ARKAPLAN)

    # ------------------------------------------------------------------
    # Genel arayüz iskeleti: sol menü + sağ içerik
    # ------------------------------------------------------------------
    def _arayuzu_kur(self):
        ana_cerceve = tk.Frame(self, bg=RENK_ARKAPLAN)
        ana_cerceve.pack(fill="both", expand=True)

        # ---------------- SOL PANEL (Sidebar) ----------------
        self.sidebar = tk.Frame(ana_cerceve, bg=RENK_SIDEBAR, width=260)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        tk.Label(self.sidebar, text="📋 Eğitimlerim", font=("Segoe UI", 14, "bold"),
                 bg=RENK_SIDEBAR, fg="white").pack(pady=(22, 10), padx=18, anchor="w")

        yeni_btn = tk.Button(self.sidebar, text="＋ Yeni Eğitim Aç",
                              command=self.yeni_egitim_ekle,
                              bg=RENK_MAVI, fg="white", font=FONT_BUTON,
                              relief="flat", cursor="hand2", pady=8,
                              activebackground=RENK_MAVI_KOYU, activeforeground="white")
        yeni_btn.pack(fill="x", padx=18, pady=(0, 16))

        liste_cerceve = tk.Frame(self.sidebar, bg=RENK_SIDEBAR)
        liste_cerceve.pack(fill="both", expand=True, padx=10)

        self.sidebar_liste = ttk.Treeview(liste_cerceve, style="Sidebar.Treeview",
                                           show="tree", selectmode="browse")
        self.sidebar_liste.pack(fill="both", expand=True, side="left")
        self.sidebar_liste.bind("<<TreeviewSelect>>", self._egitim_secildi)

        kaydirma = ttk.Scrollbar(liste_cerceve, orient="vertical",
                                  command=self.sidebar_liste.yview)
        self.sidebar_liste.configure(yscrollcommand=kaydirma.set)
        kaydirma.pack(side="right", fill="y")

        alt_bilgi = tk.Label(self.sidebar, text="Emin Dosya © 2026",
                              bg=RENK_SIDEBAR, fg="#64748b", font=FONT_KUCUK)
        alt_bilgi.pack(side="bottom", pady=14)

        # ---------------- SAĞ PANEL (Detay) ----------------
        self.icerik = tk.Frame(ana_cerceve, bg=RENK_ARKAPLAN)
        self.icerik.pack(side="left", fill="both", expand=True)

        self._bos_ekran_goster()

    # ------------------------------------------------------------------
    # Hiçbir eğitim seçili değilken gösterilen karşılama ekranı
    # ------------------------------------------------------------------
    def _bos_ekran_goster(self):
        for w in self.icerik.winfo_children():
            w.destroy()

        orta = tk.Frame(self.icerik, bg=RENK_ARKAPLAN)
        orta.place(relx=0.5, rely=0.45, anchor="center")

        tk.Label(orta, text="📁", font=("Segoe UI", 42), bg=RENK_ARKAPLAN).pack()
        tk.Label(orta, text="Başlamak için bir eğitim seçin ya da yeni bir tane açın",
                 font=("Segoe UI", 12), bg=RENK_ARKAPLAN, fg=RENK_METIN_SOFT).pack(pady=8)

    # ------------------------------------------------------------------
    # Sidebar'ı veriden doldur
    # ------------------------------------------------------------------
    def _sidebar_doldur(self, secili_index=None):
        self.sidebar_liste.delete(*self.sidebar_liste.get_children())
        for i, e in enumerate(self.egitimler):
            eksik_sayi = len(e.get("eksikler", []))
            olasi_sayi = len(e.get("olasi_eslesmeler", []))
            etiket = f"  {e['ad']}"
            if e.get("son_inceleme"):
                parcalar = []
                if eksik_sayi:
                    parcalar.append(f"{eksik_sayi} eksik")
                if olasi_sayi:
                    parcalar.append(f"{olasi_sayi} olası")
                etiket += f"   ({', '.join(parcalar)})" if parcalar else "   ✅"
            self.sidebar_liste.insert("", "end", iid=str(i), text=etiket)

        if secili_index is not None:
            iid = str(secili_index)
            if self.sidebar_liste.exists(iid):
                self.sidebar_liste.selection_set(iid)
                self.sidebar_liste.focus(iid)

    # ------------------------------------------------------------------
    # Yeni eğitim ekleme akışı
    # ------------------------------------------------------------------
    def yeni_egitim_ekle(self):
        egitim_adi = simpledialog.askstring("Yeni Eğitim", "Eğitimin adını girin (Örn: Python Eğitimi):",
                                             parent=self)
        if not egitim_adi:
            return

        messagebox.showinfo("Adım 1/2",
                             f"'{egitim_adi}' için Katılımcı Listesini (Excel) seçin.\n"
                             "İçinde 'Ad Soyad' başlıklı bir sütun olmalıdır.")
        excel_yolu = filedialog.askopenfilename(title="Katılımcı Listesi Seç",
                                                  filetypes=[("Excel Dosyaları", "*.xlsx")])
        if not excel_yolu:
            return

        messagebox.showinfo("Adım 2/2", f"'{egitim_adi}' belgelerinin toplandığı klasörü seçin.")
        klasor_yolu = filedialog.askdirectory(title="Belgelerin Olduğu Klasörü Seç")
        if not klasor_yolu:
            return

        yeni_kayit = {
            "ad": egitim_adi,
            "excel_yolu": excel_yolu,
            "klasor_yolu": klasor_yolu,
            "olusturma_tarihi": datetime.now().strftime("%d.%m.%Y %H:%M"),
            "son_inceleme": None,
            "katilimcilar": [],
            "teslim_edenler": [],
            "eksikler": [],
            "olasi_eslesmeler": [],
        }
        self.egitimler.append(yeni_kayit)
        veri_kaydet(self.egitimler)

        yeni_index = len(self.egitimler) - 1
        self._sidebar_doldur(secili_index=yeni_index)
        self._egitim_ac(yeni_index)
        # yeni eğitimi açar açmaz otomatik ilk taramayı yap
        self.belgeleri_incele()

    # ------------------------------------------------------------------
    # Sidebar'da bir eğitime tıklanınca
    # ------------------------------------------------------------------
    def _egitim_secildi(self, _event=None):
        secim = self.sidebar_liste.selection()
        if not secim:
            return
        self._egitim_ac(int(secim[0]))

    def _egitim_ac(self, index):
        self.secili_index = index
        self.aktif_filtre = "tumu"
        self.arama_metni.set("")
        self._detay_ekrani_ciz()

    # ------------------------------------------------------------------
    # Seçili eğitimin detay ekranını oluştur
    # ------------------------------------------------------------------
    def _detay_ekrani_ciz(self):
        for w in self.icerik.winfo_children():
            w.destroy()

        e = self.egitimler[self.secili_index]

        dis = tk.Frame(self.icerik, bg=RENK_ARKAPLAN)
        dis.pack(fill="both", expand=True, padx=26, pady=22)

        # ----- Başlık satırı -----
        ust = tk.Frame(dis, bg=RENK_ARKAPLAN)
        ust.pack(fill="x")

        sol_ust = tk.Frame(ust, bg=RENK_ARKAPLAN)
        sol_ust.pack(side="left", anchor="w")
        tk.Label(sol_ust, text=e["ad"], font=FONT_BASLIK, bg=RENK_ARKAPLAN,
                 fg=RENK_METIN).pack(anchor="w")
        son = e.get("son_inceleme") or "Henüz incelenmedi"
        tk.Label(sol_ust, text=f"Oluşturulma: {e['olusturma_tarihi']}   •   Son inceleme: {son}",
                 font=FONT_KUCUK, bg=RENK_ARKAPLAN, fg=RENK_METIN_SOFT).pack(anchor="w", pady=(2, 0))

        sag_ust = tk.Frame(ust, bg=RENK_ARKAPLAN)
        sag_ust.pack(side="right")

        self._buton(sag_ust, "🔄  Yeniden İncele", self.belgeleri_incele,
                    RENK_MAVI, RENK_MAVI_KOYU).pack(side="left", padx=4)
        self._buton(sag_ust, "📊  Excel'e Aktar", self.excele_aktar,
                    "#0f766e", "#115e59").pack(side="left", padx=4)
        self._buton(sag_ust, "🗑  Sil", self.egitimi_sil,
                    "#ef4444", "#b91c1c").pack(side="left", padx=4)

        # ----- İstatistik kartları -----
        kart_cerceve = tk.Frame(dis, bg=RENK_ARKAPLAN)
        kart_cerceve.pack(fill="x", pady=18)

        toplam = len(e.get("katilimcilar", []))
        teslim = len(e.get("teslim_edenler", []))
        eksik = len(e.get("eksikler", []))
        olasi = len(e.get("olasi_eslesmeler", []))

        self._istatistik_karti(kart_cerceve, "Toplam Katılımcı", toplam, RENK_MAVI).pack(
            side="left", fill="x", expand=True, padx=(0, 6))
        self._istatistik_karti(kart_cerceve, "Teslim Eden", teslim, RENK_YESIL).pack(
            side="left", fill="x", expand=True, padx=6)
        self._istatistik_karti(kart_cerceve, "Olası Eşleşme", olasi, RENK_TURUNCU).pack(
            side="left", fill="x", expand=True, padx=6)
        self._istatistik_karti(kart_cerceve, "Eksik", eksik, RENK_KIRMIZI).pack(
            side="left", fill="x", expand=True, padx=(6, 0))

        # ----- Arama + filtre çubuğu -----
        arac_cubugu = tk.Frame(dis, bg=RENK_ARKAPLAN)
        arac_cubugu.pack(fill="x", pady=(4, 10))

        arama_kutusu = tk.Frame(arac_cubugu, bg="white", highlightbackground="#cbd5e1",
                                 highlightthickness=1)
        arama_kutusu.pack(side="left", fill="x", expand=True)
        tk.Label(arama_kutusu, text="🔍", bg="white", font=FONT_NORMAL).pack(side="left", padx=(8, 2))
        tk.Entry(arama_kutusu, textvariable=self.arama_metni, font=FONT_NORMAL,
                 relief="flat", bg="white").pack(side="left", fill="x", expand=True,
                                                  padx=(0, 8), pady=6)

        filtre_cerceve = tk.Frame(arac_cubugu, bg=RENK_ARKAPLAN)
        filtre_cerceve.pack(side="left", padx=(12, 0))
        self._filtre_butonlari = {}
        for anahtar, etiket in [("tumu", "Tümü"), ("teslim", "Teslim Edenler"),
                                 ("olasi", "Olası Eşleşmeler"), ("eksik", "Eksikler")]:
            b = tk.Button(filtre_cerceve, text=etiket, font=FONT_KUCUK, relief="flat",
                          cursor="hand2", padx=10, pady=5,
                          command=lambda a=anahtar: self._filtre_uygula(a))
            b.pack(side="left", padx=3)
            self._filtre_butonlari[anahtar] = b
        self._filtre_gorunumu_guncelle()

        # ----- Katılımcı tablosu -----
        tablo_cerceve = tk.Frame(dis, bg="white", highlightbackground="#e2e8f0",
                                  highlightthickness=1)
        tablo_cerceve.pack(fill="both", expand=True)

        kolonlar = ("sira", "ad", "durum", "detay")
        self.tablo = ttk.Treeview(tablo_cerceve, columns=kolonlar, show="headings",
                                   style="Detay.Treeview")
        self.tablo.heading("sira", text="#")
        self.tablo.heading("ad", text="Ad Soyad")
        self.tablo.heading("durum", text="Durum")
        self.tablo.heading("detay", text="Eşleşen Dosya / Not")
        self.tablo.column("sira", width=45, anchor="center")
        self.tablo.column("ad", width=260, anchor="w")
        self.tablo.column("durum", width=150, anchor="center")
        self.tablo.column("detay", width=260, anchor="w")
        self.tablo.tag_configure("teslim", foreground=RENK_YESIL)
        self.tablo.tag_configure("eksik", foreground=RENK_KIRMIZI)
        self.tablo.tag_configure("olasi", foreground=RENK_TURUNCU)
        self.tablo.bind("<Double-1>", self._olasi_eslesme_karar)
        self.tablo.pack(side="left", fill="both", expand=True)

        dikey = ttk.Scrollbar(tablo_cerceve, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=dikey.set)
        dikey.pack(side="right", fill="y")

        self._listeyi_guncelle()

    # ------------------------------------------------------------------
    # Küçük yardımcı bileşenler
    # ------------------------------------------------------------------
    def _buton(self, ebeveyn, metin, komut, renk, hover_renk):
        b = tk.Button(ebeveyn, text=metin, command=komut, bg=renk, fg="white",
                      font=FONT_KUCUK, relief="flat", cursor="hand2", padx=10, pady=7,
                      activebackground=hover_renk, activeforeground="white")
        return b

    def _istatistik_karti(self, ebeveyn, baslik, deger, renk):
        kart = tk.Frame(ebeveyn, bg="white", highlightbackground="#e2e8f0",
                         highlightthickness=1)
        tk.Label(kart, text=str(deger), font=("Segoe UI", 22, "bold"), bg="white",
                 fg=renk).pack(anchor="w", padx=16, pady=(14, 0))
        tk.Label(kart, text=baslik, font=FONT_KUCUK, bg="white",
                 fg=RENK_METIN_SOFT).pack(anchor="w", padx=16, pady=(0, 14))
        return kart

    def _filtre_uygula(self, anahtar):
        self.aktif_filtre = anahtar
        self._filtre_gorunumu_guncelle()
        self._listeyi_guncelle()

    def _filtre_gorunumu_guncelle(self):
        for anahtar, b in self._filtre_butonlari.items():
            if anahtar == self.aktif_filtre:
                b.configure(bg=RENK_MAVI, fg="white")
            else:
                b.configure(bg="#e2e8f0", fg=RENK_METIN)

    # ------------------------------------------------------------------
    # Tabloyu arama + filtreye göre yeniden çiz
    # ------------------------------------------------------------------
    def _listeyi_guncelle(self):
        if self.secili_index is None or not hasattr(self, "tablo"):
            return
        e = self.egitimler[self.secili_index]
        arama = self.arama_metni.get().strip().lower()

        satirlar = []
        for isim in e.get("teslim_edenler", []):
            satirlar.append((isim, "✅ Teslim Etti", "teslim", ""))
        for olasi in e.get("olasi_eslesmeler", []):
            detay = f"{olasi['dosya']}  (%{olasi['oran']} benzer — çift tıkla)"
            satirlar.append((olasi["isim"], "⚠️ Olası Eşleşme", "olasi", detay))
        for isim in e.get("eksikler", []):
            satirlar.append((isim, "❌ Eksik", "eksik", ""))
        satirlar.sort(key=lambda s: str(s[0]))

        if self.aktif_filtre in ("teslim", "olasi", "eksik"):
            satirlar = [s for s in satirlar if s[2] == self.aktif_filtre]

        if arama:
            satirlar = [s for s in satirlar if arama in str(s[0]).lower()]

        self.tablo.delete(*self.tablo.get_children())
        for i, (isim, durum, etiket, detay) in enumerate(satirlar, start=1):
            self.tablo.insert("", "end", values=(i, isim, durum, detay), tags=(etiket,))

    # ------------------------------------------------------------------
    # "Olası Eşleşme" satırına çift tıklanınca onay/red penceresi
    # ------------------------------------------------------------------
    def _olasi_eslesme_karar(self, _event=None):
        secim = self.tablo.selection()
        if not secim:
            return
        satir = self.tablo.item(secim[0])
        if "olasi" not in satir["tags"]:
            return

        isim = satir["values"][1]
        e = self.egitimler[self.secili_index]
        kayit = next((o for o in e["olasi_eslesmeler"] if o["isim"] == isim), None)
        if not kayit:
            return

        cevap = messagebox.askyesnocancel(
            "Olası Eşleşme",
            f"Excel'deki isim:  {isim}\n"
            f"Bulunan dosya:    {kayit['dosya']}\n"
            f"Benzerlik:        %{kayit['oran']}\n\n"
            "Bu, aynı kişinin belgesi mi?\n\n"
            "Evet → Teslim Etti olarak işaretle\n"
            "Hayır → Eksik olarak işaretle\n"
            "İptal → Şimdilik karar verme"
        )
        if cevap is None:
            return

        e["olasi_eslesmeler"].remove(kayit)
        if cevap:
            e["teslim_edenler"].append(isim)
        else:
            e["eksikler"].append(isim)

        veri_kaydet(self.egitimler)
        self._sidebar_doldur(secili_index=self.secili_index)
        self._detay_ekrani_ciz()

    # ------------------------------------------------------------------
    # Belgeleri inceleme (asıl karşılaştırma mantığı)
    # ------------------------------------------------------------------
    def belgeleri_incele(self):
        if self.secili_index is None:
            return
        e = self.egitimler[self.secili_index]

        if not os.path.exists(e["excel_yolu"]):
            messagebox.showerror("Hata", "Katılımcı listesi (Excel) dosyası bulunamadı.\n"
                                          "Dosya taşınmış ya da silinmiş olabilir.")
            return
        if not os.path.isdir(e["klasor_yolu"]):
            messagebox.showerror("Hata", "Belge klasörü bulunamadı.\n"
                                          "Klasör taşınmış ya da silinmiş olabilir.")
            return

        try:
            df = pd.read_excel(e["excel_yolu"])
            df.columns = df.columns.str.strip()

            if "Ad Soyad" not in df.columns:
                messagebox.showerror("Hata", "Excel dosyasında 'Ad Soyad' başlıklı bir sütun "
                                              "bulunamadı! Lütfen sütun adını kontrol edin.")
                return

            katilimcilar = [str(k) for k in df["Ad Soyad"].dropna().tolist()]
            dosyalar = [d for d in os.listdir(e["klasor_yolu"])
                        if os.path.isfile(os.path.join(e["klasor_yolu"], d))]

            teslim_edenler, eksikler, olasi_eslesmeler = [], [], []
            for isim in katilimcilar:
                durum, dosya, oran = belge_eslestir(isim, dosyalar)
                if durum == "kesin":
                    teslim_edenler.append(isim)
                elif durum == "olasi":
                    olasi_eslesmeler.append({"isim": isim, "dosya": dosya,
                                              "oran": round(oran * 100)})
                else:
                    eksikler.append(isim)

            e["katilimcilar"] = katilimcilar
            e["teslim_edenler"] = teslim_edenler
            e["eksikler"] = eksikler
            e["olasi_eslesmeler"] = olasi_eslesmeler
            e["son_inceleme"] = datetime.now().strftime("%d.%m.%Y %H:%M")
            veri_kaydet(self.egitimler)

            self._sidebar_doldur(secili_index=self.secili_index)
            self._detay_ekrani_ciz()

        except Exception as ex:
            messagebox.showerror("Hata", f"İnceleme sırasında bir sorun oluştu:\n{ex}")

    # ------------------------------------------------------------------
    # Sonucu biçimlendirilmiş bir Excel raporuna aktar
    # ------------------------------------------------------------------
    def excele_aktar(self):
        if self.secili_index is None:
            return
        e = self.egitimler[self.secili_index]
        if not e.get("son_inceleme"):
            messagebox.showwarning("Uyarı", "Önce 'Yeniden İncele' ile bir tarama yapmalısınız.")
            return

        kayit_yolu = filedialog.asksaveasfilename(
            title="Raporu Kaydet", defaultextension=".xlsx",
            initialfile=f"{e['ad']} - Belge Durumu.xlsx",
            filetypes=[("Excel Dosyaları", "*.xlsx")])
        if not kayit_yolu:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Belge Durumu"

            baslik_dolgu = PatternFill(start_color="1E2A3A", end_color="1E2A3A", fill_type="solid")
            baslik_font = Font(color="FFFFFF", bold=True, size=11)
            kenarlik = Border(*(Side(style="thin", color="D1D5DB"),) * 4)

            basliklar = ["Sıra No", "Ad Soyad", "Durum", "Eşleşen Dosya / Not"]
            ws.append(basliklar)
            for hucre in ws[1]:
                hucre.fill = baslik_dolgu
                hucre.font = baslik_font
                hucre.alignment = Alignment(horizontal="center", vertical="center")
                hucre.border = kenarlik

            satirlar = ([(isim, "Teslim Etti", "") for isim in e["teslim_edenler"]] +
                        [(o["isim"], "Olası Eşleşme (kontrol et)",
                          f"{o['dosya']} (%{o['oran']} benzer)")
                         for o in e.get("olasi_eslesmeler", [])] +
                        [(isim, "Eksik", "") for isim in e["eksikler"]])
            satirlar.sort(key=lambda s: s[0])

            yesil_dolgu = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
            turuncu_dolgu = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
            kirmizi_dolgu = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            renk_haritasi = {"Teslim Etti": yesil_dolgu,
                              "Olası Eşleşme (kontrol et)": turuncu_dolgu,
                              "Eksik": kirmizi_dolgu}

            for i, (isim, durum, detay) in enumerate(satirlar, start=1):
                ws.append([i, isim, durum, detay])
                satir_no = ws.max_row
                renk = renk_haritasi[durum]
                for hucre in ws[satir_no]:
                    hucre.fill = renk
                    hucre.border = kenarlik
                    hucre.alignment = Alignment(horizontal="left" if hucre.column in (2, 4) else "center")

            ws.column_dimensions["A"].width = 10
            ws.column_dimensions["B"].width = 30
            ws.column_dimensions["C"].width = 24
            ws.column_dimensions["D"].width = 34
            ws.freeze_panes = "A2"

            # Özet sayfası
            ozet = wb.create_sheet("Özet")
            ozet.append(["Eğitim", e["ad"]])
            ozet.append(["Son İnceleme", e["son_inceleme"]])
            ozet.append(["Toplam Katılımcı", len(e["katilimcilar"])])
            ozet.append(["Teslim Eden", len(e["teslim_edenler"])])
            ozet.append(["Olası Eşleşme", len(e.get("olasi_eslesmeler", []))])
            ozet.append(["Eksik", len(e["eksikler"])])
            ozet.column_dimensions["A"].width = 20
            ozet.column_dimensions["B"].width = 30
            for hucre in ozet["A"]:
                hucre.font = Font(bold=True)

            wb.save(kayit_yolu)
            messagebox.showinfo("Başarılı", f"Rapor kaydedildi:\n{kayit_yolu}")

        except Exception as ex:
            messagebox.showerror("Hata", f"Excel'e aktarılırken bir sorun oluştu:\n{ex}")

    # ------------------------------------------------------------------
    # Eğitimi listeden sil
    # ------------------------------------------------------------------
    def egitimi_sil(self):
        if self.secili_index is None:
            return
        e = self.egitimler[self.secili_index]
        onay = messagebox.askyesno("Emin misiniz?",
                                    f"'{e['ad']}' eğitimini silmek istediğinize emin misiniz?\n"
                                    "(Belgeleriniz silinmez, sadece takip kaydı silinir.)")
        if not onay:
            return
        del self.egitimler[self.secili_index]
        veri_kaydet(self.egitimler)
        self.secili_index = None
        self._sidebar_doldur()
        self._bos_ekran_goster()


if __name__ == "__main__":
    uygulama = EgitimTakipUygulamasi()
    uygulama.mainloop()
