import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json
import os
import re

AYAR_DOSYASI = "yolluk_h_cetveli_ayarlari.json"

VARSAYILAN_H_CETVELI = {
    "ek_gosterge_8000_ustu": 890.00,
    "ek_gosterge_6400_8000": 880.00,
    "ek_gosterge_3600_6400": 870.00,
    "derece_1_4": 860.00,
    "derece_5_15": 850.00,
    "damga_vergisi_orani": 0.00759,
    "butce_yili": "2026",
    "daire": "Osmaniye Eğitim ve Araştırma Hastanesi",
}

VARSAYILAN_RAIC = {
    "ADANA": (86, 350.00),
    "ADIYAMAN": (265, 1000.00),
    "AFYON": (659, 1300.00),
    "AĞRI": (892, 2100.00),
    "AMASYA": (726, 2100.00),
    "ANKARA": (574, 1100.00),
    "ANTALYA": (639, 1200.00),
    "ARTVİN": (1124, 2100.00),
    "AYDIN": (977, 1400.00),
    "BALIKESİR": (978, 1500.00),
    "BİLECİK": (849, 1300.00),
    "BİNGÖL": (569, 1450.00),
    "BİTLİS": (649, 1700.00),
    "BOLU": (763, 1700.00),
    "BURDUR": (756, 1300.00),
    "BURSA": (923, 1600.00),
    "ÇANAKKALE": (1187, 2000.00),
    "ÇANKIRI": (680, 1400.00),
    "ÇORUM": (657, 1750.00),
    "DENİZLİ": (852, 1700.00),
    "DİYARBAKIR": (440, 1000.00),
    "EDİRNE": (1252, 2100.00),
    "ELAZIĞ": (425, 1350.00),
    "ERZİNCAN": (662, 1500.00),
    "ERZURUM": (745, 2000.00),
    "ESKİŞEHİR": (774, 1600.00),
    "GAZİANTEP": (121, 550.00),
    "GİRESUN": (981, 2100.00),
    "GÜMÜŞHANE": (959, 1700.00),
    "HAKKARİ": (987, 2300.00),
    "HATAY": (110, 500.00),
    "ISPARTA": (708, 1400.00),
    "MERSİN": (155, 500.00),
    "İSTANBUL": (1025, 1700.00),
    "İZMİR": (986, 1700.00),
    "KARS": (951, 2000.00),
    "KASTAMONU": (791, 1750.00),
    "KAYSERİ": (457, 1200.00),
    "KIRKLARELİ": (1255, 1600.00),
    "KIRŞEHİR": (461, 1100.00),
    "KOCAELİ": (914, 1700.00),
    "KONYA": (442, 1100.00),
    "KÜTAHYA": (759, 1700.00),
    "MALATYA": (324, 1000.00),
    "MANİSA": (966, 1700.00),
    "K.MARAŞ": (101, 500.00),
    "MARDİN": (444, 1500.00),
    "MUĞLA": (975, 1800.00),
    "MUŞ": (680, 1150.00),
    "NEVŞEHİR": (368, 1000.00),
    "NİĞDE": (291, 850.00),
    "ORDU": (978, 2050.00),
    "RİZE": (1134, 2100.00),
    "SAKARYA": (877, 1700.00),
    "SAMSUN": (831, 1850.00),
    "SİİRT": (632, 1300.00),
    "SİNOP": (964, 2250.00),
    "SİVAS": (587, 1400.00),
    "TEKİRDAĞ": (1156, 2700.00),
    "TOKAT": (694, 1900.00),
    "TRABZON": (1058, 2100.00),
    "TUNCELİ": (558, 1500.00),
    "ŞANLIURFA": (259, 900.00),
    "UŞAK": (773, 1650.00),
    "VAN": (819, 2100.00),
    "YOZGAT": (572, 1600.00),
    "ZONGULDAK": (849, 1700.00),
    "AKSARAY": (351, 1200.00),
    "BAYBURT": (795, 1700.00),
    "KARAMAN": (377, 1100.00),
    "KIRIKKALE": (572, 1400.00),
    "BATMAN": (573, 1100.00),
    "ŞIRNAK": (620, 1800.00),
    "BARTIN": (836, 1800.00),
    "ARDAHAN": (1044, 2000.00),
    "IĞDIR": (1030, 2000.00),
    "YALOVA": (979, 1800.00),
    "KARABUK": (857, 1700.00),
    "KİLİS": (190, 550.00),
    "DÜZCE": (809, 1700.00),
}


def tr_upper(metin: str) -> str:
    return (metin or "").replace("i", "İ").replace("ı", "I").upper().strip()


def il_anahtar_normalize(metin: str) -> str:
    s = tr_upper(metin)
    s = re.sub(r"\s+", " ", s)
    if s in ("KAHRAMANMARAŞ", "KAHRAMANMARAS", "K. MARAS", "K.MARAS", "K.MARAŞ", "K. MARAŞ", "MARAŞ", "MARAS"):
        return "K.MARAŞ"
    if s in ("AFYONKARAHİSAR", "AFYONKARAHISAR", "AFYON"):
        return "AFYON"
    if s in ("KARABÜK", "KARABUK"):
        return "KARABUK"
    if s in ("ISTANBUL", "İSTANBUL"):
        return "İSTANBUL"
    if s in ("IZMIR", "İZMİR"):
        return "İZMİR"
    if s in ("OSMANIYE", "OSMANİYE"):
        return "OSMANİYE"
    if s in ("SANLIURFA", "ŞANLIURFA", "URFA"):
        return "ŞANLIURFA"
    if s in ("ICEL", "İÇEL", "MERSIN", "MERSİN"):
        return "MERSİN"
    if s in ("ANTAKYA", "HATAY"):
        return "HATAY"
    return s


def ayarlari_yukle():
    h_cetveli = dict(VARSAYILAN_H_CETVELI)
    raic = {k: list(v) for k, v in VARSAYILAN_RAIC.items()}
    if os.path.exists(AYAR_DOSYASI):
        try:
            with open(AYAR_DOSYASI, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data.get("h_cetveli"), dict):
                h_cetveli.update(data["h_cetveli"])
            if isinstance(data.get("raic"), dict) and data["raic"]:
                raic = {
                    il_anahtar_normalize(str(k)): [float(v[0]), float(v[1])]
                    for k, v in data["raic"].items()
                    if isinstance(v, (list, tuple)) and len(v) >= 2
                }
        except Exception:
            pass
    return h_cetveli, raic


def ayarlari_kaydet(h_cetveli: dict, raic: dict):
    with open(AYAR_DOSYASI, "w", encoding="utf-8") as f:
        json.dump({"h_cetveli": h_cetveli, "raic": raic}, f, ensure_ascii=False, indent=2)


def satir_kalemleri_hesapla(gundelik: float, tasit_ucreti: float, katsayi: int, mesafe_km: float, km_birim_tutar: float) -> dict:
    tutari_1 = round(gundelik, 2)
    tasit_2 = round(tasit_ucreti, 2)
    sabit_3 = round(gundelik * katsayi, 2)
    degisken_4 = round(mesafe_km * km_birim_tutar, 2) if mesafe_km > 0 else 0.0
    toplam = round(tutari_1 + tasit_2 + sabit_3 + degisken_4, 2)
    return {
        "kisi_sayisi": 1,
        "yevmiye": round(gundelik, 2),
        "tutari_1": tutari_1,
        "tasit_2": tasit_2,
        "sabit_3": sabit_3,
        "km_birim_tutar": round(km_birim_tutar, 4),
        "mesafe_km": mesafe_km,
        "degisken_4": degisken_4,
        "toplam": toplam,
    }


class SadeSurekliGorevApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Yurtiçi Sürekli Görev Yolluğu Bildirimi")
        self.root.geometry("1300x840")
        self.root.minsize(1120, 740)
        self.root.option_add("*TCombobox*Listbox.height", 14)
        self.h_cetveli, self.raic = ayarlari_yukle()
        self.cocuk_entries = []
        self.son_hesaplama = None
        self._arayuz_olustur()
        self._gundelik_grubundan_doldur()
        self._raic_secim_uygula()
        self._atama_turu_degisti()

    def _il_acilir_liste_ac(self, combo: ttk.Combobox):
        combo.focus_set()
        self.root.after(10, lambda: combo.event_generate("<Down>"))

    def _arayuz_olustur(self):
        ana = ttk.Frame(self.root, padding=10)
        ana.pack(fill=tk.BOTH, expand=True)

        # 1. H Cetveli ve Manuel Kaydet Paneli
        h_frame = ttk.LabelFrame(ana, text="H Cetveli ve Raiç Bedel Ayarları (Manuel Kaydet)", padding=8)
        h_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(h_frame, text="H Cetveli Grubu:").grid(row=0, column=0, sticky=tk.W, padx=(0, 4))
        self.h_grup_var = tk.StringVar(value="5-15. Derece")
        self.h_grup_combo = ttk.Combobox(
            h_frame,
            textvariable=self.h_grup_var,
            values=[
                "Ek Gösterge 8000 ve Üstü",
                "Ek Gösterge 6400 (dahil) - 8000 (hariç)",
                "Ek Gösterge 3600 (dahil) - 6400 (hariç)",
                "1-4. Derece",
                "5-15. Derece",
            ],
            width=35,
            state="readonly",
        )
        self.h_grup_combo.grid(row=0, column=1, padx=(0, 10))
        self.h_grup_combo.bind("<<ComboboxSelected>>", lambda _e: self._gundelik_grubundan_doldur())

        ttk.Label(h_frame, text="Gündeliği (TL):").grid(row=0, column=2, sticky=tk.W, padx=(0, 4))
        self.gundelik_ent = ttk.Entry(h_frame, width=10)
        self.gundelik_ent.insert(0, f"{self.h_cetveli['derece_5_15']:.2f}")
        self.gundelik_ent.grid(row=0, column=3, padx=(0, 10))

        ttk.Label(h_frame, text="Damga Vergisi:").grid(row=0, column=4, sticky=tk.W, padx=(0, 4))
        self.dv_ent = ttk.Entry(h_frame, width=9)
        self.dv_ent.insert(0, f"{self.h_cetveli['damga_vergisi_orani']}")
        self.dv_ent.grid(row=0, column=5, padx=(0, 10))

        ttk.Button(h_frame, text="Manuel Kaydet", command=self._h_cetveli_kaydet).grid(row=0, column=6, padx=4)
        ttk.Button(h_frame, text="Raiç Listesi Düzenle", command=self._raic_penceresi_ac).grid(row=0, column=7, padx=4)

        # 2. Kisi, Atama Turu, Aile Fertleri ve Guzergah
        giris_frame = ttk.LabelFrame(ana, text="Kişi, Atama Türü, Aile Fertleri ve Güzergâh", padding=10)
        giris_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(giris_frame, text="Adı Soyadı:").grid(row=0, column=0, sticky=tk.W, pady=3)
        self.ad_soyad_ent = ttk.Entry(giris_frame, width=22)
        self.ad_soyad_ent.grid(row=0, column=1, sticky=tk.W, padx=(4, 10), pady=3)

        ttk.Label(giris_frame, text="Kademe / Derecesi:").grid(row=0, column=2, sticky=tk.W, pady=3)
        self.derece_ent = ttk.Entry(giris_frame, width=10)
        self.derece_ent.insert(0, "1/2")
        self.derece_ent.grid(row=0, column=3, sticky=tk.W, padx=(4, 10), pady=3)

        ttk.Label(giris_frame, text="Ünvanı:").grid(row=0, column=4, sticky=tk.W, pady=3)
        self.unvan_ent = ttk.Entry(giris_frame, width=18)
        self.unvan_ent.insert(0, "Sağlık Memuru")
        self.unvan_ent.grid(row=0, column=5, sticky=tk.W, padx=(4, 10), pady=3)

        ttk.Label(giris_frame, text="Ek Göstergesi:").grid(row=0, column=6, sticky=tk.W, pady=3)
        self.ek_gosterge_ent = ttk.Entry(giris_frame, width=10)
        self.ek_gosterge_ent.insert(0, "3600")
        self.ek_gosterge_ent.grid(row=0, column=7, sticky=tk.W, padx=(4, 10), pady=3)

        ttk.Label(giris_frame, text="Daire:").grid(row=0, column=8, sticky=tk.W, pady=3)
        self.daire_ent = ttk.Entry(giris_frame, width=26)
        self.daire_ent.insert(0, self.h_cetveli.get("daire", "Osmaniye Eğitim ve Araştırma Hastanesi"))
        self.daire_ent.grid(row=0, column=9, sticky=tk.W, padx=(4, 0), pady=3)

        # Atama Turu ve Es Bilgileri Satiri
        ttk.Label(giris_frame, text="Atama Türü:").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.atama_turu_var = tk.StringVar(value="Normal Sürekli Görev")
        self.atama_turu_combo = ttk.Combobox(
            giris_frame,
            textvariable=self.atama_turu_var,
            values=[
                "Normal Sürekli Görev",
                "Eş Durumu Tayin Gelen",
            ],
            width=24,
            state="readonly",
        )
        self.atama_turu_combo.grid(row=1, column=1, sticky=tk.W, padx=(4, 10), pady=4)
        self.atama_turu_combo.bind("<<ComboboxSelected>>", lambda _e: self._atama_turu_degisti())

        self.es_ad_lbl = ttk.Label(giris_frame, text="Eşinin Adı Soyadı:")
        self.es_ad_lbl.grid(row=1, column=2, sticky=tk.W, pady=4)
        self.es_ad_ent = ttk.Entry(giris_frame, width=20)
        self.es_ad_ent.grid(row=1, column=3, sticky=tk.W, padx=(4, 10), pady=4)

        self.es_tasit_lbl = ttk.Label(giris_frame, text="Eş Taşıt (TL):")
        self.es_tasit_lbl.grid(row=1, column=4, sticky=tk.W, pady=4)
        self.es_tasit_ent = ttk.Entry(giris_frame, width=10)
        self.es_tasit_ent.insert(0, "350.00")
        self.es_tasit_ent.grid(row=1, column=5, sticky=tk.W, padx=(4, 10), pady=4)

        self.es_bilgi_lbl = ttk.Label(
            giris_frame,
            text="",
            foreground="#1D4ED8",
            font=("Segoe UI", 9, "italic"),
        )
        self.es_bilgi_lbl.grid(row=1, column=6, columnspan=4, sticky=tk.W, pady=4)

        # Cocuklar satiri
        ttk.Label(giris_frame, text="Çocuklar:").grid(row=2, column=0, sticky=tk.W, pady=4)
        ttk.Button(giris_frame, text="+ Çocuk Adı Soyadı Ekle", command=self._cocuk_satiri_ekle).grid(row=2, column=1, sticky=tk.W, padx=(4, 6), pady=4)
        ttk.Button(giris_frame, text="Son Çocuğu Sil", command=self._cocuk_satiri_sil).grid(row=2, column=2, columnspan=2, sticky=tk.W, pady=4)

        self.cocuk_panel = ttk.Frame(giris_frame)
        self.cocuk_panel.grid(row=3, column=0, columnspan=10, sticky=tk.EW, pady=(2, 4))

        il_secenekleri = sorted(self.raic.keys())
        if "OSMANİYE" not in il_secenekleri:
            il_secenekleri.insert(0, "OSMANİYE")

        ttk.Label(giris_frame, text="İller (Geldiği İl):").grid(row=4, column=0, sticky=tk.W, pady=4)
        self.nereden_var = tk.StringVar(value="ADANA")
        self.nereden_combo = ttk.Combobox(
            giris_frame,
            textvariable=self.nereden_var,
            values=il_secenekleri,
            width=18,
            state="readonly",
        )
        self.nereden_combo.grid(row=4, column=1, sticky=tk.W, padx=(4, 10), pady=4)
        self.nereden_combo.bind("<Button-1>", lambda _e: self._il_acilir_liste_ac(self.nereden_combo))
        self.nereden_combo.bind("<<ComboboxSelected>>", lambda _e: self._raic_secim_uygula())

        ttk.Label(giris_frame, text="Gidilen İl:").grid(row=4, column=2, sticky=tk.W, pady=4)
        self.nereye_var = tk.StringVar(value="OSMANİYE")
        self.nereye_combo = ttk.Combobox(
            giris_frame,
            textvariable=self.nereye_var,
            values=il_secenekleri,
            width=18,
            state="readonly",
        )
        self.nereye_combo.grid(row=4, column=3, sticky=tk.W, padx=(4, 10), pady=4)
        self.nereye_combo.bind("<Button-1>", lambda _e: self._il_acilir_liste_ac(self.nereye_combo))
        self.nereye_combo.bind("<<ComboboxSelected>>", lambda _e: self._raic_secim_uygula())

        ttk.Label(giris_frame, text="Kilometre (Km):").grid(row=4, column=4, sticky=tk.W, pady=4)
        self.mesafe_ent = ttk.Entry(giris_frame, width=10)
        self.mesafe_ent.insert(0, "86")
        self.mesafe_ent.grid(row=4, column=5, sticky=tk.W, padx=(4, 10), pady=4)

        ttk.Label(giris_frame, text="Bilet Ücreti (TL):").grid(row=4, column=6, sticky=tk.W, pady=4)
        self.tasit_ent = ttk.Entry(giris_frame, width=10)
        self.tasit_ent.insert(0, "350.00")
        self.tasit_ent.grid(row=4, column=7, sticky=tk.W, padx=(4, 10), pady=4)

        ttk.Button(giris_frame, text="HESAPLA", command=self._hesapla_ve_goster).grid(row=4, column=8, padx=(4, 6), pady=4)
        ttk.Button(giris_frame, text="EXCEL'E AKTAR (.xlsx)", command=self._excel_aktar).grid(row=4, column=9, sticky=tk.W, pady=4)

        # 3. Hesaplama Sonucu
        sonuc_frame = ttk.LabelFrame(ana, text="Hesaplama Sonucu", padding=6)
        sonuc_frame.pack(fill=tk.BOTH, expand=True)

        kolonlar = (
            "guzergah", "ad_soyad", "akrabalik", "kisi", "yevmiye",
            "tutari_1", "tasit_2", "sabit_3", "oran_5", "mesafe", "degisken_4", "toplam",
        )
        basliklar = {
            "guzergah": "Nereden Nereye Gidildiği",
            "ad_soyad": "Adı Soyadı",
            "akrabalik": "Akrabalık Derecesi",
            "kisi": "Kişi Sayısı",
            "yevmiye": "Yevmiye",
            "tutari_1": "Tutarı (1)",
            "tasit_2": "Taşıt Ücreti(2)",
            "sabit_3": "Sabit Unsur(3)",
            "oran_5": "Oranı %5 / %2,5",
            "mesafe": "Mesafe Km/Mil",
            "degisken_4": "Değişken Unsur(4)",
            "toplam": "Toplam (1+2+3+4)",
        }
        genislikler = {
            "guzergah": 165, "ad_soyad": 175, "akrabalik": 130, "kisi": 75,
            "yevmiye": 85, "tutari_1": 85, "tasit_2": 95, "sabit_3": 105,
            "oran_5": 100, "mesafe": 90, "degisken_4": 110, "toplam": 115,
        }

        self.tree = ttk.Treeview(sonuc_frame, columns=kolonlar, show="headings", height=9)
        for c in kolonlar:
            self.tree.heading(c, text=basliklar[c])
            hiza = tk.W if c in ("guzergah", "ad_soyad", "akrabalik") else (tk.CENTER if c == "kisi" else tk.E)
            self.tree.column(c, width=genislikler[c], anchor=hiza, stretch=False)

        vsb = ttk.Scrollbar(sonuc_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(sonuc_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        sonuc_frame.rowconfigure(0, weight=1)
        sonuc_frame.columnconfigure(0, weight=1)

        alt_ozet = ttk.Frame(sonuc_frame, padding=(4, 8, 4, 2))
        alt_ozet.grid(row=2, column=0, columnspan=2, sticky=tk.EW)

        self.lbl_genel = ttk.Label(alt_ozet, text="Genel Toplam: 0,00 TL", font=("Segoe UI", 10, "bold"))
        self.lbl_genel.pack(side=tk.LEFT, padx=(0, 24))

        self.lbl_dv = ttk.Label(alt_ozet, text="Damga Vergisi: 0,00 TL", font=("Segoe UI", 10, "bold"))
        self.lbl_dv.pack(side=tk.LEFT, padx=(0, 24))

        self.lbl_net = ttk.Label(alt_ozet, text="Net Ödenen: 0,00 TL", font=("Segoe UI", 11, "bold"), foreground="#15803D")
        self.lbl_net.pack(side=tk.LEFT)

    def _atama_turu_degisti(self):
        es_durumu = self.atama_turu_var.get() == "Eş Durumu Tayin Gelen"
        if es_durumu:
            self.es_ad_ent.delete(0, tk.END)
            self.es_ad_lbl.grid_remove()
            self.es_ad_ent.grid_remove()
            self.es_tasit_lbl.grid_remove()
            self.es_tasit_ent.grid_remove()
            self.tree.heading("oran_5", text="Oranı %2,5")
            self.es_bilgi_lbl.grid(row=1, column=2, columnspan=8, sticky=tk.W, pady=4)
            self.es_bilgi_lbl.config(
                text="Eş Durumu Tayin Modu: Eş seçeneği kapalıdır; değişken unsur gündeliğin %2,5'i üzerinden hesaplanır."
            )
        else:
            self.es_ad_lbl.grid()
            self.es_ad_ent.grid()
            self.es_tasit_lbl.grid()
            self.es_tasit_ent.grid()
            self.tree.heading("oran_5", text="Oranı %5")
            self.es_bilgi_lbl.grid(row=1, column=6, columnspan=4, sticky=tk.W, pady=4)
            self.es_bilgi_lbl.config(
                text="Normal Mod: Değişken unsur %5; eş (10x) ve en fazla 4 çocuk (10x) hesaplanır."
            )
        if self.son_hesaplama is not None:
            self._hesapla_ve_goster()

    def _sayi(self, widget, default=0.0) -> float:
        try:
            s = widget.get().replace(",", ".").replace("TL", "").strip()
            return float(s) if s else default
        except ValueError:
            return default

    def _gundelik_grubundan_doldur(self):
        g = self.h_grup_var.get()
        if "8000 ve Üstü" in g:
            tutar = self.h_cetveli.get("ek_gosterge_8000_ustu", 890.0)
        elif "6400" in g and "8000" in g:
            tutar = self.h_cetveli.get("ek_gosterge_6400_8000", 880.0)
        elif "3600" in g and "6400" in g:
            tutar = self.h_cetveli.get("ek_gosterge_3600_6400", 870.0)
        elif "1-4." in g:
            tutar = self.h_cetveli.get("derece_1_4", 860.0)
        else:
            tutar = self.h_cetveli.get("derece_5_15", 850.0)
        self.gundelik_ent.delete(0, tk.END)
        self.gundelik_ent.insert(0, f"{tutar:.2f}")

    def _h_cetveli_kaydet(self):
        tutar = self._sayi(self.gundelik_ent, -1)
        dv = self._sayi(self.dv_ent, -1)
        if tutar <= 0 or dv < 0:
            messagebox.showerror("Hata", "Geçerli bir gündelik tutarı ve damga vergisi oranı girin.")
            return
        g = self.h_grup_var.get()
        if "8000 ve Üstü" in g:
            self.h_cetveli["ek_gosterge_8000_ustu"] = round(tutar, 2)
        elif "6400" in g and "8000" in g:
            self.h_cetveli["ek_gosterge_6400_8000"] = round(tutar, 2)
        elif "3600" in g and "6400" in g:
            self.h_cetveli["ek_gosterge_3600_6400"] = round(tutar, 2)
        elif "1-4." in g:
            self.h_cetveli["derece_1_4"] = round(tutar, 2)
        else:
            self.h_cetveli["derece_5_15"] = round(tutar, 2)
        self.h_cetveli["damga_vergisi_orani"] = dv
        self.h_cetveli["daire"] = self.daire_ent.get().strip()
        ayarlari_kaydet(self.h_cetveli, self.raic)
        messagebox.showinfo("Kaydedildi", "H cetveli ve ayarlar manuel olarak kaydedildi.")
        if self.son_hesaplama is not None:
            self._hesapla_ve_goster()

    def _raic_secim_uygula(self):
        nereden_key = il_anahtar_normalize(self.nereden_var.get())
        nereye_key = il_anahtar_normalize(self.nereye_var.get())

        hedef_key = None
        if nereden_key in self.raic and nereden_key != "OSMANİYE":
            hedef_key = nereden_key
        elif nereye_key in self.raic and nereye_key != "OSMANİYE":
            hedef_key = nereye_key
        elif nereden_key in self.raic:
            hedef_key = nereden_key
        elif nereye_key in self.raic:
            hedef_key = nereye_key

        if hedef_key is not None:
            km, ucret = self.raic[hedef_key]
            self.mesafe_ent.delete(0, tk.END)
            self.mesafe_ent.insert(0, f"{km:g}")
            fiyat_metin = f"{ucret:.2f}"
            self.tasit_ent.delete(0, tk.END)
            self.tasit_ent.insert(0, fiyat_metin)
            self.es_tasit_ent.delete(0, tk.END)
            self.es_tasit_ent.insert(0, fiyat_metin)
            for _, _, c_tasit_e in self.cocuk_entries:
                c_tasit_e.delete(0, tk.END)
                c_tasit_e.insert(0, fiyat_metin)

    def _cocuk_satiri_ekle(self):
        sira = len(self.cocuk_entries) + 1
        frame = ttk.Frame(self.cocuk_panel)
        frame.pack(side=tk.LEFT, padx=(0, 10), pady=2)
        ttk.Label(frame, text=f"Çocuk {sira} Ad Soyad:").pack(side=tk.LEFT, padx=(0, 3))
        ad_e = ttk.Entry(frame, width=18)
        ad_e.pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(frame, text="Bilet:").pack(side=tk.LEFT, padx=(0, 2))
        tasit_e = ttk.Entry(frame, width=7)
        tasit_e.insert(0, self.tasit_ent.get().strip() or "350.00")
        tasit_e.pack(side=tk.LEFT)
        self.cocuk_entries.append((frame, ad_e, tasit_e))

    def _cocuk_satiri_sil(self):
        if not self.cocuk_entries:
            return
        frame, _, _ = self.cocuk_entries.pop()
        frame.destroy()

    def _raic_penceresi_ac(self):
        win = tk.Toplevel(self.root)
        win.title("Güncel Raiç Bedel Listesi")
        win.geometry("600x460")

        ust = ttk.Frame(win, padding=8)
        ust.pack(fill=tk.X)
        ttk.Label(ust, text="Seçili İli Düzenle:").pack(side=tk.LEFT, padx=(0, 6))
        il_lbl = ttk.Label(ust, text="-", font=("Segoe UI", 9, "bold"), width=14)
        il_lbl.pack(side=tk.LEFT)
        ttk.Label(ust, text="KM:").pack(side=tk.LEFT, padx=(6, 2))
        km_e = ttk.Entry(ust, width=8)
        km_e.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Label(ust, text="Bilet (TL):").pack(side=tk.LEFT, padx=(4, 2))
        ucret_e = ttk.Entry(ust, width=10)
        ucret_e.pack(side=tk.LEFT, padx=(0, 6))

        tree = ttk.Treeview(win, columns=("il", "km", "ucret"), show="headings")
        tree.heading("il", text="İl")
        tree.heading("km", text="Mesafe (KM)")
        tree.heading("ucret", text="Bilet Ücreti (TL)")
        tree.column("il", width=220)
        tree.column("km", width=140, anchor=tk.E)
        tree.column("ucret", width=160, anchor=tk.E)
        tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        def yenile():
            for i in tree.get_children():
                tree.delete(i)
            for il, (km, ucret) in sorted(self.raic.items()):
                tree.insert("", tk.END, iid=il, values=(il, f"{km:g}", f"{ucret:.2f}"))
            liste = sorted(self.raic.keys())
            if "OSMANİYE" not in liste:
                liste.insert(0, "OSMANİYE")
            self.nereden_combo["values"] = liste
            self.nereye_combo["values"] = liste

        def satir_sec(_e):
            sec = tree.selection()
            if not sec:
                return
            il = sec[0]
            km, ucret = self.raic[il]
            il_lbl.config(text=il)
            km_e.delete(0, tk.END)
            km_e.insert(0, f"{km:g}")
            ucret_e.delete(0, tk.END)
            ucret_e.insert(0, f"{ucret:.2f}")

        def tek_il_kaydet():
            il = il_lbl.cget("text")
            if il not in self.raic:
                return
            try:
                yeni_km = float(km_e.get().replace(",", ".").strip())
                yeni_ucret = float(ucret_e.get().replace(",", ".").strip())
            except ValueError:
                return
            self.raic[il] = [round(yeni_km, 2), round(yeni_ucret, 2)]
            ayarlari_kaydet(self.h_cetveli, self.raic)
            yenile()
            self._raic_secim_uygula()
            messagebox.showinfo("Kaydedildi", f"{il} raiç bilgisi kaydedildi.")

        tree.bind("<<TreeviewSelect>>", satir_sec)
        ttk.Button(ust, text="Satırı Kaydet", command=tek_il_kaydet).pack(side=tk.LEFT, padx=3)
        yenile()

    def _hesapla_ve_goster(self):
        ad_soyad = self.ad_soyad_ent.get().strip()
        if not ad_soyad:
            messagebox.showwarning("Eksik Bilgi", "Lütfen kişinin Adı Soyadı bilgisini girin.")
            return

        self._raic_secim_uygula()
        gundelik = self._sayi(self.gundelik_ent, 850.0)
        dv_orani = self._sayi(self.dv_ent, 0.00759)
        mesafe_km = max(0.0, self._sayi(self.mesafe_ent, 0.0))
        tasit_ucreti = max(0.0, self._sayi(self.tasit_ent, 0.0))

        es_durumu = self.atama_turu_var.get() == "Eş Durumu Tayin Gelen"
        km_oran = 0.025 if es_durumu else 0.05
        km_oran_etiket = "%2,5" if es_durumu else "%5"
        km_birim_tutar = round(gundelik * km_oran, 4)

        nereden = self.nereden_var.get().strip().upper()
        nereye = self.nereye_var.get().strip().upper()
        guzergah = f"{nereden} / {nereye}" if nereden and nereye else (nereden or nereye)

        satirlar = []
        kendisi_satir = satir_kalemleri_hesapla(gundelik, tasit_ucreti, 20, mesafe_km, km_birim_tutar)
        kendisi_satir.update({
            "guzergah": guzergah,
            "ad_soyad": ad_soyad,
            "akrabalik": "Kendisi",
        })
        satirlar.append(kendisi_satir)

        # Normal surekli gorevde es varsa eklenir; es durumu tayinde es secenegi yoktur
        if not es_durumu:
            es_ad = self.es_ad_ent.get().strip()
            if es_ad:
                es_tasit = max(0.0, self._sayi(self.es_tasit_ent, tasit_ucreti))
                es_satir = satir_kalemleri_hesapla(gundelik, es_tasit, 10, 0.0, km_birim_tutar)
                es_satir.update({
                    "guzergah": "",
                    "ad_soyad": es_ad,
                    "akrabalik": "Eşi",
                })
                satirlar.append(es_satir)

        for idx, (_, c_ad_e, c_tasit_e) in enumerate(self.cocuk_entries):
            c_ad = c_ad_e.get().strip()
            if c_ad:
                c_tasit = max(0.0, self._sayi(c_tasit_e, tasit_ucreti))
                katsayi = 10 if idx < 4 else 0
                f_satir = satir_kalemleri_hesapla(gundelik, c_tasit, katsayi, 0.0, km_birim_tutar)
                f_satir.update({
                    "guzergah": "",
                    "ad_soyad": c_ad,
                    "akrabalik": "Çocuk",
                })
                satirlar.append(f_satir)

        genel_toplam = round(sum(s["toplam"] for s in satirlar), 2)
        damga_vergisi = round(genel_toplam * dv_orani, 2)
        net_odenen = round(genel_toplam - damga_vergisi, 2)

        self.son_hesaplama = {
            "ad_soyad": ad_soyad,
            "unvan": self.unvan_ent.get().strip(),
            "derece": self.derece_ent.get().strip(),
            "ek_gosterge": self.ek_gosterge_ent.get().strip(),
            "gundelik": gundelik,
            "daire": self.daire_ent.get().strip(),
            "butce_yili": self.h_cetveli.get("butce_yili", "2026"),
            "atama_turu": self.atama_turu_var.get(),
            "es_durumu": es_durumu,
            "km_oran": km_oran,
            "km_oran_etiket": km_oran_etiket,
            "guzergah": guzergah,
            "mesafe_km": mesafe_km,
            "km_birim_tutar": km_birim_tutar,
            "dv_orani": dv_orani,
            "satirlar": satirlar,
            "genel_toplam": genel_toplam,
            "damga_vergisi": damga_vergisi,
            "net_odenen": net_odenen,
        }

        for item in self.tree.get_children():
            self.tree.delete(item)

        for s in satirlar:
            self.tree.insert(
                "",
                tk.END,
                values=(
                    s["guzergah"],
                    s["ad_soyad"],
                    s["akrabalik"],
                    s["kisi_sayisi"],
                    f"{s['yevmiye']:,.2f}",
                    f"{s['tutari_1']:,.2f}",
                    f"{s['tasit_2']:,.2f}",
                    f"{s['sabit_3']:,.2f}",
                    f"{s['km_birim_tutar']:,.2f}TL" if s["akrabalik"] == "Kendisi" else "",
                    f"{s['mesafe_km']:g}" if s["akrabalik"] == "Kendisi" else "",
                    f"{s['degisken_4']:,.2f}" if s["akrabalik"] == "Kendisi" else "",
                    f"{s['toplam']:,.2f}",
                ),
            )

        self.lbl_genel.config(text=f"Genel Toplam: {genel_toplam:,.2f} TL")
        self.lbl_dv.config(text=f"Damga Vergisi: {damga_vergisi:,.2f} TL")
        self.lbl_net.config(text=f"Net Ödenen: {net_odenen:,.2f} TL")

    def _excel_aktar(self):
        if self.son_hesaplama is None:
            self._hesapla_ve_goster()
        if self.son_hesaplama is None:
            return

        h = self.son_hesaplama
        dosya = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            initialfile=f"Yurtici_Surekli_Gorev_Yollugu_{h['ad_soyad'].replace(' ', '_')}.xlsx",
        )
        if not dosya:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Yolluk Bildirimi"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True

        ince = Side(style="thin", color="000000")
        dis_kenar = Side(style="medium", color="000000")
        cerceve = Border(left=ince, right=ince, top=ince, bottom=ince)
        gri_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

        genislikler = [22, 24, 18, 10, 12, 13, 14, 15, 13, 13, 15, 16]
        for idx, g in enumerate(genislikler, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = g

        ws.merge_cells("A1:B1")
        ws["A1"] = "Adı Soyadı"
        ws.merge_cells("C1:D1")
        ws["C1"] = h["ad_soyad"]

        ws.merge_cells("E1:I5")
        ws["E1"] = "YURTİÇİ SÜREKLİ GÖREV YOLLUĞU BİLDİRİMİ"
        ws["E1"].font = Font(size=13, bold=True)
        ws["E1"].alignment = Alignment(horizontal="center", vertical="center")

        ws["J1"] = "Daire"
        ws.merge_cells("K1:L2")
        ws["K1"] = h["daire"]
        ws["K1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells("A2:B2")
        ws["A2"] = "Ünvanı"
        ws.merge_cells("C2:D2")
        ws["C2"] = h["unvan"]

        ws.merge_cells("A3:B3")
        ws["A3"] = "Aylık Kadro Derecesi"
        ws.merge_cells("C3:D3")
        ws["C3"] = h["derece"]

        ws["J3"] = "Bütçe Yılı"
        ws.merge_cells("K3:L3")
        ws["K3"] = h["butce_yili"]
        ws["K3"].alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("A4:B4")
        ws["A4"] = "Ek Göstergesi"
        ws.merge_cells("C4:D4")
        ws["C4"] = h["ek_gosterge"]

        ws.merge_cells("A5:B5")
        ws["A5"] = "Gündeliği"
        ws.merge_cells("C5:D5")
        ws["C5"] = h["gundelik"]
        ws["C5"].number_format = "#,##0.00"

        for r in range(1, 6):
            ws.row_dimensions[r].height = 20
            for c in range(1, 13):
                cell = ws.cell(r, c)
                cell.border = cerceve
                if c in (1, 2, 10) and not (r in (1, 2) and c in (11, 12)):
                    cell.fill = gri_fill
                    cell.font = Font(bold=True, size=9)

        ws.merge_cells("E6:F6")
        ws["E6"] = "GÜNDELİKLER"
        ws["E6"].font = Font(bold=True, size=10)
        ws["E6"].alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("G6:L6")
        ws["G6"] = "Yer Değiştirme Giderleri"
        ws["G6"].font = Font(bold=True, size=10)
        ws["G6"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[6].height = 21
        for c in range(1, 13):
            ws.cell(6, c).border = cerceve
            if c >= 5:
                ws.cell(6, c).fill = gri_fill

        oran_baslik = f"Oranı {h['km_oran_etiket']}"
        basliklar = [
            "Nereden Nereye Gidildiği", "Adı Soyadı", "Akrabalık Derecesi", "Kişi Sayısı",
            "Yevmiye", "Tutarı (1)", "Taşıt Ücreti(2)", "Sabit Unsur(3)",
            oran_baslik, "Mesafe Km/Mil", "Değişken Unsur(4)", "Toplam (1+2+3+4)",
        ]
        ws.row_dimensions[7].height = 26
        for c_idx, b in enumerate(basliklar, start=1):
            c = ws.cell(7, c_idx, b)
            c.font = Font(bold=True, size=9)
            c.fill = gri_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = cerceve

        km_oran_excel = h["km_oran"]
        baslangic_satir = 8
        toplam_satir_sayisi = max(8, len(h["satirlar"]) + 2)
        for i in range(toplam_satir_sayisi):
            r = baslangic_satir + i
            ws.row_dimensions[r].height = 20
            if i < len(h["satirlar"]):
                s = h["satirlar"][i]
                ws.cell(r, 1, s["guzergah"])
                ws.cell(r, 2, s["ad_soyad"])
                ws.cell(r, 3, s["akrabalik"])
                ws.cell(r, 4, s["kisi_sayisi"])
                ws.cell(r, 5, s["yevmiye"]).number_format = "#,##0.00"
                ws.cell(r, 6, f"=D{r}*E{r}").number_format = "#,##0.00"
                ws.cell(r, 7, s["tasit_2"]).number_format = "#,##0.00"
                ws.cell(r, 8, s["sabit_3"]).number_format = "#,##0.00"
                if s["akrabalik"] == "Kendisi":
                    ws.cell(r, 9, f"{s['km_birim_tutar']:,.2f}TL").alignment = Alignment(horizontal="right", vertical="center")
                    ws.cell(r, 10, s["mesafe_km"]).number_format = "#,##0"
                    ws.cell(r, 11, f"=ROUND(J{r}*$C$5*{km_oran_excel}, 2)").number_format = "#,##0.00"
                ws.cell(r, 12, f"=F{r}+G{r}+H{r}+K{r}").number_format = "#,##0.00"

            for c_idx in range(1, 13):
                cell = ws.cell(r, c_idx)
                cell.border = cerceve
                cell.font = Font(size=9)
                if c_idx in (1, 2, 3):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx in (4, 10):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx != 9:
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        tot_r = baslangic_satir + toplam_satir_sayisi
        ws.row_dimensions[tot_r].height = 22
        for c_idx in range(1, 13):
            cell = ws.cell(tot_r, c_idx)
            cell.border = cerceve
            cell.font = Font(bold=True, size=9)
            cell.fill = gri_fill
            harf = openpyxl.utils.get_column_letter(c_idx)
            if c_idx in (6, 7, 8, 11, 12):
                cell.value = f"=SUM({harf}{baslangic_satir}:{harf}{tot_r - 1})"
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

        ozet_bas = tot_r + 2
        ozet_kalemler = [
            ("Genel Toplam :", f"=L{tot_r}"),
            ("Damga Vergisi :", f"=ROUND(L{ozet_bas}*{h['dv_orani']}, 2)"),
            ("Net Ödenen :", f"=L{ozet_bas}-L{ozet_bas + 1}"),
        ]
        for idx, (etiket, formul) in enumerate(ozet_kalemler):
            r = ozet_bas + idx
            ws.row_dimensions[r].height = 20
            ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
            c_lbl = ws.cell(r, 9, etiket)
            c_lbl.font = Font(bold=True, size=9)
            c_lbl.alignment = Alignment(horizontal="right", vertical="center")
            c_val = ws.cell(r, 12, formul)
            c_val.font = Font(bold=True, size=9)
            c_val.number_format = "#,##0.00"
            c_val.alignment = Alignment(horizontal="right", vertical="center")
            for c_i in range(9, 13):
                ws.cell(r, c_i).border = cerceve
                ws.cell(r, c_i).fill = gri_fill

        beyan_r = ozet_bas + 4
        ws.row_dimensions[beyan_r].height = 20
        aciklama_ek = " (Eş Durumu Tayin Gelen - %2,5)" if h.get("es_durumu") else ""
        ws.cell(beyan_r, 1, f"{h['daire']}'ne atanan").font = Font(size=9)
        ws.merge_cells(start_row=beyan_r, start_column=5, end_row=beyan_r, end_column=6)
        ws.cell(beyan_r, 5, h["ad_soyad"]).font = Font(bold=True, size=9)
        ws.merge_cells(start_row=beyan_r, start_column=7, end_row=beyan_r, end_column=12)
        ws.cell(beyan_r, 7, f"ve/aile fertlerine ait yurtiçi sürekli görev yolluğu olarak tahakkuk eden ödemesini bildirir bildirimdir{aciklama_ek}").font = Font(size=9)

        imza_r = beyan_r + 2
        for rr in range(imza_r, imza_r + 5):
            ws.row_dimensions[rr].height = 19

        ws.cell(imza_r, 1, "Görev Yolluğu Olarak Tahakkuk Eden").font = Font(size=9)
        ws.cell(imza_r, 5, "Gerçekleştirme Görevlisi").font = Font(size=9, bold=True)
        ws.cell(imza_r + 1, 5, "Adı Soyadı:").font = Font(size=9)
        ws.cell(imza_r + 2, 5, "Ünvanı:").font = Font(size=9)
        ws.cell(imza_r + 3, 5, "İmzası:").font = Font(size=9)

        ws.merge_cells(start_row=imza_r + 1, start_column=10, end_row=imza_r + 3, end_column=11)
        ws.cell(imza_r + 1, 10, h["ad_soyad"]).alignment = Alignment(horizontal="center", vertical="center")
        for r_box in range(imza_r + 1, imza_r + 4):
            for c_box in range(10, 12):
                ws.cell(r_box, c_box).border = cerceve

        son_satir = imza_r + 4
        for r in range(1, son_satir + 1):
            for c in range(1, 13):
                mevcut = ws.cell(r, c).border
                ust_b = dis_kenar if r == 1 else mevcut.top
                alt_b = dis_kenar if r == son_satir else mevcut.bottom
                sol_b = dis_kenar if c == 1 else mevcut.left
                sag_b = dis_kenar if c == 12 else mevcut.right
                ws.cell(r, c).border = Border(top=ust_b, bottom=alt_b, left=sol_b, right=sag_b)

        wb.save(dosya)
        messagebox.showinfo("Excel Hazır", f"Çerçeveli form düzeninde Excel dosyası oluşturuldu:\n{dosya}")


def main():
    root = tk.Tk()
    SadeSurekliGorevApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
