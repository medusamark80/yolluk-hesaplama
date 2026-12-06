yolluk_web_app.py
import io
import json
import os
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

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

H_GRUP_ANAHTARLARI = {
    "Ek Gösterge 8000 ve Üstü": "ek_gosterge_8000_ustu",
    "Ek Gösterge 6400 (dahil) - 8000 (hariç)": "ek_gosterge_6400_8000",
    "Ek Gösterge 3600 (dahil) - 6400 (hariç)": "ek_gosterge_3600_6400",
    "1-4. Derece": "derece_1_4",
    "5-15. Derece": "derece_5_15",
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
    try:
        with open(AYAR_DOSYASI, "w", encoding="utf-8") as f:
            json.dump({"h_cetveli": h_cetveli, "raic": raic}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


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


def excel_olustur_bytes(h: dict) -> bytes:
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

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def main():
    st.set_page_config(
        page_title="Yurtiçi Sürekli Görev Yolluğu Bildirimi",
        page_icon="🧾",
        layout="wide",
    )

    if "h_cetveli" not in st.session_state or "raic" not in st.session_state:
        h_init, r_init = ayarlari_yukle()
        st.session_state.h_cetveli = h_init
        st.session_state.raic = r_init
    if "cocuk_sayisi" not in st.session_state:
        st.session_state.cocuk_sayisi = 0

    h_cetveli = st.session_state.h_cetveli
    raic = st.session_state.raic

    st.title("Yurtiçi Sürekli Görev Yolluğu Bildirimi")

    with st.expander("H Cetveli ve Damga Vergisi Ayarları (Manuel Kaydet)", expanded=True):
        c1, c2, c3, c4 = st.columns([3, 1.5, 1.5, 1.5])
        h_grup = c1.selectbox(
            "H Cetveli Grubu",
            list(H_GRUP_ANAHTARLARI.keys()),
            index=4,
        )
        secili_anahtar = H_GRUP_ANAHTARLARI[h_grup]
        gundelik = c2.number_input(
            "Gündeliği (TL)",
            min_value=1.0,
            value=float(h_cetveli.get(secili_anahtar, 850.0)),
            step=10.0,
            format="%.2f",
        )
        dv_orani = c3.number_input(
            "Damga Vergisi Oranı",
            min_value=0.0,
            value=float(h_cetveli.get("damga_vergisi_orani", 0.00759)),
            step=0.00001,
            format="%.5f",
        )
        c4.write("")
        c4.write("")
        if c4.button("Manuel Kaydet", use_container_width=True):
            h_cetveli[secili_anahtar] = round(float(gundelik), 2)
            h_cetveli["damga_vergisi_orani"] = float(dv_orani)
            ayarlari_kaydet(h_cetveli, raic)
            st.success(f"{h_grup} gündelik tutarı ({gundelik:,.2f} TL) kaydedildi.")

    st.subheader("Kişi, Atama Türü, Aile Fertleri ve Güzergâh")

    r1_c1, r1_c2, r1_c3, r1_c4, r1_c5 = st.columns([2.2, 1, 1.8, 1, 2.5])
    ad_soyad = r1_c1.text_input("Adı Soyadı", placeholder="Örn: Ahmet Yılmaz")
    derece = r1_c2.text_input("Kademe / Derecesi", value="1/2")
    unvan = r1_c3.text_input("Ünvanı", value="Sağlık Memuru")
    ek_gosterge = r1_c4.text_input("Ek Göstergesi", value="3600")
    daire = r1_c5.text_input("Daire", value=h_cetveli.get("daire", "Osmaniye Eğitim ve Araştırma Hastanesi"))

    r2_c1, r2_c2 = st.columns([1.8, 3.2])
    atama_turu = r2_c1.selectbox(
        "Atama Türü",
        ["Normal Sürekli Görev", "Eş Durumu Tayin Gelen"],
    )
    es_durumu = atama_turu == "Eş Durumu Tayin Gelen"

    if es_durumu:
        r2_c2.info("Eş Durumu Tayin Modu: Eş seçeneği kapalıdır; değişken unsur gündeliğin %2,5'i üzerinden hesaplanır.")
    else:
        r2_c2.info("Normal Mod: Değişken unsur %5; eş (10x) ve en fazla 4 çocuk (10x) hesaplanır.")

    il_secenekleri = sorted(raic.keys())
    if "OSMANİYE" not in il_secenekleri:
        il_secenekleri.insert(0, "OSMANİYE")

    r3_c1, r3_c2, r3_c3, r3_c4 = st.columns([1.5, 1.5, 1.2, 1.2])
    nereden = r3_c1.selectbox(
        "İller (Geldiği İl)",
        il_secenekleri,
        index=il_secenekleri.index("ADANA") if "ADANA" in il_secenekleri else 0,
    )
    nereye = r3_c2.selectbox(
        "Gidilen İl",
        il_secenekleri,
        index=il_secenekleri.index("OSMANİYE") if "OSMANİYE" in il_secenekleri else 0,
    )

    nereden_key = il_anahtar_normalize(nereden)
    nereye_key = il_anahtar_normalize(nereye)
    hedef_key = None
    if nereden_key in raic and nereden_key != "OSMANİYE":
        hedef_key = nereden_key
    elif nereye_key in raic and nereye_key != "OSMANİYE":
        hedef_key = nereye_key
    elif nereden_key in raic:
        hedef_key = nereden_key
    elif nereye_key in raic:
        hedef_key = nereye_key

    varsayilan_km, varsayilan_ucret = raic[hedef_key] if hedef_key else (86.0, 350.0)

    mesafe_km = r3_c3.number_input(
        "Kilometre (Km)",
        min_value=0.0,
        value=float(varsayilan_km),
        step=1.0,
        format="%.0f",
        key=f"km_{nereden}_{nereye}_{varsayilan_km}",
    )
    tasit_ucreti = r3_c4.number_input(
        "Bilet Ücreti (TL)",
        min_value=0.0,
        value=float(varsayilan_ucret),
        step=10.0,
        format="%.2f",
        key=f"bilet_{nereden}_{nereye}_{varsayilan_ucret}",
    )

    es_ad = ""
    es_tasit = float(tasit_ucreti)
    if not es_durumu:
        e1, e2, _ = st.columns([2, 1.2, 2.8])
        es_ad = e1.text_input("Eşinin Adı Soyadı", placeholder="Varsa eşinin adı soyadı")
        es_tasit = e2.number_input(
            "Eş Taşıt (TL)",
            min_value=0.0,
            value=float(tasit_ucreti),
            step=10.0,
            format="%.2f",
            key=f"es_bilet_{nereden}_{nereye}_{varsayilan_ucret}",
        )

    b_c1, b_c2, _ = st.columns([1.4, 1.4, 4.2])
    if b_c1.button("+ Çocuk Ekle", use_container_width=True):
        st.session_state.cocuk_sayisi += 1
    if b_c2.button("Son Çocuğu Sil", use_container_width=True, disabled=st.session_state.cocuk_sayisi == 0):
        st.session_state.cocuk_sayisi = max(0, st.session_state.cocuk_sayisi - 1)

    cocuk_listesi = []
    for idx in range(st.session_state.cocuk_sayisi):
        cc1, cc2, _ = st.columns([2, 1.2, 2.8])
        c_ad = cc1.text_input(f"Çocuk {idx + 1} Adı Soyadı", key=f"cocuk_ad_{idx}")
        c_bilet = cc2.number_input(
            f"Çocuk {idx + 1} Bilet (TL)",
            min_value=0.0,
            value=float(tasit_ucreti),
            step=10.0,
            format="%.2f",
            key=f"cocuk_bilet_{idx}_{nereden}_{nereye}_{varsayilan_ucret}",
        )
        if c_ad.strip():
            cocuk_listesi.append((c_ad.strip(), float(c_bilet)))

    st.divider()
    st.subheader("Hesaplama Sonucu")

    if not ad_soyad.strip():
        st.warning("Hesaplama tablosunu ve Excel çıktısını oluşturmak için lütfen kişinin Adı Soyadı bilgisini girin.")
    else:
        km_oran = 0.025 if es_durumu else 0.05
        km_oran_etiket = "%2,5" if es_durumu else "%5"
        km_birim_tutar = round(float(gundelik) * km_oran, 4)
        guzergah = f"{tr_upper(nereden)} / {tr_upper(nereye)}"

        satirlar = []
        kendisi_satir = satir_kalemleri_hesapla(float(gundelik), float(tasit_ucreti), 20, float(mesafe_km), km_birim_tutar)
        kendisi_satir.update({
            "guzergah": guzergah,
            "ad_soyad": ad_soyad.strip(),
            "akrabalik": "Kendisi",
        })
        satirlar.append(kendisi_satir)

        if not es_durumu and es_ad.strip():
            es_satir = satir_kalemleri_hesapla(float(gundelik), float(es_tasit), 10, 0.0, km_birim_tutar)
            es_satir.update({
                "guzergah": "",
                "ad_soyad": es_ad.strip(),
                "akrabalik": "Eşi",
            })
            satirlar.append(es_satir)

        for idx, (c_ad, c_tasit) in enumerate(cocuk_listesi):
            katsayi = 10 if idx < 4 else 0
            c_satir = satir_kalemleri_hesapla(float(gundelik), c_tasit, katsayi, 0.0, km_birim_tutar)
            c_satir.update({
                "guzergah": "",
                "ad_soyad": c_ad,
                "akrabalik": "Çocuk",
            })
            satirlar.append(c_satir)

        genel_toplam = round(sum(s["toplam"] for s in satirlar), 2)
        damga_vergisi = round(genel_toplam * float(dv_orani), 2)
        net_odenen = round(genel_toplam - damga_vergisi, 2)

        tablo_verisi = []
        for s in satirlar:
            tablo_verisi.append({
                "Nereden Nereye Gidildiği": s["guzergah"],
                "Adı Soyadı": s["ad_soyad"],
                "Akrabalık Derecesi": s["akrabalik"],
                "Kişi Sayısı": s["kisi_sayisi"],
                "Yevmiye": f"{s['yevmiye']:,.2f}",
                "Tutarı (1)": f"{s['tutari_1']:,.2f}",
                "Taşıt Ücreti(2)": f"{s['tasit_2']:,.2f}",
                "Sabit Unsur(3)": f"{s['sabit_3']:,.2f}",
                f"Oranı {km_oran_etiket}": f"{s['km_birim_tutar']:,.2f} TL" if s["akrabalik"] == "Kendisi" else "",
                "Mesafe Km/Mil": f"{s['mesafe_km']:g}" if s["akrabalik"] == "Kendisi" else "",
                "Değişken Unsur(4)": f"{s['degisken_4']:,.2f}" if s["akrabalik"] == "Kendisi" else "",
                "Toplam (1+2+3+4)": f"{s['toplam']:,.2f}",
            })

        st.dataframe(pd.DataFrame(tablo_verisi), use_container_width=True, hide_index=True)

        m1, m2, m3 = st.columns(3)
        m1.metric("Genel Toplam", f"{genel_toplam:,.2f} TL")
        m2.metric("Damga Vergisi", f"{damga_vergisi:,.2f} TL")
        m3.metric("Net Ödenen", f"{net_odenen:,.2f} TL")

        hesap_paketi = {
            "ad_soyad": ad_soyad.strip(),
            "unvan": unvan.strip(),
            "derece": derece.strip(),
            "ek_gosterge": ek_gosterge.strip(),
            "gundelik": float(gundelik),
            "daire": daire.strip(),
            "butce_yili": h_cetveli.get("butce_yili", "2026"),
            "atama_turu": atama_turu,
            "es_durumu": es_durumu,
            "km_oran": km_oran,
            "km_oran_etiket": km_oran_etiket,
            "guzergah": guzergah,
            "mesafe_km": float(mesafe_km),
            "km_birim_tutar": km_birim_tutar,
            "dv_orani": float(dv_orani),
            "satirlar": satirlar,
            "genel_toplam": genel_toplam,
            "damga_vergisi": damga_vergisi,
            "net_odenen": net_odenen,
        }

        excel_bytes = excel_olustur_bytes(hesap_paketi)
        st.download_button(
            label="EXCEL'E AKTAR (.xlsx)",
            data=excel_bytes,
            file_name=f"Yurtici_Surekli_Gorev_Yollugu_{ad_soyad.strip().replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    with st.expander("Güncel Raiç Bedel Listesi Düzenle"):
        rc1, rc2, rc3, rc4 = st.columns([2, 1.2, 1.2, 1.2])
        secilen_il = rc1.selectbox("Düzenlenecek İl", sorted(raic.keys()), key="raic_duzenle_il")
        mevcut_km, mevcut_ucret = raic[secilen_il]
        yeni_km = rc2.number_input("Mesafe (KM)", min_value=0.0, value=float(mevcut_km), step=1.0, format="%.0f", key=f"r_km_{secilen_il}")
        yeni_ucret = rc3.number_input("Bilet Ücreti (TL)", min_value=0.0, value=float(mevcut_ucret), step=10.0, format="%.2f", key=f"r_uc_{secilen_il}")
        rc4.write("")
        rc4.write("")
        if rc4.button("İl Raiç Kaydet", use_container_width=True):
            raic[secilen_il] = [round(float(yeni_km), 2), round(float(yeni_ucret), 2)]
            ayarlari_kaydet(h_cetveli, raic)
            st.success(f"{secilen_il} raiç bedeli ({yeni_km:g} km / {yeni_ucret:,.2f} TL) güncellendi.")
            st.rerun()

        raic_df = pd.DataFrame(
            [{"İl": il, "Mesafe (KM)": km, "Bilet Ücreti (TL)": ucret} for il, (km, ucret) in sorted(raic.items())]
        )
        st.dataframe(raic_df, use_container_width=True, hide_index=True, height=260)


if __name__ == "__main__":
    main()