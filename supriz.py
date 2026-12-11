import pandas as pd
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment

# --- AYARLAR ---
FIKSTUR_DOSYALARI = ["fixtures.xlsx", "altligfixtures.xlsx"]
CIKTI_EXCEL = "supriz_tahminler.xlsx"
GECMIS_DOSYALAR = [
    ("all-euro-data-2024-2025.xlsx", 1.0),
    ("all-euro-data-2025-2026.xlsx", 1.0),
    ("all-euro-data-2026-2027.xlsx", 2.0),
    ("new_leagues_data.xlsx", 1.5),
    ("all-new-data.xlsx", 1.5)
]

def tarih_duzenle(tarih_val):
    if pd.isna(tarih_val):
        return ""
    if isinstance(tarih_val, datetime):
        return tarih_val.strftime("%d.%m.%Y")
    s = str(tarih_val).split(" ")[0]
    if "-" in s and len(s.split("-")[0]) == 4:
        parcalar = s.split("-")
        return f"{parcalar[2]}.{parcalar[1]}.{parcalar[0]}"
    return s

def gecmis_verileri_yukle():
    tum_maclar = []
    print("3 sezonluk arşiv ve alt lig verileri analiz ediliyor, lütfen bekleyin...")

    for dosya, agirlik in GECMIS_DOSYALAR:
        if os.path.exists(dosya):
            excel_verisi = pd.read_excel(dosya, sheet_name=None)
            for lig_adi, df in excel_verisi.items():
                temel_sutunlar = ['HomeTeam', 'AwayTeam', 'FTHG', 'FTAG', 'FTR', 'HTHG', 'HTAG', 'HTR']
                if all(col in df.columns for col in temel_sutunlar):
                    alinacak_sutunlar = temel_sutunlar.copy()
                    for ekstra in ['B365H', 'B365A', 'HST', 'AST', 'HR', 'AR']:
                        if ekstra in df.columns:
                            alinacak_sutunlar.append(ekstra)

                    temiz_df = df[alinacak_sutunlar].dropna(subset=temel_sutunlar).copy()
                    temiz_df['Agirlik'] = agirlik
                    tum_maclar.append(temiz_df)

    if not tum_maclar:
        raise ValueError("Hiçbir veri yüklenemedi. Dosya adlarını kontrol et.")

    birlesik_df = pd.concat(tum_maclar, ignore_index=True)
    print(f"Toplam {len(birlesik_df)} maç analiz havuzuna alındı.\n")
    return birlesik_df

def gelismis_takim_endeksleri(df, takim):
    takim_maclari = df[(df['HomeTeam'] == takim) | (df['AwayTeam'] == takim)]
    if len(takim_maclari) < 8:
        return None

    ev = df[df['HomeTeam'] == takim]
    dep = df[df['AwayTeam'] == takim]
    toplam_agirlik = takim_maclari['Agirlik'].sum()

    ev_cb = ev[(ev['HTR'] == 'A') & (ev['FTR'] == 'H')]['Agirlik'].sum()
    dep_cb = dep[(dep['HTR'] == 'H') & (dep['FTR'] == 'A')]['Agirlik'].sum()
    comeback_yuzde = ((ev_cb + dep_cb) / toplam_agirlik) * 100

    ev_ck = ev[(ev['HTR'] == 'H') & (ev['FTR'] == 'A')]['Agirlik'].sum()
    dep_ck = dep[(dep['HTR'] == 'A') & (dep['FTR'] == 'H')]['Agirlik'].sum()
    cokus_yuzde = ((ev_ck + dep_ck) / toplam_agirlik) * 100

    arti_6_ag = takim_maclari[(takim_maclari['FTHG'] + takim_maclari['FTAG']) >= 6]['Agirlik'].sum()
    arti_6_yuzde = (arti_6_ag / toplam_agirlik) * 100

    ust25_ag = takim_maclari[(takim_maclari['FTHG'] + takim_maclari['FTAG']) >= 3]['Agirlik'].sum()
    ust25_yuzde = (ust25_ag / toplam_agirlik) * 100

    kg_ag = takim_maclari[(takim_maclari['FTHG'] > 0) & (takim_maclari['FTAG'] > 0)]['Agirlik'].sum()
    kg_yuzde = (kg_ag / toplam_agirlik) * 100

    ev_gol_atma_yuzde = (len(ev[ev['FTHG'] >= 1]) / len(ev) * 100) if len(ev) > 0 else 0
    dep_gol_atma_yuzde = (len(dep[dep['FTAG'] >= 1]) / len(dep) * 100) if len(dep) > 0 else 0

    isabetli_sut_ort = 0
    if 'HST' in df.columns and 'AST' in df.columns:
        ev_sut = ev['HST'].mean() if not ev.empty else 0
        dep_sut = dep['AST'].mean() if not dep.empty else 0
        isabetli_sut_ort = (ev_sut + dep_sut) / 2

    mac_basi_gol = (takim_maclari['FTHG'] + takim_maclari['FTAG']).mean()
    son_6 = takim_maclari.tail(6)
    son_6_gol_ort = (son_6['FTHG'] + son_6['FTAG']).mean()

    son_6_atilan = (son_6[son_6['HomeTeam'] == takim]['FTHG'].sum() +
                    son_6[son_6['AwayTeam'] == takim]['FTAG'].sum()) / len(son_6)

    iy_ust_yuzde = (len(takim_maclari[(takim_maclari['HTHG'] + takim_maclari['HTAG']) >= 2]) / len(takim_maclari)) * 100

    return {
        "comeback_yuzde": round(comeback_yuzde, 1),
        "cokus_yuzde": round(cokus_yuzde, 1),
        "isabetli_sut_ort": round(isabetli_sut_ort, 2),
        "arti_6_yuzde": round(arti_6_yuzde, 1),
        "ust25_yuzde": round(ust25_yuzde, 1),
        "kg_yuzde": round(kg_yuzde, 1),
        "ev_gol_atma_yuzde": round(ev_gol_atma_yuzde, 1),
        "dep_gol_atma_yuzde": round(dep_gol_atma_yuzde, 1),
        "mac_basi_gol": round(mac_basi_gol, 2),
        "son_6_gol_ort": round(son_6_gol_ort, 2),
        "son_6_atilan": round(son_6_atilan, 2),
        "iy_ust_yuzde": round(iy_ust_yuzde, 1)
    }
def oran_hafizasi_analiz(df, ms1, ms2):
    if 'B365H' not in df.columns or 'B365A' not in df.columns or ms1 <= 0 or ms2 <= 0:
        return 0, 0, 0

    benzer_maclar = df[
        (df['B365H'].between(ms1 - 0.12, ms1 + 0.12)) &
        (df['B365A'].between(ms2 - 0.12, ms2 + 0.12))
    ]
    sayi = len(benzer_maclar)
    if sayi < 15:
        return 0, 0, sayi

    donus_sayisi = len(benzer_maclar[((benzer_maclar['HTR'] == 'H') & (benzer_maclar['FTR'] == 'A')) |
                                     ((benzer_maclar['HTR'] == 'A') & (benzer_maclar['FTR'] == 'H'))])
    arti6_sayisi = len(benzer_maclar[(benzer_maclar['FTHG'] + benzer_maclar['FTAG']) >= 6])

    return round((donus_sayisi / sayi) * 100, 1), round((arti6_sayisi / sayi) * 100, 1), sayi

def exceli_guzellestir(dosya_yolu):
    wb = load_workbook(dosya_yolu)
    baslik_dolgu = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    baslik_yazi = Font(color="FFFFFF", bold=True)
    elit_yesil = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    guclu_sari = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.fill = baslik_dolgu
            cell.font = baslik_yazi
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row in ws.iter_rows(min_row=2):
            for idx, cell in enumerate(row):
                if idx != len(row) - 1:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            if ws.title == "Supriz_1_2_ve_Arti6":
                p1 = int(row[6].value or 0)
                p2 = int(row[7].value or 0)
                dolgu = elit_yesil if (p1 >= 80 and p2 >= 80) else guclu_sari
            else:
                guven = int(row[7].value or 0)
                dolgu = elit_yesil if guven >= 86 else guclu_sari

            for cell in row:
                cell.fill = dolgu

        sabit_genislikler = {
            "A": 13, "B": 8, "C": 7, "D": 28, "E": 9, "F": 9,
            "G": 15, "H": 15, "I": 26, "J": 66
        }
        for col_harf, genislik in sabit_genislikler.items():
            ws.column_dimensions[col_harf].width = genislik

    wb.save(dosya_yolu)
def html_olustur(supriz_df, normal_df):
    guncelleme_zamani = datetime.now().strftime("%d.%m.%Y %H:%M")

    def kart_olustur(df, tip):
        if df.empty:
            return "<div class='bos-mesaj'>Bu kategoride kriterlere uyan maç bulunamadı.</div>"
        html = ""
        for _, r in df.iterrows():
            if tip == "supriz":
                p1, p2 = int(r['1/2-2/1 Puan']), int(r['+6 Gol Puan'])
                elit_mi = (p1 >= 80 and p2 >= 80)
                kart_sinif = "kart elit-kart" if elit_mi else "kart"
                rozet_html = f"<span class='rozet yesil'>1/2-2/1: %{p1}</span> <span class='rozet turuncu'>+6 Gol: %{p2}</span>"
                hedef = r['Hedef Senaryo']
                detay = r['Detay']
            else:
                gp = int(r['Güven Puanı'])
                elit_mi = (gp >= 86)
                kart_sinif = "kart elit-kart" if elit_mi else "kart"
                rozet_html = f"<span class='rozet mavi'>Güven: %{gp}</span>"
                hedef = r['Önerilen Tahmin']
                detay = r['Analiz Detayı']

            html += f"""
            <div class="{kart_sinif}">
                <div class="kart-ust">
                    <span class="lig-etiket">{r['Lig']}</span>
                    <span class="tarih-saat">{r['Tarih']} • {r['Saat']}</span>
                </div>
                <div class="mac-baslik">{r['Maç']}</div>
                <div class="oran-satir">MS1: <b>{r['MS1']}</b> &nbsp;•&nbsp; MS2: <b>{r['MS2']}</b></div>
                <div class="hedef-kutu">
                    <div class="hedef-yazi">🎯 {hedef}</div>
                    <div class="rozetler">{rozet_html}</div>
                </div>
                <details class="detay-acilir">
                    <summary>📊 İstatistik Detayını Göster</summary>
                    <p>{detay}</p>
                </details>
            </div>
            """
        return html

    html_icerik = f"""<!DOCTYPE html>
<html lang="tr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
    <title>Maç Analiz Paneli</title>
    <style>
        * {{ box-sizing: border-box; }}
        body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background: #111827; color: #f3f4f6; margin: 0; padding: 14px; }}
        .container {{ max-width: 680px; margin: auto; }}
        header {{ text-align: center; padding: 12px 0 18px 0; }}
        h1 {{ margin: 0; font-size: 24px; font-weight: 800; color: #f9fafb; }}
        .meta {{ color: #9ca3af; font-size: 13px; margin-top: 6px; }}
        .tabs {{ display: flex; gap: 10px; margin-bottom: 18px; position: sticky; top: 8px; z-index: 10; background: #111827; padding: 6px 0; }}
        .tab-btn {{ flex: 1; background: #1f2937; color: #9ca3af; border: 1px solid #374151; padding: 15px 8px; border-radius: 14px; cursor: pointer; font-weight: 700; font-size: 15px; transition: 0.2s; }}
        .tab-btn.active {{ background: #2563eb; color: #ffffff; border-color: #3b82f6; box-shadow: 0 4px 14px rgba(37, 99, 235, 0.35); }}
        .tab-content {{ display: none; flex-direction: column; gap: 16px; }}
        .tab-content.active {{ display: flex; }}
        .kart {{ background: #1f2937; border: 1px solid #374151; border-radius: 18px; padding: 18px; box-shadow: 0 4px 12px rgba(0,0,0,0.25); }}
        .elit-kart {{ border-left: 6px solid #10b981; background: linear-gradient(145deg, #1f2937 0%, #162e2b 100%); }}
        .kart-ust {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }}
        .lig-etiket {{ background: #374151; color: #f3f4f6; padding: 4px 10px; border-radius: 8px; font-size: 13px; font-weight: 700; }}
        .tarih-saat {{ color: #9ca3af; font-size: 14px; font-weight: 500; }}
        .mac-baslik {{ font-size: 20px; font-weight: 800; color: #ffffff; margin-bottom: 8px; line-height: 1.3; }}
        .oran-satir {{ font-size: 15px; color: #d1d5db; margin-bottom: 14px; }}
        .hedef-kutu {{ background: #111827; padding: 14px; border-radius: 12px; display: flex; flex-direction: column; gap: 10px; }}
        .hedef-yazi {{ font-size: 17px; font-weight: 800; color: #34d399; }}
        .rozetler {{ display: flex; gap: 8px; flex-wrap: wrap; }}
        .rozet {{ padding: 5px 12px; border-radius: 8px; font-size: 13px; font-weight: 700; }}
        .yesil {{ background: rgba(16, 185, 129, 0.18); color: #34d399; border: 1px solid rgba(16, 185, 129, 0.35); }}
        .turuncu {{ background: rgba(245, 158, 11, 0.18); color: #fbbf24; border: 1px solid rgba(245, 158, 11, 0.35); }}
        .mavi {{ background: rgba(59, 130, 246, 0.18); color: #60a5fa; border: 1px solid rgba(59, 130, 246, 0.35); }}
        .detay-acilir {{ margin-top: 14px; font-size: 14px; color: #9ca3af; }}
        .detay-acilir summary {{ cursor: pointer; color: #93c5fd; font-weight: 600; padding: 4px 0; }}
        .detay-acilir p {{ margin: 10px 0 0 0; line-height: 1.6; color: #e5e7eb; background: #111827; padding: 12px; border-radius: 10px; font-size: 13px; }}
        .bos-mesaj {{ text-align: center; padding: 40px 20px; color: #9ca3af; background: #1f2937; border-radius: 16px; font-size: 16px; }}
    </style>
</head>
<body>
<div class="container">
    <header>
        <h1>⚽ Maç Analiz Paneli</h1>
        <div class="meta">Son Güncelleme: {guncelleme_zamani}</div>
    </header>
    <div class="tabs">
        <button class="tab-btn active" onclick="openTab('supriz', this)">🔥 Süpriz ({len(supriz_df)})</button>
        <button class="tab-btn" onclick="openTab('normal', this)">✅ Banko & Gol ({len(normal_df)})</button>
    </div>
    <div id="supriz" class="tab-content active">{kart_olustur(supriz_df, 'supriz')}</div>
    <div id="normal" class="tab-content">{kart_olustur(normal_df, 'normal')}</div>
</div>
<script>
function openTab(tabId, btn) {{
    document.querySelectorAll('.tab-content').forEach(el => el.classList.remove('active'));
    document.querySelectorAll('.tab-btn').forEach(el => el.classList.remove('active'));
    document.getElementById(tabId).classList.add('active');
    btn.classList.add('active');
}}
</script>
</body>
</html>"""

    with open("index.html", "w", encoding="utf-8") as f:
        f.write(html_icerik)
    print("Mobil uyumlu ferah 'index.html' oluşturuldu!")
def fikstur_tara(gecmis_df):
    fikstur_listesi = []
    for f_dosya in FIKSTUR_DOSYALARI:
        if os.path.exists(f_dosya):
            df_parca = pd.read_csv(f_dosya) if f_dosya.endswith(".csv") else pd.read_excel(f_dosya)
            fikstur_listesi.append(df_parca)
            print(f"Fikstür yüklendi: {f_dosya} ({len(df_parca)} maç)")
        else:
            print(f"Bilgi: {f_dosya} bulunamadı, atlanıyor...")

    if not fikstur_listesi:
        print("HATA: Hiçbir fikstür dosyası bulunamadı!")
        return

    fikstur_df = pd.concat(fikstur_listesi, ignore_index=True)
    supriz_listesi = []
    normal_listesi = []

    for _, row in fikstur_df.iterrows():
        ev = row.get('HomeTeam')
        dep = row.get('AwayTeam')
        if pd.isna(ev) or pd.isna(dep):
            continue

        ev_p = gelismis_takim_endeksleri(gecmis_df, ev)
        dep_p = gelismis_takim_endeksleri(gecmis_df, dep)
        if not ev_p or not dep_p:
            continue

        ms1 = float(row.get('B365H', 0) or 0)
        ms2 = float(row.get('B365A', 0) or 0)
        ust25 = float(row.get('B365>2.5', 0) or 0)

        puan_donus = 0
        puan_arti6 = 0
        kisa_ozet = []
        notlar = []

        ev_donus_uyum = ev_p['comeback_yuzde'] >= 3.2 and dep_p['cokus_yuzde'] >= 3.2
        dep_donus_uyum = dep_p['comeback_yuzde'] >= 3.2 and ev_p['cokus_yuzde'] >= 3.2

        if ev_donus_uyum and dep_donus_uyum:
            puan_donus += 45
            kisa_ozet.append("1/2 veya 2/1 (Çift Yön)")
            notlar.append(f"Çift Yönlü Kaos (CB %{ev_p['comeback_yuzde']}/%{dep_p['comeback_yuzde']})")
        elif ev_donus_uyum:
            puan_donus += 40
            kisa_ozet.append("2/1 Endeks Uyumu")
            notlar.append(f"Ev CB %{ev_p['comeback_yuzde']} x Dep Çöküş %{dep_p['cokus_yuzde']}")
        elif dep_donus_uyum:
            puan_donus += 40
            kisa_ozet.append("1/2 Endeks Uyumu")
            notlar.append(f"Dep CB %{dep_p['comeback_yuzde']} x Ev Çöküş %{ev_p['cokus_yuzde']}")

        if ev_p['isabetli_sut_ort'] >= 4.8 or dep_p['isabetli_sut_ort'] >= 4.8:
            puan_donus += 20
            notlar.append(f"İsabetli Şut ({ev_p['isabetli_sut_ort']}/{dep_p['isabetli_sut_ort']})")

        if 1.85 <= ms1 <= 2.90 and 1.85 <= ms2 <= 2.90 and 0 < ust25 <= 1.55:
            puan_donus += 25
            puan_arti6 += 20
            notlar.append(f"Süper Golcü Dengeli Maç ({ms1}/{ms2}, Üst {ust25})")
        elif ms1 <= 1.35 or ms2 <= 1.35:
            puan_donus -= 15

        ort_arti6 = (ev_p['arti_6_yuzde'] + dep_p['arti_6_yuzde']) / 2
        if ort_arti6 >= 5.2:
            puan_arti6 += 35
            notlar.append(f"+6 Geçmişi %{round(ort_arti6, 1)}")

        ort_gol = (ev_p['mac_basi_gol'] + dep_p['mac_basi_gol']) / 2
        son6_ort = (ev_p['son_6_gol_ort'] + dep_p['son_6_gol_ort']) / 2
        if ort_gol >= 3.0 and son6_ort >= 2.95:
            puan_arti6 += 30
            notlar.append(f"Genel Ort {round(ort_gol, 2)} | Son 6 Ort {round(son6_ort, 2)}")

        ort_iy_ust = (ev_p['iy_ust_yuzde'] + dep_p['iy_ust_yuzde']) / 2
        if ort_iy_ust >= 34.0:
            puan_arti6 += 15
            notlar.append(f"İY 1.5 Üst %{round(ort_iy_ust, 1)}")

        oran_donus_yuzde, oran_arti6_yuzde, benzer_sayi = oran_hafizasi_analiz(gecmis_df, ms1, ms2)
        if benzer_sayi >= 15:
            if oran_donus_yuzde >= 5.0:
                puan_donus += 15
                notlar.append(f"Oran 1/2-2/1 %{oran_donus_yuzde}")
            if oran_arti6_yuzde >= 6.0:
                puan_arti6 += 10
                notlar.append(f"Oran +6 %{oran_arti6_yuzde}")

        if puan_donus >= 78 or puan_arti6 >= 75:
            if puan_donus >= 78 and not kisa_ozet:
                kisa_ozet.append("1/2 - 2/1")
            if puan_arti6 >= 75:
                kisa_ozet.append("+6 Gol")

            supriz_listesi.append({
                "Tarih": tarih_duzenle(row.get('Date', '')),
                "Saat": str(row.get('Time', ''))[:5],
                "Lig": row.get('Div', ''),
                "Maç": f"{ev} - {dep}",
                "MS1": ms1,
                "MS2": ms2,
                "1/2-2/1 Puan": min(max(puan_donus, 0), 100),
                "+6 Gol Puan": min(max(puan_arti6, 0), 100),
                "Hedef Senaryo": " + ".join(kisa_ozet),
                "Detay": " | ".join(notlar),
                "MaksPuan": max(puan_donus, puan_arti6)
            })

        ort_ust25 = (ev_p['ust25_yuzde'] + dep_p['ust25_yuzde']) / 2
        ort_kg = (ev_p['kg_yuzde'] + dep_p['kg_yuzde']) / 2

        normal_tahmin = ""
        guven_puani = 0
        normal_detay = []

        if ort_ust25 >= 58.0 and son6_ort >= 2.85 and (0 < ust25 <= 1.65):
            guven_puani = int(min(ort_ust25 + 24, 96))
            normal_tahmin = "2.5 ÜST"
            normal_detay.append(f"2.5 Üst %{round(ort_ust25, 1)} | Son 6 Ort {round(son6_ort, 2)} | Üst Oran {ust25}")

        elif (1.75 <= ms1 <= 3.10 and 1.75 <= ms2 <= 3.10 and
              ort_kg >= 60.0 and
              ev_p['ev_gol_atma_yuzde'] >= 75.0 and
              dep_p['dep_gol_atma_yuzde'] >= 68.0 and
              ev_p['son_6_atilan'] >= 1.3 and dep_p['son_6_atilan'] >= 1.2):
            guven_puani = int(min(ort_kg + 23, 95))
            normal_tahmin = "KG VAR"
            normal_detay.append(f"Dengeli Güç ({ms1}/{ms2}) | KG %{round(ort_kg, 1)} | İç/Dış Gol Atma %{ev_p['ev_gol_atma_yuzde']}/%{dep_p['dep_gol_atma_yuzde']}")

        if guven_puani >= 81 and normal_tahmin:
            normal_listesi.append({
                "Tarih": tarih_duzenle(row.get('Date', '')),
                "Saat": str(row.get('Time', ''))[:5],
                "Lig": row.get('Div', ''),
                "Maç": f"{ev} - {dep}",
                "MS1": ms1,
                "MS2": ms2,
                "2.5 Üst Oran": ust25,
                "Güven Puanı": guven_puani,
                "Önerilen Tahmin": normal_tahmin,
                "Analiz Detayı": " | ".join(normal_detay)
            })

    with pd.ExcelWriter(CIKTI_EXCEL, engine='openpyxl') as writer:
        if supriz_listesi:
            df_supriz = pd.DataFrame(supriz_listesi).sort_values(by="MaksPuan", ascending=False).drop(columns=["MaksPuan"])
        else:
            df_supriz = pd.DataFrame(columns=["Tarih", "Saat", "Lig", "Maç", "MS1", "MS2", "1/2-2/1 Puan", "+6 Gol Puan", "Hedef Senaryo", "Detay"])
        df_supriz.to_excel(writer, sheet_name="Supriz_1_2_ve_Arti6", index=False)

        if normal_listesi:
            df_normal = pd.DataFrame(normal_listesi).sort_values(by="Güven Puanı", ascending=False)
        else:
            df_normal = pd.DataFrame(columns=["Tarih", "Saat", "Lig", "Maç", "MS1", "MS2", "2.5 Üst Oran", "Güven Puanı", "Önerilen Tahmin", "Analiz Detayı"])
        df_normal.to_excel(writer, sheet_name="Normal_Tahminler", index=False)

    exceli_guzellestir(CIKTI_EXCEL)
    html_olustur(df_supriz, df_normal)
    print(f"BAŞARILI: '{CIKTI_EXCEL}' ve mobil uyumlu 'index.html' oluşturuldu!")

if __name__ == "__main__":
    gecmis_veriler = gecmis_verileri_yukle()
    fikstur_tara(gecmis_veriler)
