import os
import random
import re
import time

import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

# ========================= AYARLAR =========================
# Elle arama yapmak istersen (OTOMATIK_URET = False iken kullanılır)
ARAMALAR = [
    # "Kadıköy sigorta şirketi",
]

# --- OTOMATİK ARAMA ÜRETİMİ: her ilçe x her sektör için "İLÇE İL SEKTÖR" aranır ---
OTOMATIK_URET = True
IL_ADI = "İstanbul"   # Aynı isimli ilçeleri karıştırmamak için aramaya eklenir
ILCELER = [
     "Çekmeköy", "Zeytinburnu", "Bayrampaşa", "Güngören", "Büyükçekmece", "Şişli", "Beykoz", "Silivri", "Beyoğlu","Bakırköy", "Beşiktaş", "Çatalca", "Şile", "Adalar",
]
# "Esenyurt", "Küçükçekmece", "Pendik","Ümraniye", "Bağcılar", "Bahçelievler", "Sultangazi", "Üsküdar","Maltepe", "Başakşehir", "Gaziosmanpaşa",
# "Kartal", "Sancaktepe", "Kadıköy", "Esenler", "Kağıthane", "Ataşehir", "Eyüpsultan","Avcılar", "Beylikdüzü", "Fatih", "Arnavutköy", "Sultanbeyli", "Sarıyer",
#     "Tuzla",

# Çok eleman alan, düzenli iş ilanı verme ihtimali yüksek sektörler.
# Excel'deki "Arama Sektörü" sütununa bu yazılan ifade düşer.
SEKTORLER = [
    "İlaç sanayi", "ilaç üretim", "ilaç imalat" #, "Kimya sanayi", "kimya üretim", "kimya imalat",
    #"özel hastane", "özel klinik", "estetik",
    #"sigorta şirketi", "sigorta acentesi",
    #"giyim mağazası", "mobilya mağazası", "mağaza", "market",
    #"turizm şirketi", "seyahat acentesi", "otel",
    #"çağrı merkezi", "güvenlik şirketi", "temizlik şirketi", "danışmanlık şirketi",
    #"nakliyat şirketi", "lojistik şirketi", "kargo", "inşaat şirketi"
    #"yazılım şirketi", "reklam ajansı", "mühendislik firması", "otomotiv bayi", "oto servis",
    #"kurs merkezi", "Eğitim Merkezi",
    #"tekstil fabrikası", "gıda üretim", "makine imalat", "fabrika",
]

# Bu kelimeleri içeren firma adı veya kategori kaydedilmez
HARIC_KELIMELER = ["eczane", "eczanesi", "pharmacy", "eczacı", "eczaci"]

CIKTI_DOSYASI = "isletmeler.xlsx"
HEADLESS = False            # True yaparsan tarayıcı görünmez çalışır
KAYDET_HER_N_KAYIT = 10     # Kaç yeni kayıtta bir Excel'e yazılsın
MAX_KAYDIRMA = 80           # Bir aramada en fazla kaç kez kaydırılsın
BEKLEME_MIN, BEKLEME_MAX = 1.2, 2.2   # İşletmeler arası rastgele bekleme (sn)
# ===========================================================

# Sektör: Google'ın verdiği kategori (ör. "Kimyasal Üreticisi")
# Arama Sektörü: aramada kullanılan ifade (ör. "kimya üretim")
SUTUNLAR = ["Firma Adı", "Telefon", "Adres", "Web Sitesi", "Sektör", "Arama Sektörü"]
LINK_DOSYASI = "gorulen_linkler.txt"  # devam edebilmek için (Excel'e girmez)


def tr_kucuk(s: str) -> str:
    """Türkçe İ/I sorununu çözerek küçük harfe çevirir."""
    return (s or "").replace("İ", "i").replace("I", "ı").lower()


def haric_mi(*metinler) -> bool:
    """Ad veya kategori yasaklı kelime içeriyorsa True döner."""
    for m in metinler:
        t = tr_kucuk(m)
        if any(k in t for k in HARIC_KELIMELER):
            return True
    return False


def telefon_anahtari(tel: str) -> str:
    """Mükerrer kontrolü için telefonu sadece rakama indirger (son 10 hane)."""
    rakam = re.sub(r"\D", "", tel or "")
    return rakam[-10:] if len(rakam) >= 10 else rakam


def excel_kaydet(kayitlar, gorulen_link):
    df = pd.DataFrame(kayitlar, columns=SUTUNLAR)
    try:
        df.to_excel(CIKTI_DOSYASI, index=False)
    except PermissionError:
        # Excel dosyası açık/kilitli: programı durdurma, yedek dosyaya yaz
        yedek = CIKTI_DOSYASI.replace(".xlsx", "_yedek.xlsx")
        try:
            df.to_excel(yedek, index=False)
            print(f"   ! '{CIKTI_DOSYASI}' açık olduğu için kaydedilemedi. "
                  f"Veriler '{yedek}' dosyasına yazıldı. Excel'i kapatırsan asıl dosyaya yazılır.")
        except PermissionError:
            print("   ! Excel dosyaları açık, kaydedilemedi. Veriler hafızada, bir sonraki kayıtta tekrar denenecek.")
    with open(LINK_DOSYASI, "w", encoding="utf-8") as f:
        f.write("\n".join(gorulen_link))


def cerez_kabul(page):
    """Google çerez/onay ekranı çıkarsa kabul eder."""
    for metin in ["Tümünü kabul et", "Accept all", "Kabul et"]:
        try:
            btn = page.get_by_role("button", name=metin)
            if btn.count() > 0:
                btn.first.click(timeout=3000)
                page.wait_for_timeout(1500)
                return
        except Exception:
            pass


def linkleri_topla(page, arama):
    """Arama sonuç listesini sonuna kadar kaydırıp işletme linklerini döndürür."""
    url = "https://www.google.com/maps/search/" + arama.replace(" ", "+") + "?hl=tr"
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    cerez_kabul(page)

    try:
        page.wait_for_selector('div[role="feed"], h1.DUwDvf', timeout=15000)
    except PWTimeout:
        print("   ! Sonuç yüklenmedi, atlanıyor.")
        return []

    # Arama doğrudan tek bir işletmeye gittiyse
    if page.locator('div[role="feed"]').count() == 0:
        return [page.url]

    feed = page.locator('div[role="feed"]')
    onceki, hareketsiz = 0, 0
    for _ in range(MAX_KAYDIRMA):
        feed.evaluate("el => el.scrollTo(0, el.scrollHeight)")
        page.wait_for_timeout(1500)
        sayi = page.locator('div[role="feed"] a.hfpxzc').count()

        try:
            metin = feed.inner_text(timeout=2000)
            if "Listenin sonuna ulaştınız" in metin or "reached the end of the list" in metin:
                break
        except Exception:
            pass

        if sayi == onceki:
            hareketsiz += 1
            if hareketsiz >= 4:
                break
        else:
            hareketsiz, onceki = 0, sayi

    linkler = page.locator('div[role="feed"] a.hfpxzc').evaluate_all(
        "els => els.map(e => e.href)"
    )
    # Sırayı koruyarak tekilleştir
    return list(dict.fromkeys(linkler))


def isletme_oku(page, link):
    """Bir işletme sayfasından ad, telefon, adres, web sitesi, kategori çeker."""
    page.goto(link, wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_selector("h1.DUwDvf", timeout=10000)
    except PWTimeout:
        return None

    ad = page.locator("h1.DUwDvf").first.inner_text().strip()

    telefon = ""
    tel_btn = page.locator('button[data-item-id^="phone:tel:"]')
    if tel_btn.count() > 0:
        item_id = tel_btn.first.get_attribute("data-item-id") or ""
        telefon = item_id.replace("phone:tel:", "").strip()
        if not telefon:
            telefon = tel_btn.first.inner_text().strip()

    adres = ""
    adres_btn = page.locator('button[data-item-id="address"]')
    if adres_btn.count() > 0:
        adres = (adres_btn.first.get_attribute("aria-label") or "").replace("Adres:", "").strip()

    web = ""
    web_a = page.locator('a[data-item-id="authority"]')
    if web_a.count() > 0:
        web = web_a.first.get_attribute("href") or ""

    # Google'ın verdiği kategori (işletme adının altındaki yazı, ör. "Kimyasal Üreticisi").
    # Ana seçici bulunamazsa yedek seçici denenir.
    kategori = ""
    for sec in ["button.DkEaL", 'button[jsaction*="category"]']:
        kat_btn = page.locator(sec)
        if kat_btn.count() > 0:
            kategori = kat_btn.first.inner_text().strip()
            if kategori:
                break

    return {"Firma Adı": ad, "Telefon": telefon, "Adres": adres,
            "Web Sitesi": web, "Kategori": kategori}


def main():
    kayitlar, gorulen_tel, gorulen_link = [], set(), set()

    # Önceki çalışmadan devam
    if os.path.exists(CIKTI_DOSYASI):
        try:
            eski = pd.read_excel(CIKTI_DOSYASI, dtype=str).fillna("")
            for s in SUTUNLAR:            # eski dosyada olmayan sütunları boş ekle
                if s not in eski.columns:
                    eski[s] = ""
            kayitlar = eski[SUTUNLAR].to_dict("records")
            gorulen_tel = {telefon_anahtari(k["Telefon"]) for k in kayitlar}
            if os.path.exists(LINK_DOSYASI):
                with open(LINK_DOSYASI, encoding="utf-8") as f:
                    gorulen_link = {l.strip() for l in f if l.strip()}
            print(f"Mevcut dosyadan {len(kayitlar)} kayıt yüklendi, devam ediliyor.")
        except Exception as e:
            print("Eski dosya okunamadı, sıfırdan başlanıyor:", e)

    # Her arama (arama ifadesi, sektör etiketi) çifti olarak tutulur
    if OTOMATIK_URET:
        aramalar = [(f"{ilce} {IL_ADI} {sek}", sek) for ilce in ILCELER for sek in SEKTORLER]
        print(f"Otomatik üretilen arama sayısı: {len(aramalar)}")
    else:
        aramalar = [(a, "") for a in ARAMALAR]

    yeni_sayac = 0
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = browser.new_context(locale="tr-TR", viewport={"width": 1280, "height": 900})
        liste_sayfasi = context.new_page()
        detay_sayfasi = context.new_page()

        try:
            for i, (arama, sektor) in enumerate(aramalar, 1):
                print(f"\n[{i}/{len(aramalar)}] Aranıyor: {arama}")
                try:
                    linkler = linkleri_topla(liste_sayfasi, arama)
                except Exception as e:
                    print("   ! Arama hatası:", e)
                    continue
                print(f"   {len(linkler)} işletme bulundu, detaylar okunuyor...")

                for j, link in enumerate(linkler, 1):
                    if link in gorulen_link:
                        continue
                    try:
                        veri = isletme_oku(detay_sayfasi, link)
                    except Exception as e:
                        print(f"   ! Okuma hatası ({j}): {e}")
                        continue
                    gorulen_link.add(link)

                    if not veri or not veri["Telefon"]:
                        continue  # telefon yoksa kesinlikle ekleme
                    if haric_mi(veri["Firma Adı"], veri["Kategori"]):
                        continue  # eczane vb. istenmeyenler
                    anahtar = telefon_anahtari(veri["Telefon"])
                    if not anahtar or anahtar in gorulen_tel:
                        continue  # mükerrer telefon

                    gorulen_tel.add(anahtar)
                    veri["Arama Sektörü"] = sektor
                    veri["Sektör"] = veri["Kategori"] or sektor  # Google kategorisi, yoksa arama ifadesi
                    kayitlar.append(veri)
                    yeni_sayac += 1
                    print(f"   + {veri['Firma Adı']} | {veri['Telefon']} | {veri['Sektör']}  (toplam: {len(kayitlar)})")

                    if yeni_sayac % KAYDET_HER_N_KAYIT == 0:
                        excel_kaydet(kayitlar, gorulen_link)

                    time.sleep(random.uniform(BEKLEME_MIN, BEKLEME_MAX))

                excel_kaydet(kayitlar, gorulen_link)  # her arama sonunda kaydet
        except KeyboardInterrupt:
            print("\nKullanıcı tarafından durduruldu, veriler kaydediliyor...")
        finally:
            excel_kaydet(kayitlar, gorulen_link)
            browser.close()

    print(f"\nBitti. Toplam {len(kayitlar)} kayıt -> {CIKTI_DOSYASI}")


if __name__ == "__main__":
    main()