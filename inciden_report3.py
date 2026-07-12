"""
PLANID_BAZLI: Plan bazlı Top-10 şikayet tablosu - aylik otomatik yenileme
================================================
Diger scriptlerden (Sencard/Bupa Talep/Sikayet) FARKLI bir desen:
  - Tek bir toplam deger degil, HER AY DEGISEN bir SIRALAMA (Top 10 plan + DIGER satiri)
    yazildigi icin yeni ay geldiginde eski satirlar TAMAMEN silinip yenisi yazilir
    (satir EKLEME degil, DEGISTIRME).
  - PPT tarafinda bu veri harici link DEGIL, Excel araliginin RESIM (EMF) olarak
    yapistirildigi bir gorsel (slayt 17, "Resim 6" adli buyuk sekil). Bu yuzden
    PPT guncellemesi de "Excel'de araligi resim olarak kopyala -> eski resmi sil ->
    yenisini yapistir -> eski boyut/konuma sabitle" seklinde calisir.

Bu script ONCEKI scriptlerle (inciden_report1.py, inciden_report2.py) AYNI ay
klasorune yazar; --ay/--yil ayni verilirse ayni yeni_xlsx/yeni_pptx dosyalarini
kullanir (dosyalar zaten varsa yeniden kopyalamaz, digerlerinin isini bozmaz).

Gereken paketler: pip install oracledb pywin32 --break-system-packages
SADECE WINDOWS + Excel/PowerPoint kurulu makinede calisir.
"""

import argparse
import shutil
from pathlib import Path

import oracledb

# ---------------------------------------------------------------------------
# 1) AYARLAR - diger scriptlerinle AYNI degerleri kullan
# ---------------------------------------------------------------------------

ORACLE_DSN = "basdwh-scan.bupaacibadem.com.tr:1521/AHSBIPRD"          # TODO: gercek DSN
ORACLE_USER = "QUALITY"                    # TODO
ORACLE_PASSWORD = "qua49db_54"                            # TODO: env var'dan oku, koda yazma

# Rapor klasor yapisi PPT'deki harici link ile ayni desende olmali:
#   ...\ŞikayetRaporu\2026 YILI\<AY>\case_report-<AY>.xlsx
RAPOR_KOK_KLASORU = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu")
ONCEKI_AY_XLSX = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu\case_report-MAYIS.xlsx")   # TODO: bir onceki ayin dosyasi (sablon olarak kopyalanacak)
ONCEKI_AY_PPTX = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu\HPY_MAYIS2026.pptx")

AY_SIRASI = ["OCAK", "ŞUBAT", "MART", "NİSAN", "MAYIS", "HAZİRAN",
             "TEMMUZ", "AĞUSTOS", "EYLÜL", "EKİM", "KASIM", "ARALIK"]

# Slayt 17'deki tablo resminin sayfa numarasi (1-index, COM Slides(N))
HEDEF_SLAYT_NO = 17
# Excel'de resim olarak kopyalanacak aralik (baslik satiri + 11 veri satiri + toplam satiri)
KOPYALANACAK_ARALIK = "A1:C13"

# PLANID_BAZLI Top-10 plan bazli sikayet sorgusu (sayfanin E sutunundan aynen alindi)
PLANID_BAZLI_SQL = """
WITH main AS
 (SELECT b.PLANNAME, c.PRODUCTNAME, SUM(a.x) adet
    FROM (SELECT a.cdate, b.PLANID, SUM(a.x) x
            FROM (SELECT trunc(CREATEDATE) cdate,
                         COUNT(REQUESTID) x,
                         customerid,
                         policyid
                    FROM abys.t_ascrequest@qualitydblink
                   WHERE requesttype NOT IN
                         ('7', '50', '51', '53', '57', '58', '60', '61')
                     AND subject IN ('2', '4')
                     AND ISOUTBOUND NOT LIKE '%2%'
                     AND channelid NOT IN ('20')
                     AND last_day(trunc(CREATEDATE)) =
                         last_day(add_months(trunc(SYSDATE), -1))
                   GROUP BY trunc(CREATEDATE), customerid, policyid) A
            JOIN abys.t_policyperson@qualitydblink B
              ON a.customerid = b.personid(+)
             AND a.policyid = b.policyid(+)
           GROUP BY a.cdate, b.PLANID) A
    LEFT JOIN abys.t_plan@qualitydblink B
      ON a.PLANID = b.PLANID
    LEFT JOIN abys.t_product@qualitydblink C
      ON b.PRODUCTID = c.PRODUCTID
   GROUP BY b.PLANNAME, c.PRODUCTNAME
   ORDER BY SUM(a.x) DESC)
SELECT PLANNAME, PRODUCTNAME, adet
  FROM main
 WHERE ROWNUM < 11
   AND PLANNAME IS NOT NULL
UNION ALL
SELECT 'DİĞER',
       NULL,
       (SELECT SUM(adet) FROM main) -
       (SELECT SUM(adet)
          FROM main
         WHERE ROWNUM < 11
           AND PLANNAME IS NOT NULL)
  FROM dual
"""


def oracle_sorgusunu_calistir():
    """Top-10 plan + DİĞER satırlarını (liste halinde) döndürür."""
    with oracledb.connect(user=ORACLE_USER, password=ORACLE_PASSWORD, dsn=ORACLE_DSN) as conn:
        with conn.cursor() as cur:
            cur.execute(PLANID_BAZLI_SQL)
            rows = cur.fetchall()
    if not rows:
        raise RuntimeError("PLANID_BAZLI sorgusu sonuc dondurmedi.")
    return rows  # [(plan_adi, urun_adi, adet), ...]


def excel_ve_pptx_guncelle(yeni_xlsx: Path, yeni_pptx: Path, rows: list):
    """
    Tek bir Excel + PowerPoint COM oturumunda:
      1) PLANID_BAZLI!A2:C12 satirlarini SIFIRDAN yazar (eskisini siler, yenisini yazar)
      2) A1:C13 araligini resim olarak kopyalar
      3) PPT'deki eski tablo resmini (slayt 17, buyuk 'Resim' sekli) siler,
         yenisini ayni konum/boyutta yapistirir
    """
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    ppt = None
    try:
        wb = excel.Workbooks.Open(str(yeni_xlsx))
        ws = wb.Sheets("PLANID_BAZLI")

        # --- 1) eski Top-10 satirlarini temizle (max 20 satir pay birak) ve yenisini yaz ---
        ws.Range("A2:C21").ClearContents()
        for i, (plan_adi, urun_adi, adet) in enumerate(rows):
            r = 2 + i
            ws.Cells(r, 1).Value = plan_adi
            ws.Cells(r, 2).Value = urun_adi
            ws.Cells(r, 3).Value = adet
        print(f"[OK] PLANID_BAZLI!A2:C{1 + len(rows)} yazildi ({len(rows)} satir).")

        wb.Save()

        # --- 2) araligi resim olarak kopyala ---
        rng = ws.Range(KOPYALANACAK_ARALIK)
        rng.CopyPicture(Appearance=1, Format=-4147)  # xlScreen, xlPicture (vektorel/EMF kalitesi)

        # --- 3) PowerPoint'te eski resmi sil, yenisini yapistir ---
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        ppt.Visible = True
        presentation = ppt.Presentations.Open(str(yeni_pptx), WithWindow=False)
        slide = presentation.Slides(HEDEF_SLAYT_NO)

        eski_sekil = None
        for shape in slide.Shapes:
            # tablo resmi buyuk (genislik > 400pt), logo kucuk (~220pt) - boyuta gore ayirt et
            if shape.Type == 13 and shape.Width > 400:  # msoPicture = 13
                eski_sekil = shape
                break

        if eski_sekil is None:
            raise RuntimeError(f"Slayt {HEDEF_SLAYT_NO} uzerinde beklenen buyuk tablo resmi bulunamadi. "
                                f"Sekil isimlerini/boyutlarini kontrol et.")

        eski_left, eski_top = eski_sekil.Left, eski_sekil.Top
        eski_width, eski_height = eski_sekil.Width, eski_sekil.Height
        eski_sekil.Delete()

        yeni_sekil = slide.Shapes.Paste()
        yeni_sekil.Left = eski_left
        yeni_sekil.Top = eski_top
        yeni_sekil.Width = eski_width
        yeni_sekil.Height = eski_height

        presentation.Save()
        presentation.Close()
        print(f"[OK] Slayt {HEDEF_SLAYT_NO} tablo resmi yenilendi ve kaydedildi: {yeni_pptx}")

        wb.Close(SaveChanges=True)
    finally:
        excel.Quit()
        if ppt is not None:
            ppt.Quit()
        pythoncom.CoUninitialize()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--ay", required=True, choices=AY_SIRASI)
    parser.add_argument("--yil", required=True)
    args = parser.parse_args()

    yeni_klasor = RAPOR_KOK_KLASORU / f"{args.yil} YILI" / args.ay
    yeni_klasor.mkdir(parents=True, exist_ok=True)

    yeni_xlsx = yeni_klasor / f"case_report-{args.ay}.xlsx"
    yeni_pptx = yeni_klasor / f"HPY_-_Talep_ve_Şikayet_Yönetimi_Raporu_-_{args.ay}{args.yil}.pptx"

    # digerleriyle AYNI kural: dosyalar zaten varsa yeniden kopyalama (birbirinin isini bozma)
    if not yeni_xlsx.exists():
        shutil.copy(ONCEKI_AY_XLSX, yeni_xlsx)
        print(f"[BILGI] Yeni ay dosyasi olusturuldu: {yeni_xlsx}")
    if not yeni_pptx.exists():
        shutil.copy(ONCEKI_AY_PPTX, yeni_pptx)
        print(f"[BILGI] Yeni ay PPT'si olusturuldu: {yeni_pptx}")

    print("[1/2] Oracle sorgusu calistiriliyor (PLANID_BAZLI top-10)...")
    rows = oracle_sorgusunu_calistir()
    for plan_adi, urun_adi, adet in rows:
        print(f"    [DEBUG] {plan_adi!r:45} {urun_adi!r:55} {adet}")

    print("[2/2] Excel + PowerPoint guncelleniyor...")
    excel_ve_pptx_guncelle(yeni_xlsx, yeni_pptx, rows)


if __name__ == "__main__":
    main()
