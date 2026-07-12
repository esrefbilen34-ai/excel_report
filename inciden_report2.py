"""
PILOT: Talep + Sikayet raporlari aylik otomatik yenileme
================================================
Kapsam (su an): 8 blok, 4 sayfa
  - SencardTalep-BK sayfasi:    BİREYSEL TALEP (satir 1-7) + KURUMSAL TALEP (satir 33-39)  -> slayt 5
  - BupaTalep-BK sayfasi:       BUPA BİREYSEL TALEP (satir 1-7) + BUPA KURUMSAL TALEP (satir 28-34) -> slayt 6
  - SencardŞikayet-Bk sayfasi:  BİREYSEL ŞİKAYET (satir 1-7) + KURUMSAL ŞİKAYET (satir 30-36)
  - BupaŞikayetBK sayfasi:      BUPA BİREYSEL ŞİKAYET (satir 1-7) + BUPA KURUMSAL ŞİKAYET (satir 27-33)
Not: ŞİKAYET sorgulari, kullanicinin talimatiyla TALEP sorgularinin birebir ayni
     (subject/requesttype/policytype filtreleri degistirilmedi) - sadece hedef
     sayfa/satir/etiketler farkli. Sonuc "sure" degeri TALEP'te oldugu gibi
     saat cinsinden hesaplaniyor (*24), ancak SIKAYET sayfalarindaki etiket
     "Çözüm Süresi(Gün)" seklinde (gün) - bu ikisi arasindaki birim farki
     sorgulanmadi, gelen deger oldugu gibi yaziliyor.
Amac: bu pilot dogrulanip calisirsa, ayni desen kalan ham veri sayfalarina
      (2026_Şikayet, 2026_talep) ve kalan grafiklere kopyalanacak.

Bu script Windows'ta, PowerPoint kurulu bir makinede calismalidir (COM otomasyonu
grafik linklerini guncellemek icin PowerPoint'in kendisini gerektirir).

Gereken paketler:
    pip install oracledb pywin32 --break-system-packages   (Windows'ta --break-system-packages gerekmeyebilir)
    Not: openpyxl artik kullanilmiyor - Excel guncellemesi COM (gercek Excel) uzerinden yapiliyor,
    boylece workbook'taki cizim/sekil nesneleri (drawing.xml) bozulmuyor.

Kullanim (Windows Task Scheduler ile aylik, ayin ilk is gunu calisacak sekilde):
    python refresh_sencard_talep.py --ay HAZIRAN --yil 2026
"""

import argparse
import shutil
import sys
from pathlib import Path

import oracledb

# ---------------------------------------------------------------------------
# 1) AYARLAR - kendi ortamina gore doldur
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

# senCard bireysel talep sorgusu (case_report-MAYIS.xlsx / SencardTalep-BK sayfasi,
# R4:R37 hucrelerinden aynen alindi - degistirme, sadece dogrula)
BIREYSEL_SIKAYET_SQL = """
SELECT SUM(opened) acilan,
       SUM(closed) kapanan,
       SUM(closed * sure) / (SUM(closed) * 24) SURE
  FROM (SELECT a.cdate cdate, a.x OPENED, B.y CLOSED, B.sure
          FROM (SELECT trunc(createdate) cdate, COUNT(DISTINCT(requestid)) X
                  FROM abys.T_ASCREQUEST@qualitydblink
                 WHERE trunc(createdate) >= trunc(SYSDATE - 300)
                   AND subject in ('2', '4')
                   AND requesttype NOT IN
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   AND ISOUTBOUND NOT LIKE '%2%'
                   AND channelid NOT IN ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID = 1)
                 GROUP BY trunc(createdate)
                 ORDER BY trunc(createdate)) A,
               (SELECT trunc(solutiondate) cdate,
                       COUNT(DISTINCT(requestid)) Y,
                       round(AVG((solutiondate - createdate) * 24), 2) sure
                  FROM abys.T_ASCREQUEST@qualitydblink
                 WHERE subject in ('2', '4')
                   AND requesttype NOT IN
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   AND trunc(solutiondate) >= trunc(SYSDATE - 300)
                   AND ISOUTBOUND NOT LIKE '%2%'
                   AND channelid NOT IN ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID = 1)
                 GROUP BY trunc(solutiondate)) B
         WHERE a.cdate = b.cdate(+)
         ORDER BY A.CDATE ASC)
 WHERE last_day(cdate) = last_day(add_months(trunc(SYSDATE), -1))
"""

# senCard KURUMSAL talep sorgusu (ayni sayfa, R43:R76) - tek fark POLICYTYPEID filtresi
KURUMSAL_SIKAYET_SQL = """
SELECT SUM(opened) acilan,
       SUM(closed) kapanan,
       SUM(closed * sure) / (SUM(closed) * 24) SURE
  FROM (SELECT a.cdate cdate, a.x OPENED, B.y CLOSED, B.sure
          FROM (SELECT trunc(createdate) cdate, COUNT(DISTINCT(requestid)) X
                  FROM abys.T_ASCREQUEST@qualitydblink
                 WHERE trunc(createdate) >= trunc(SYSDATE - 300)
                   AND subject in ('2', '4')
                   AND requesttype NOT IN
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   AND ISOUTBOUND NOT LIKE '%2%'
                   AND channelid NOT IN ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID  in ('2', '3'))
                 GROUP BY trunc(createdate)
                 ORDER BY trunc(createdate)) A,
               (SELECT trunc(solutiondate) cdate,
                       COUNT(DISTINCT(requestid)) Y,
                       round(AVG((solutiondate - createdate) * 24), 2) sure
                  FROM abys.T_ASCREQUEST@qualitydblink
                 WHERE subject in ('2', '4')
                   AND requesttype NOT IN
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   AND trunc(solutiondate) >= trunc(SYSDATE - 300)
                   AND ISOUTBOUND NOT LIKE '%2%'
                   AND channelid NOT IN ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID  in ('2', '3'))
                 GROUP BY trunc(solutiondate)) B
         WHERE a.cdate = b.cdate(+)
         ORDER BY A.CDATE ASC)
 WHERE last_day(cdate) = last_day(add_months(trunc(SYSDATE), -1))
"""

# BUPA ACIBADEM bireysel talep sorgusu (BupaTalep-BK sayfasi, Q3:Q40)
BUPA_BIREYSEL_SIKAYET_SQL = """
SELECT SUM(opened) acilan,
       SUM(closed) kapanan,
       SUM(closed * sure) / (SUM(closed) * 24) SURE
  from (select a.cdate cdate, a.x OPENED, B.y CLOSED, B.sure
          from (select trunc(createdate) cdate, count(distinct(requestid)) X
                  from abys.T_ASCREQUEST@qualitydblink
                 where trunc(createdate) >= trunc(sysdate - 300)
                   and subject in ('2', '4')
                   and requesttype not in
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   and insurancecompanyid = '1'
                   and ISOUTBOUND not like '%2%'
                   and channelid not in ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID = 1)
                 group by trunc(createdate)
                 order by trunc(createdate)) A,
               (select trunc(solutiondate) cdate,
                       count(distinct(requestid)) Y,
                       round(avg((solutiondate - createdate) * 24), 2) sure
                  from abys.T_ASCREQUEST@qualitydblink
                 where subject in ('2', '4')
                   and requesttype not in
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   and trunc(solutiondate) >= trunc(sysdate - 300)
                   and insurancecompanyid = '1'
                   and ISOUTBOUND not like '%2%'
                   and channelid not in ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID = 1)
                 group by trunc(solutiondate)) B
         where a.cdate = b.cdate(+)
         ORDER BY A.CDATE ASC
        
        )
 WHERE last_day(cdate) = last_day(trunc(add_months(sysdate, -1)))
"""

# BUPA ACIBADEM kurumsal talep sorgusu (BupaTalep-BK sayfasi, Q45:Q82)
BUPA_KURUMSAL_SIKAYET_SQL = """
SELECT SUM(opened) acilan,
       SUM(closed) kapanan,
       SUM(closed * sure) / (SUM(closed) * 24) SURE
  from (select a.cdate cdate, a.x OPENED, B.y CLOSED, B.sure
          from (select trunc(createdate) cdate, count(distinct(requestid)) X
                  from abys.T_ASCREQUEST@qualitydblink
                 where trunc(createdate) >= trunc(sysdate - 300)
                   and subject in ('2', '4')
                   and requesttype not in
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   and insurancecompanyid = '1'
                   and ISOUTBOUND not like '%2%'
                   and channelid not in ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID  in ('2', '3'))
                 group by trunc(createdate)
                 order by trunc(createdate)) A,
               (select trunc(solutiondate) cdate,
                       count(distinct(requestid)) Y,
                       round(avg((solutiondate - createdate) * 24), 2) sure
                  from abys.T_ASCREQUEST@qualitydblink
                 where subject in ('2', '4')
                   and requesttype not in
                       ('7', '50', '51', '53', '57', '58', '60', '61')
                   and trunc(solutiondate) >= trunc(sysdate - 300)
                   and insurancecompanyid = '1'
                   and ISOUTBOUND not like '%2%'
                   and channelid not in ('20')
                   and policyid in (SELECT policyid
                                      FROM ABYS.T_POLICY@qualitydblink
                                     where POLICYTYPEID  in ('2', '3'))
                 group by trunc(solutiondate)) B
         where a.cdate = b.cdate(+)
         ORDER BY A.CDATE ASC
        
        )
 WHERE last_day(cdate) = last_day(trunc(add_months(sysdate, -1)))
"""


# ---------------------------------------------------------------------------
# 1b) ŞİKAYET SORGULARI - talimatla TALEP sorgularinin birebir ayni alindi
#     (sorgulanmadi, degistirilmedi)
# ---------------------------------------------------------------------------




def oracle_sorgusunu_calistir(sql: str):
    """Oracle'a baglan, verilen sorgunun gecen ay sonucunu (acilan, kapanan, sure) dondur."""
    with oracledb.connect(user=ORACLE_USER, password=ORACLE_PASSWORD, dsn=ORACLE_DSN) as conn:
        with conn.cursor() as cur:
            cur.execute(sql)
            row = cur.fetchone()
    if row is None:
        raise RuntimeError("Sorgu sonuc dondurmedi - gecen ay icin kapanmis kayit yok mu?")
    acilan, kapanan, sure = row
    return acilan, kapanan, sure


def excel_guncelle_toplu(xlsx_path: Path, ay: str, yil: str, guncellemeler: list):
    """
    TUM Excel yazma islemlerini TEK bir Excel COM oturumunda yapar ve TEK sefer kaydeder.
    openpyxl yerine gercek Microsoft Excel kullanilir, cunku openpyxl bu workbook'taki
    cizim/sekil nesnelerini (drawing1.xml, drawing2.xml) kaydederken bozuyordu
    ("bazi ogelerde sorun" hatasi). Excel'in kendisi dosyayi actigi/kaydettigi icin
    hicbir sey kaybolmaz.

    guncellemeler: [{"sayfa_adi", "acilan", "kapanan", "sure", "min_row", "max_row",
                      "blok_adi", "acilan_etiketi", "kapanan_etiketi", "sure_etiketi"}, ...]
    (etiketler icinde {yil} yer tutucusu olmali, ör. "Açılan Talep Sayısı {yil}")

    SADECE WINDOWS + Excel kurulu makinede calisir.
    """
    import win32com.client  # pywin32
    import pythoncom

    ay_col = AY_SIRASI.index(ay) + 2  # A sutunu etiket, B=OCAK ...

    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Open(str(xlsx_path))
    try:
        for g in guncellemeler:
            ws = wb.Sheets(g["sayfa_adi"])
            hedef_satirlar = {
                g["acilan_etiketi"].format(yil=yil): g["acilan"],
                g["kapanan_etiketi"].format(yil=yil): g["kapanan"],
                g["sure_etiketi"].format(yil=yil): g["sure"],
            }
            bulunanlar = set()
            for r in range(g["min_row"], g["max_row"] + 1):
                etiket = ws.Cells(r, 1).Value
                if etiket in hedef_satirlar:
                    ws.Cells(r, ay_col).Value = hedef_satirlar[etiket]
                    bulunanlar.add(etiket)

            eksik = set(hedef_satirlar) - bulunanlar
            if eksik:
                raise RuntimeError(
                    f"[{g['sayfa_adi']} / {g['blok_adi']}] satir {g['min_row']}-{g['max_row']} "
                    f"araliginda bulunamayan etiketler: {eksik}. {yil} icin yeni satir acilmasi "
                    f"gerekebilir (sablon MAYIS dosyasinda yoktu)."
                )
            print(f"[OK] {g['sayfa_adi']} / {g['blok_adi']}: acilan={g['acilan']}, "
                  f"kapanan={g['kapanan']}, sure={g['sure']}")

        wb.Save()
    finally:
        wb.Close(SaveChanges=True)
        excel.Quit()
        pythoncom.CoUninitialize()

    print(f"[OK] Excel kaydedildi (Excel COM ile - drawing/sekil kaybi olmadan): {xlsx_path}")


def pptx_linkini_guncelle_ve_yenile(pptx_path: Path, yeni_xlsx_path: Path):
    """
    PowerPoint COM otomasyonu ile grafik linkinin kaynak dosya yolunu yeni Excel'e
    cevirir ve 'Baglantilari Guncelle' islemini headless yapar.
    SADECE WINDOWS + PowerPoint kurulu makinede calisir.
    """
    import win32com.client  # pywin32
    import pythoncom

    pythoncom.CoInitialize()
    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
        app.Visible = True  # PowerPoint COM genelde Visible=False'u desteklemez
        presentation = app.Presentations.Open(str(pptx_path), WithWindow=False)

        guncellenen = 0
        for slide in presentation.Slides:
            for shape in slide.Shapes:
                # LinkFormat sadece harici linkli nesnelerde (Type=msoLinkedOLEObject) dolu olur
                try:
                    if shape.LinkFormat is not None:
                        shape.LinkFormat.SourceFullName = str(yeni_xlsx_path)
                        shape.LinkFormat.Update()
                        guncellenen += 1
                except Exception:
                    continue  # bu shape linkli degil, atla

        presentation.Save()
        presentation.Close()
        app.Quit()
        print(f"[OK] {guncellenen} linkli grafik/nesne guncellendi ve kaydedildi: {pptx_path}")
    finally:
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

    #shutil.copy(ONCEKI_AY_XLSX, yeni_xlsx)
    #shutil.copy(ONCEKI_AY_PPTX, yeni_pptx)

    if not yeni_xlsx.exists():
        shutil.copy(ONCEKI_AY_XLSX, yeni_xlsx)
        print(f"[BILGI] Yeni ay dosyasi olusturuldu: {yeni_xlsx}")
    else:
        print(f"[BILGI] Yeni ay dosyasi zaten var, uzerine yazilmiyor: {yeni_xlsx}")

    if not yeni_pptx.exists():
        shutil.copy(ONCEKI_AY_PPTX, yeni_pptx)
        print(f"[BILGI] Yeni ay PPT'si olusturuldu: {yeni_pptx}")
    else:
        print(f"[BILGI] Yeni ay PPT'si zaten var, uzerine yazilmiyor: {yeni_pptx}")

    print("[1/4] Oracle sorgulari calistiriliyor (Sencard + Bupa, bireysel + kurumsal, Talep + Şikayet)...")
    acilan_ssb, kapanan_ssb, sure_ssb = oracle_sorgusunu_calistir(BIREYSEL_SIKAYET_SQL)
    acilan_ssk, kapanan_ssk, sure_ssk = oracle_sorgusunu_calistir(KURUMSAL_SIKAYET_SQL)
    acilan_sbb, kapanan_sbb, sure_sbb = oracle_sorgusunu_calistir(BUPA_BIREYSEL_SIKAYET_SQL)
    acilan_sbk, kapanan_sbk, sure_sbk = oracle_sorgusunu_calistir(BUPA_KURUMSAL_SIKAYET_SQL)

    # --- DEBUG: Excel'e yazmadan once ham Oracle sonuclarini goster ---
    print(f"    [DEBUG] SENCARD ŞİKAYET  BIREYSEL -> acilan={acilan_ssb!r} kapanan={kapanan_ssb!r} sure={sure_ssb!r}")
    print(f"    [DEBUG] SENCARD ŞİKAYET  KURUMSAL -> acilan={acilan_ssk!r} kapanan={kapanan_ssk!r} sure={sure_ssk!r}")
    print(f"    [DEBUG] BUPA    ŞİKAYET  BIREYSEL -> acilan={acilan_sbb!r} kapanan={kapanan_sbb!r} sure={sure_sbb!r}")
    print(f"    [DEBUG] BUPA    ŞİKAYET  KURUMSAL -> acilan={acilan_sbk!r} kapanan={kapanan_sbk!r} sure={sure_sbk!r}")
    if sure_sbb == sure_ssk or sure_sbb == sure_sbk:
        print("    [DEBUG] UYARI: TALEP bireysel/kurumsal 'sure' sonuclarindan bazilari birebir ayni! "
              "Bu asamada ayniysa sorun Oracle sorgusunda/ortaminda, script'te degil.")
    # --- DEBUG SONU ---

    print("[2/4] Excel guncelleniyor (Excel COM ile, tek oturumda)...")
    guncellemeler = [
         # --- ŞİKAYET sayfalari (yeni) ---
        dict(sayfa_adi="SencardŞikayet-Bk", acilan=acilan_ssb, kapanan=kapanan_ssb, sure=sure_ssb,
             min_row=1, max_row=7, blok_adi="BİREYSEL ŞİKAYET",
             acilan_etiketi="Açılan Şikayet Sayısı {yil}", kapanan_etiketi="Kapanan Şikayet Sayısı {yil}",
             sure_etiketi="Çözüm Süresi(Gün) {yil}"),
        dict(sayfa_adi="SencardŞikayet-Bk", acilan=acilan_ssk, kapanan=kapanan_ssk, sure=sure_ssk,
             min_row=30, max_row=36, blok_adi="KURUMSAL ŞİKAYET",
             acilan_etiketi="Açılan Şikayet Sayısı {yil}", kapanan_etiketi="Kapanan Şikayet Sayısı {yil}",
             sure_etiketi="Çözüm Süresi(Gün) {yil}"),
        dict(sayfa_adi="BupaŞikayetBK", acilan=acilan_sbb, kapanan=kapanan_sbb, sure=sure_sbb,
             min_row=1, max_row=7, blok_adi="BUPA BİREYSEL ŞİKAYET",
             acilan_etiketi="Açılan Şikayet Sayısı {yil}", kapanan_etiketi="Kapanan Şikayet Sayısı {yil}",
             sure_etiketi="Çözüm Süresi (Gün) {yil}"),
        dict(sayfa_adi="BupaŞikayetBK", acilan=acilan_sbk, kapanan=kapanan_sbk, sure=sure_sbk,
             min_row=27, max_row=33, blok_adi="BUPA KURUMSAL ŞİKAYET",
             acilan_etiketi="Açılan Şikayet Sayısı {yil}", kapanan_etiketi="Kapanan Şikayet Sayısı {yil}",
             sure_etiketi="Çözüm Süresi (Gün) {yil}"),
    ]
    excel_guncelle_toplu(yeni_xlsx, args.ay, args.yil, guncellemeler)

    print("[3/4] PowerPoint grafik linki yenileniyor...")
    pptx_linkini_guncelle_ve_yenile(yeni_pptx, yeni_xlsx)

    print(f"[4/4] Tamamlandi: {yeni_pptx}")


if __name__ == "__main__":
    main()
