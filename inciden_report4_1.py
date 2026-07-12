"""
hdı_2.seviye: HDI 2. seviye sikayet cozum suresi - aylik gunluk satir ekleme
================================================
Diger scriptlerden FARKLI bir desen: tek toplam deger degil, GECEN AYIN HER
GUNU icin ayri bir satir yazilir, altina da 3 satirlik ozet formul blogu
(toplam -> agirlikli ort. saat -> /24 ile GUNE cevirme) eklenir. Sonraki ayin
verisi baslamadan once 5 satir bosluk birakilir (sayfadaki mevcut Mart/Nisan/
Mayis bloklariyla dogrulandi).

SADECE EXCEL guncellenir, PPT'ye DOKUNULMAZ (kullanici talebi).

Gereken paketler: pip install oracledb pywin32 --break-system-packages
SADECE WINDOWS + Excel kurulu makinede calisir.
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

RAPOR_KOK_KLASORU = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu")
ONCEKI_AY_XLSX = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu\case_report-MAYIS.xlsx")   # TODO: diger scriptlerinle AYNI

AY_SIRASI = ["OCAK", "ŞUBAT", "MART", "NİSAN", "MAYIS", "HAZİRAN",
             "TEMMUZ", "AĞUSTOS", "EYLÜL", "EKİM", "KASIM", "ARALIK"]

BOS_SATIR_SAYISI = 5  # bloklar arasi bosluk (sayfadaki mevcut duzenle dogrulandi)

# hdı_2.seviye gunluk sorgusu (sayfanin M1733:M1763 hucrelerinden aynen alindi)
HDI_2SEVIYE_SQL = """
SELECT * from (
SELECT A.solutiondate CDATE, sum(B.CTIME)/sum(ccount) ort_sure, sum(ccount) adet
 FROM
(select A.solutiondate solutiondate,A.JIRAKEY,sum(a.x)ccount,sum(a.y)sure from
(select trunc(solutiondate)solutiondate,sendtodepartment,JIRAKEY,count(distinct(requestid))x,sum(((solutiondate-createdate)))y
from
(select a.*,b.subject,b.requesttype,b.insurancecompanyid,b.isoutbound,b.channelid from abys.T_ASCWORKREQUEST@qualitydblink a, abys.T_ASCREQUEST@qualitydblink b
where a.requestid=b.requestid)
 where  trunc(solutiondate)>=TRUNC(SYSDATE-300) AND trunc(solutiondate)<TRUNC(SYSDATE-1)
 and subject='2' and requesttype not in  ('7','50','51','53','57','58','60','61') and insurancecompanyid='154'  and ISOUTBOUND not like '%2%' and channelid not in('20')
group by  trunc(solutiondate),sendtodepartment,JIRAKEY)A,
(select departmentid,departmentdesc from abys.T_ASCREQUESTSENDTODEPARTMENT@qualitydblink)B
where a.sendtodepartment=b.departmentid(+)
group by   A.solutiondate,A.JIRAKEY)a,
(select TRUNC(RESOLUTIONDATE) CDATE ,ISSUE_KEY,SUM(CTIME)CTIME FROM (
SELECT a.*,B.UNITE_ADI FROM
(SELECT 'MIM' || '-' || I.ISSUE_KEY ISSUE_KEY,H.CALLER,(H.STATUS_FINISH_DATE-H.STATUS_START_DATE)*24 CTIME,I.RESOLUTIONDATE FROM
(SELECT ID,WORKFLOW_ID,ISSUENUM ISSUE_KEY,PROJECT,CREATED,SUMMARY,REPORTER,ASSIGNEE,RESOLUTIONDATE,RESOLUTION from  JIRA.JIRAISSUE@QUALITYDBLINK where project='10103' AND RESOLUTION='10000'
AND TRUNC(RESOLUTIONDATE)>=TRUNC(SYSDATE-300) AND TRUNC(RESOLUTIONDATE)<TRUNC(SYSDATE-1)
)I,
(select ENTRY_ID,CALLER,START_DATE STATUS_START_DATE,FINISH_DATE STATUS_FINISH_DATE FROM JIRA.OS_HISTORYSTEP@QUALITYDBLINK)H
WHERE I.WORKFLOW_ID = H.ENTRY_ID)A,
(select * FROM V_DEPARTMENT)B
WHERE A.CALLER=B.ACTIVE_DIRECTORY(+) and UNITE_ADI NOT IN 'senCard Hizmet Merkezi'
)
GROUP BY TRUNC(RESOLUTIONDATE),ISSUE_KEY
)b
WHERE A.JIRAKEY=B.ISSUE_KEY(+) AND A.solutiondate=B.CDATE(+)
GROUP BY A.solutiondate
) WHERE last_day(cdate) = last_day(trunc(add_months(sysdate,-1)))
ORDER BY cdate
"""


def oracle_sorgusunu_calistir():
    """Gecen ayin GUNLUK (cdate, ort_sure_saat, adet) satirlarini dondurur."""
    with oracledb.connect(user=ORACLE_USER, password=ORACLE_PASSWORD, dsn=ORACLE_DSN) as conn:
        with conn.cursor() as cur:
            cur.execute(HDI_2SEVIYE_SQL)
            rows = cur.fetchall()
    if not rows:
        raise RuntimeError("hdı_2.seviye sorgusu sonuc dondurmedi - gecen ay icin kayit yok mu?")
    return rows  # [(cdate, ort_sure_saat, adet), ...]


def excel_guncelle(xlsx_path: Path, rows: list):
    """Sayfanin gercek son satirini bulur, 5 satir bosluk sonrasi yeni ayin
    gunluk satirlarini + 3 satirlik ozet formul blogunu ekler. SADECE bu sayfaya
    dokunur, PPT'ye hic dokunmaz."""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path))
        ws = wb.Sheets("hdı_2.seviye")

        # Gercek son dolu satiri bul (A-E sutunlarinin en alttakini al, cunku
        # ozet satirlarinda A bos olabilir, veri satirlarinda E bos olabilir)
        xlUp = -4162
        son_satir = 0
        for col in range(1, 6):
            r = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
            son_satir = max(son_satir, r)

        veri_baslangic = son_satir + BOS_SATIR_SAYISI + 1
        print(f"[BILGI] Sayfadaki son dolu satir: {son_satir}. "
              f"Yeni ay verisi satir {veri_baslangic}'den baslayacak.")

        for i, (cdate, ort_sure, adet) in enumerate(rows):
            r = veri_baslangic + i
            ws.Cells(r, 1).Value = cdate
            ws.Cells(r, 2).Value = ort_sure
            ws.Cells(r, 3).Value = adet
            ws.Cells(r, 4).Formula = f"=B{r}*C{r}"

        veri_bitis = veri_baslangic + len(rows) - 1
        ozet1, ozet2, ozet3 = veri_bitis + 1, veri_bitis + 2, veri_bitis + 3

        ws.Cells(ozet1, 2).Formula = f"=SUM(B{veri_baslangic}:B{veri_bitis})"
        ws.Cells(ozet1, 3).Formula = f"=SUM(C{veri_baslangic}:C{veri_bitis})"
        ws.Cells(ozet1, 4).Formula = f"=SUM(D{veri_baslangic}:D{veri_bitis})"
        ws.Cells(ozet2, 4).Formula = f"=D{ozet1}/C{ozet1}"
        ws.Cells(ozet3, 4).Formula = f"=D{ozet2}/24"

        wb.Save()
        wb.Close(SaveChanges=True)

        print(f"[OK] {len(rows)} günlük satır eklendi (satır {veri_baslangic}-{veri_bitis}).")
        print(f"[OK] Özet blok: satır {ozet1}-{ozet3} (D{ozet3} = aylık ort. çözüm süresi GÜN cinsinden).")
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--ay", required=True, choices=AY_SIRASI)
    parser.add_argument("--yil", required=True)
    args = parser.parse_args()

    yeni_klasor = RAPOR_KOK_KLASORU / f"{args.yil} YILI" / args.ay
    yeni_klasor.mkdir(parents=True, exist_ok=True)
    yeni_xlsx = yeni_klasor / f"case_report-{args.ay}.xlsx"

    # digerleriyle AYNI kural: dosya zaten varsa yeniden kopyalama
    if not yeni_xlsx.exists():
        shutil.copy(ONCEKI_AY_XLSX, yeni_xlsx)
        print(f"[BILGI] Yeni ay dosyasi olusturuldu: {yeni_xlsx}")

    print("[1/2] Oracle sorgusu calistiriliyor (hdı_2.seviye, günlük kırılım)...")
    rows = oracle_sorgusunu_calistir()
    for cdate, ort_sure, adet in rows:
        print(f"    [DEBUG] {cdate} -> ort_sure(saat)={ort_sure!r} adet={adet!r}")

    print("[2/2] Excel güncelleniyor (SADECE Excel, PPT'ye dokunulmuyor)...")
    excel_guncelle(yeni_xlsx, rows)


if __name__ == "__main__":
    main()
