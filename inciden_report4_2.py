"""
2. seviye kirilim sayfalari: gunluk satir + ozet blok ekleme (HDI + Bupa)
================================================
Iki sayfa, ayni desen, farkli sutun duzeni:
  - hdı_2.seviye:            A=CDATE, B=ort_sure(saat), C=adet,        D=B*C (agirlikli)
  - bupa_2. seivyekırılım:   A=CDATE, B=X(acilan),      C=Y(kapanan), D=GRUPLAR(ort.sure saat), E=C*D (agirlikli)

Her ikisinde de: veri satirlarinin hemen altinda (bosluksuz) 3 satirlik ozet
blogu var (toplam -> agirlikli ort. SAAT -> /24 ile GUNE cevirme), sonraki
ayin verisi baslamadan once 5 satir bosluk birakiliyor.

SADECE EXCEL guncellenir, PPT'ye DOKUNULMAZ.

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

RAPOR_KOK_KLASORU = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu")         # TODO: diger scriptlerinle AYNI klasor
ONCEKI_AY_XLSX = Path(r"C:\Users\esref.bilen\Desktop\ŞikayetRaporu\case_report-MAYIS.xlsx")   # TODO: diger scriptlerinle AYNI

AY_SIRASI = ["OCAK", "ŞUBAT", "MART", "NİSAN", "MAYIS", "HAZİRAN",
             "TEMMUZ", "AĞUSTOS", "EYLÜL", "EKİM", "KASIM", "ARALIK"]

BOS_SATIR_SAYISI = 5  # bloklar arasi bosluk (her iki sayfada da dogrulandi)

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

BUPA_2SEVIYE_SQL = """
SELECT * from (
SELECT A.CDATE,A.X,A.Y,round(B.gruplar,2)gruplar FROM
(select a.createdate CDATE,a.x x,b.y Y from
(select trunc(createdate)createdate,count(distinct(requestid))x from
(select a.*,b.subject,b.requesttype,b.insurancecompanyid,b.isoutbound,b.channelid from abys.T_ASCWORKREQUEST@qualitydblink a, abys.T_ASCREQUEST@qualitydblink b
where a.requestid=b.requestid )
where  trunc(createdate)>=trunc(sysdate-300) and trunc(createdate)<trunc(sysdate-1)  and subject in ('2', '4') and  requesttype not in ('7','50','51','53','57','58','60','61') and insurancecompanyid='1'  and ISOUTBOUND not like '%2%'
and channelid not in('20')
group by trunc(createdate))A,
(select trunc(solutiondate)solutiondate,count(distinct(requestid))y from
(select a.*,b.subject,b.requesttype,b.insurancecompanyid,b.isoutbound,b.channelid  from abys.T_ASCWORKREQUEST@qualitydblink a, abys.T_ASCREQUEST@qualitydblink b
where a.requestid=b.requestid  and b.SOLUTIONDATE is not null )
where  trunc(solutiondate)>=trunc(sysdate-300) and  trunc(solutiondate)<trunc(sysdate-1)  and subject in ('2', '4') and  requesttype not in ('7','50','51','53','57','58','60','61') and insurancecompanyid='1' and ISOUTBOUND not like '%2%'
and channelid not in('20')
group by trunc(solutiondate))B
where a.createdate=b.solutiondate(+))a,
(SELECT A.solutiondate CDATE,sum(B.CTIME)/sum(ccount)  gruplar
 FROM
(select A.solutiondate solutiondate,A.JIRAKEY,sum(a.x)ccount,sum(a.y)sure from
(select trunc(solutiondate)solutiondate,sendtodepartment,JIRAKEY,count(distinct(requestid))x,sum(((solutiondate-createdate)))y
from
(select a.*,b.subject,b.requesttype,b.insurancecompanyid,b.isoutbound,b.channelid  from abys.T_ASCWORKREQUEST@qualitydblink a, abys.T_ASCREQUEST@qualitydblink b
where a.requestid=b.requestid and b.SOLUTIONDATE is not null )
 where  trunc(solutiondate)>=TRUNC(SYSDATE-300) AND trunc(solutiondate)<TRUNC(SYSDATE-1)
 and subject in ('2', '4') and requesttype not in ('7','50','51','53','57','58','60','61') and insurancecompanyid='1'  and ISOUTBOUND not like '%2%'and channelid not in('20')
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
)b
WHERE A.CDATE=B.CDATE(+)
ORDER BY A.CDATE ASC
) WHERE last_day(cdate) = last_day(trunc(add_months(sysdate,-1)))
"""

# Her sayfa icin: sql, ham veri sutun sayisi (CDATE haric), agirlikli sutun +
# formulu, ve ozet blogu icin kullanilacak sutunlar.
SAYFA_KONFIGLERI = [
    dict(
        sayfa_adi="hdı_2.seviye",
        sql=HDI_2SEVIYE_SQL,
        ham_sutun_sayisi=3,              # A=CDATE, B, C (D agirlikli, formulle)
        agirlik_sutunu=4,                # D
        agirlik_formula=lambda r: f"=B{r}*C{r}",
        toplam_sutunlari=[2, 3, 4],       # B, C, D toplanacak
        oran_sutunu=4,                    # D/C -> D
        oran_bolen_sutunu=3,              # C
    ),
    dict(
        sayfa_adi="bupa_2. seivyekırılım",
        sql=BUPA_2SEVIYE_SQL,
        ham_sutun_sayisi=4,              # A=CDATE, B, C, D (E agirlikli, formulle)
        agirlik_sutunu=5,                # E
        agirlik_formula=lambda r: f"=C{r}*D{r}",
        toplam_sutunlari=[2, 3, 4, 5],     # B, C, D, E toplanacak
        oran_sutunu=5,                    # E/C -> E
        oran_bolen_sutunu=3,              # C
    ),
]


def sutun_harfi(n: int) -> str:
    """1->A, 2->B, ... basit sutun index -> harf donusumu (26'ya kadar yeterli)."""
    return chr(64 + n)


def oracle_sorgusunu_calistir(sql: str):
    """Gecen ayin GUNLUK satirlarini (tuple listesi) dondurur."""
    with oracledb.connect(user=ORACLE_USER, password=ORACLE_PASSWORD, dsn=ORACLE_DSN) as conn:
        with conn.cursor() as cur:
            cur.execute(sql)
            rows = cur.fetchall()
    if not rows:
        raise RuntimeError("Sorgu sonuc dondurmedi - gecen ay icin kayit yok mu?")
    return rows


def sayfa_guncelle(ws, konfig: dict, rows: list):
    """Bir sayfanin gercek son satirini bulur, 5 satir bosluk sonrasi yeni ayin
    gunluk satirlarini + 3 satirlik ozet formul blogunu ekler."""
    xlUp = -4162
    son_satir = 0
    toplam_sutun_sayisi = konfig["ham_sutun_sayisi"] + 1  # +1 agirlik sutunu
    for col in range(1, toplam_sutun_sayisi + 1):
        r = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
        son_satir = max(son_satir, r)

    veri_baslangic = son_satir + BOS_SATIR_SAYISI + 1
    print(f"    [BILGI] {konfig['sayfa_adi']}: son dolu satir {son_satir}, "
          f"yeni veri satir {veri_baslangic}'den baslayacak.")

    for i, satir in enumerate(rows):
        r = veri_baslangic + i
        for j, deger in enumerate(satir):
            ws.Cells(r, 1 + j).Value = deger
        ws.Cells(r, konfig["agirlik_sutunu"]).Formula = konfig["agirlik_formula"](r)

    veri_bitis = veri_baslangic + len(rows) - 1
    ozet1, ozet2, ozet3 = veri_bitis + 1, veri_bitis + 2, veri_bitis + 3

    for col in konfig["toplam_sutunlari"]:
        harf = sutun_harfi(col)
        ws.Cells(ozet1, col).Formula = f"=SUM({harf}{veri_baslangic}:{harf}{veri_bitis})"

    oran_harf = sutun_harfi(konfig["oran_sutunu"])
    bolen_harf = sutun_harfi(konfig["oran_bolen_sutunu"])
    ws.Cells(ozet2, konfig["oran_sutunu"]).Formula = f"={oran_harf}{ozet1}/{bolen_harf}{ozet1}"
    ws.Cells(ozet3, konfig["oran_sutunu"]).Formula = f"={oran_harf}{ozet2}/24"

    print(f"    [OK] {konfig['sayfa_adi']}: {len(rows)} günlük satır (satır {veri_baslangic}-{veri_bitis}), "
          f"özet satır {ozet1}-{ozet3}.")


def excel_guncelle_tumunu(xlsx_path: Path, sorgu_sonuclari: dict):
    """Tek Excel COM oturumunda TUM sayfalari guncelleyip TEK sefer kaydeder."""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(xlsx_path))
        for konfig in SAYFA_KONFIGLERI:
            ws = wb.Sheets(konfig["sayfa_adi"])
            rows = sorgu_sonuclari[konfig["sayfa_adi"]]
            sayfa_guncelle(ws, konfig, rows)
        wb.Save()
        wb.Close(SaveChanges=True)
        print(f"[OK] Excel kaydedildi: {xlsx_path}")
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

    if not yeni_xlsx.exists():
        shutil.copy(ONCEKI_AY_XLSX, yeni_xlsx)
        print(f"[BILGI] Yeni ay dosyasi olusturuldu: {yeni_xlsx}")

    print("[1/2] Oracle sorgulari calistiriliyor (hdı_2.seviye + bupa_2.seviyekırılım)...")
    sorgu_sonuclari = {}
    for konfig in SAYFA_KONFIGLERI:
        rows = oracle_sorgusunu_calistir(konfig["sql"])
        sorgu_sonuclari[konfig["sayfa_adi"]] = rows
        print(f"    [DEBUG] {konfig['sayfa_adi']}: {len(rows)} günlük satır çekildi.")
        for satir in rows[:3]:
            print(f"        {satir}")
        if len(rows) > 3:
            print(f"        ... (+{len(rows) - 3} satır daha)")

    print("[2/2] Excel güncelleniyor (SADECE Excel, PPT'ye dokunulmuyor)...")
    excel_guncelle_tumunu(yeni_xlsx, sorgu_sonuclari)


if __name__ == "__main__":
    main()
