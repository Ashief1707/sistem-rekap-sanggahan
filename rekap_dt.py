# ===== Konverter Laporan DT Harian -> REKAP DT =====
import io, re, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as COL

# Urutan blok (FRX, DUR, %) di REKAP DT, mulai kolom R.
# Tiap entri: (judul di REKAP DT, nama blok di sheet atm, nama blok di sheet ats)
BLOK = [
    ("UP",                  "UH",                  "UP"),
    ("KOM",                 "KOM",                 "KOM"),
    ("HW",                  "HW",                  "HW"),
    ("LL",                  "LL",                  "LL"),
    ("Total",               "Total",               "Total"),
    ("P01 - Pick Modul",    "P01 - Pick Modul",    "P01 - Pick Modul"),
    ("P02 - Presenter",     "P02 - Presenter",     "P02 - Presenter"),
    ("P03 - Reject",        "P03 - Reject",        "P03 - Reject"),
    ("P04 - Card Reader",   "P04 - Card Reader",   "P04 - Card Reader"),
    ("P05 - Komunikasi",    "P05 - Komunikasi",    "P05 - Komunikasi"),
    ("P06 - DIU",           "P06 - DIU",           "P06 - DIU"),
    ("P10 - Uang Penuh",    "P07 - Uang Habis",    "P10 - Uang Penuh"),
    ("P08 - Replenishment", "P08 - Replenishment", "P08 - Replenishment"),
    ("P09 - H/W",           "P09 - H/W",           "P09 - H/W"),
]
# Judul baris 2 untuk tiap blok (sama seperti file November)
SUB = {"P01 - Pick Modul": ("FRX","Dur","%"), "P02 - Presenter": ("FRX",1,"%"),
       "P03 - Reject": ("FRX","Dur","%"), "P04 - Card Reader": ("FRX","Dur","%"),
       "P05 - Komunikasi": ("FRX","Dur","%"), "P06 - DIU": ("FRX","Dur","%"),
       "P10 - Uang Penuh": ("Freq","Dur","Dt%"), "P08 - Replenishment": ("FRX","Dur","%"),
       "P09 - H/W": ("Freq","Dur","Dt%")}
BATAS_MENIT = 60   # durasi minimal untuk sheet "DURASI >=60"

INFO = ["WSID","VDR","LOK","LOKASI","KWW","DESCKCU","DESCKCP","M","HARI","JAM","OPR"]

def _baca_sheet(ws, jenis):
    """Cari baris judul (yang ada 'WSID'), petakan kolom, lalu ambil data per mesin."""
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, r in enumerate(rows[:30]) if r and "WSID" in [str(v).strip() if v else v for v in r])
    sub = [str(v).strip() if v is not None else None for v in rows[hdr_i]]
    grp = [str(v).strip() if v is not None else None for v in rows[hdr_i - 1]]
    info = {}
    for i, v in enumerate(sub):
        if v in INFO and v not in info:
            info[v] = i
    blok = {}
    for i, g in enumerate(grp):
        if g and g not in blok and i + 2 < len(sub) and sub[i] in ("FRX", "Freq"):
            blok[g] = i
    data = []
    for r in rows[hdr_i + 1:]:
        w = r[info["WSID"]] if info["WSID"] < len(r) else None
        if w is None or str(w).strip() == "":
            continue
        rec = {k: r[i] for k, i in info.items()}
        rec["WSID"] = str(w).strip()
        rec["JENIS"] = jenis
        for g, i in blok.items():
            rec[g] = tuple((r[i + k] if r[i + k] is not None else 0) for k in range(3))
        data.append(rec)
    return data, blok

def _tanggal(wb):
    for ws in wb.worksheets:
        for r in ws.iter_rows(max_row=5, values_only=True):
            for v in r:
                if isinstance(v, datetime.datetime):
                    return v.date()
                if isinstance(v, str):
                    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", v)
                    if m:
                        return datetime.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
    raise ValueError("Tanggal periode tidak ditemukan di file")

def baca_dt_harian(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    tgl = _tanggal(wb)
    semua = []
    for nama, jenis in (("atm", "ATM"), ("ats", "ATS")):
        ws = next((s for s in wb.worksheets if s.title.strip().lower() == nama), None)
        if ws is None:
            raise ValueError(f"Sheet '{nama}' tidak ada di file")
        data, blok = _baca_sheet(ws, jenis)
        kol = 1 if jenis == "ATM" else 2
        hilang = [b[kol] for b in BLOK if b[kol] not in blok]
        if hilang:
            raise ValueError(f"Sheet {nama}: kolom tidak ditemukan: {hilang}")
        semua += data
    return tgl, semua

# ---------- tulis REKAP DT ----------
# Format (judul, warna, font, lebar kolom, kolom tersembunyi, merge) disalin
# dari sheet REKAP DT file "Rekap Sanggahan BCA NOV 2026".
import json
FORMAT = json.loads(r'''{"H1":{"1":"JENIS MESIN","2":"TGL","3":"GBG","5":"Tgl","6":"WSID","7":"VDR","8":"LOK","9":"LOKASI","10":"Maintenance","11":"Maintenance","12":"Maintenance","13":"Machine","14":"Hari","15":"JAM","18":"UP","21":"KOM","24":"HW","27":"LL","30":"Total","33":"P01 - Pick Modul","36":"P02 - Presenter","39":"P03 - Reject","42":"P04 - Card Reader","45":"P05 - Komunikasi","48":"P06 - DIU","51":"P10 - Uang Penuh","54":"P08 - Replenishment","57":"P09 - H/W","60":"DCT","61":"OASE","62":"Tgl","63":"DUR","64":"DUR","65":"DUR"},"H2":{"1":"JENIS MESIN","2":"TGL","3":"GBG","4":"WEEK","10":"KWW","11":"DESCKCU","12":"DESCKCP","13":"Hari","17":"OPR","18":"FRX","19":"DUR","20":"%","21":"FRX","22":"DUR","23":"%","24":"FRX","25":"DUR","26":"%","27":"FRX","28":"DUR","29":"%","30":"FRX","31":"DUR","32":"%","33":"FRX","34":"Dur","35":"%","36":"FRX","37":1,"38":"%","39":"FRX","40":"Dur","41":"%","42":"FRX","43":"Dur","44":"%","45":"FRX","46":"Dur","47":"%","48":"FRX","49":"Dur","50":"%","51":"Freq","52":"Dur","53":"Dt%","54":"FRX","55":"Dur","56":"%","57":"Freq","58":"Dur","59":"Dt%","62":"Tgl","63":"KOM","64":"H/W","65":"LL","67":"DUR BEF","68":"DUR AFTER"},"S1":[{"f":["Calibri",11.0,true,"000000"],"bg":"FFF2CC","al":[null,"center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFF2CC","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"],"nf":"0"},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"],"nf":"0"},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"70AD47","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FF0000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["right","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"F1E9A6","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,null,"thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":[null,"thin","thin","thin"]},{"f":["Calibri",10.0,true,"000000"],"bg":"FFE699","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",10.0,true,"000000"],"bg":"FFE699","al":["center","center",true],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFE699","al":[null,"center",false],"bd":["thin","thin","thin","thin"],"nf":"dd/mm"},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"70AD47","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FF0000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"EF87C0","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFFF00","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFFF00","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"al":[null,"center",false]}],"S2":[{"f":["Calibri",11.0,true,"000000"],"bg":"FFF2CC","al":[null,"center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFF2CC","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":[null,"center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"70AD47","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FF0000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"F1E9A6","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"F1E9A6","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"F1E9A6","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"EF6CE7","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"00B0F0","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false],"bd":["thin","thin",null,"thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFE699","al":[null,"center",false],"bd":["thin","thin","thin","thin"],"nf":"dd/mm"},{"f":["Arial",10.0,true,null],"bg":"FFC000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"70AD47","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Arial",10.0,true,null],"bg":"FF0000","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",11.0,true,"000000"],"bg":"EF87C0","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFFF00","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"bg":"FFFF00","al":[null,"center",false]},{"f":["Calibri",11.0,true,"000000"],"al":[null,"center",false]}],"S3":[{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",9.0,false,"000000"],"bg":"E2F0D9","al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"bg":"E2F0D9","al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"nf":"@"},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,true,"000000"],"al":["center","center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["left","center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["left","center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]}],"W":{"1":7.41,"2":7.41,"3":8.39,"4":8.39,"5":9.03,"6":6.43,"7":5.29,"8":5.0,"9":11.07,"10":6.71,"11":28.39,"12":20.33,"13":3.86,"14":4.03,"15":12.14,"16":13.01,"17":5.29,"18":4.86,"19":4.29,"20":5.86,"21":4.86,"22":6.0,"23":5.86,"24":4.86,"25":4.86,"26":5.86,"27":4.86,"28":4.14,"29":5.86,"30":4.86,"31":7.14,"32":5.86,"33":5.29,"34":4.71,"35":5.86,"36":5.29,"37":4.71,"38":5.86,"39":5.29,"40":4.71,"41":5.0,"42":5.29,"43":4.71,"44":5.86,"45":5.29,"46":4.71,"47":5.86,"48":5.29,"49":4.71,"50":5.86,"51":5.71,"52":4.71,"53":5.86,"54":5.29,"55":5.56,"56":5.86,"57":5.71,"58":4.71,"59":5.86,"60":26.51,"61":29.44,"62":4.11,"63":7.93,"64":6.81,"65":6.82,"66":7.93,"67":9.31,"68":10.94,"69":7.77},"HID":[7,8,10,11,20,23,26,29,32,35,38,41,44,47,50,53,56,59],"M":["AG1:AI1","AJ1:AL1","AM1:AO1","AP1:AR1","AS1:AU1","AV1:AX1","AY1:BA1","BB1:BD1","BE1:BG1","BH1:BH2","BI1:BI2","E1:E2","F1:F2","G1:G2","H1:H2","I1:I2","N1:N2","O1:O2"]}''')
FORMAT["H1"] = {int(k): v for k, v in FORMAT["H1"].items()}
FORMAT["H2"] = {int(k): v for k, v in FORMAT["H2"].items()}
FORMAT["W"] = {int(k): v for k, v in FORMAT["W"].items()}

def _gaya(s):
    """Ubah 1 deskripsi gaya jadi objek openpyxl."""
    nama, size, bold, warna = s["f"]
    g = {"font": Font(name=nama, size=size, bold=bold, color=("FF" + warna) if warna else None),
         "alignment": Alignment(horizontal=s["al"][0], vertical=s["al"][1], wrap_text=s["al"][2])}
    if "bg" in s and s["bg"]:
        g["fill"] = PatternFill("solid", fgColor="FF" + s["bg"])
    if "bd" in s:
        g["border"] = Border(*[Side(style=x) if x else Side() for x in s["bd"]])
    g["number_format"] = s.get("nf", "General")
    return g

def _pasang(cell, g):
    for k, v in g.items():
        setattr(cell, k, v)

G1 = [_gaya(s) for s in FORMAT["S1"]]
G2 = [_gaya(s) for s in FORMAT["S2"]]
G3 = [_gaya(s) for s in FORMAT["S3"]]

def _header(ws):
    for c in range(1, 70):
        _pasang(ws.cell(1, c, FORMAT["H1"].get(c)), G1[c - 1])
        _pasang(ws.cell(2, c, FORMAT["H2"].get(c)), G2[c - 1])
    for m in FORMAT["M"]:
        ws.merge_cells(m)
    for c, w in FORMAT["W"].items():
        ws.column_dimensions[COL(c)].width = w
    for c in FORMAT["HID"]:
        ws.column_dimensions[COL(c)].hidden = True
    ws.freeze_panes = "G3"
    ws.sheet_view.zoomScale = 70

def _tulis(ws, data, tgl):
    _header(ws)
    r = 3
    for d in data:
        kol = 1 if d["JENIS"] == "ATM" else 2
        hari = tgl.day
        nilai = {1: d["JENIS"], 2: str(hari), 3: f'=CONCATENATE(F{r}," ",B{r})',
                 4: f'=IF(E{r}<=7,"W1",IF(E{r}<=14,"W2",IF(E{r}<=21,"W3","W4")))',
                 5: hari, 6: d["WSID"], 16: f'=CONCATENATE(N{r}," ",O{r})', 17: d.get("OPR"),
                 60: "-", 61: "-", 63: d["KOM"][1], 64: d["HW"][1], 65: d["LL"][1],
                 67: f"=BK{r}+BL{r}+BM{r}", 68: f"=BO{r}"}
        for col, k in zip(range(7, 16), ["VDR","LOK","LOKASI","KWW","DESCKCU","DESCKCP","M","HARI","JAM"]):
            nilai[col] = d.get(k)
        c = 18
        for b in BLOK:
            for k, v in enumerate(d[b[kol]]):
                nilai[c + k] = v
            c += 3
        for col in range(1, 70):
            _pasang(ws.cell(r, col, nilai.get(col)), G3[col - 1])
        r += 1
    ws.auto_filter.ref = f"A2:BQ{max(r - 1, 2)}"

def buat_rekap(file_bytes):
    tgl, data = baca_dt_harian(file_bytes)
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "REKAP DT"
    _tulis(ws, data, tgl)
    besar = [d for d in data if (d["Total"][1] or 0) >= BATAS_MENIT]
    _tulis(wb.create_sheet(f"DURASI >={BATAS_MENIT}"), besar, tgl)
    out = io.BytesIO(); wb.save(out)
    nama = f"REKAP DT Harian {tgl:%d-%m-%Y}.xlsx"
    ringkas = {"tanggal": tgl, "mesin": len(data),
               "ATM": sum(d["JENIS"] == "ATM" for d in data), "ATS": sum(d["JENIS"] == "ATS" for d in data),
               "durasi>=60": len(besar)}
    return nama, out.getvalue(), ringkas


# ---------- dipanggil dari notebook Colab ----------
def jalankan():
    """Tampilkan tombol upload, proses file, lalu tampilkan tombol Download."""
    from google.colab import files
    from IPython.display import HTML, display
    import base64
    hasil_upload = files.upload()
    for nama_file, isi in hasil_upload.items():
        try:
            nama, data, info = buat_rekap(isi)
        except Exception as e:
            print(f"GAGAL memproses {nama_file}: {e}")
            continue
        with open(nama, "wb") as f:   # juga disimpan di panel Files Colab
            f.write(data)
        print(f"{nama_file}")
        print(f"  Tanggal       : {info['tanggal']:%d-%m-%Y}")
        print(f"  Jumlah mesin  : {info['mesin']} (ATM {info['ATM']}, ATS {info['ATS']})")
        print(f"  Durasi >= 60  : {info['durasi>=60']} mesin")
        b64 = base64.b64encode(data).decode()
        display(HTML(
            f'<a download="{nama}" '
            f'href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" '
            f'style="display:inline-block;margin:6px 0 16px;padding:10px 18px;background:#1a8f3c;color:#fff;'
            f'border-radius:6px;text-decoration:none;font-weight:bold;">&#11015; Download {nama}</a>'))
