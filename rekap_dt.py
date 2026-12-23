# ===== Konverter Laporan DT Harian -> REKAP DT =====
import io, re, datetime, bisect
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as COL
from openpyxl.cell import WriteOnlyCell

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
PAKAI_MASTER_DT = True   # True = mesin hanya masuk kalau ada event OASE yang "Terkena Downtime" di Master Problem OASE
PAKAI_MASTER = False   # True = saring SANGGAHAN pakai Master Problem DCT di Drive + form Ya/Tidak (sementara dimatikan)
ISI_K1K2 = True   # True = isi K1/K2, DURASI & STATUS (dari Potongan) untuk mesin dengan Problem P05 - Komunikasi
K1K2_KRITERIA_BCA = False   # True = insiden COM juga harus lolos 3 kriteria BCA (SPV Mode & Power Up). False = cukup >= 16 menit
UTAMAKAN_POTONGAN = False   # True = kalau ada insiden yang dipotong BCA (ada di Potongan), insiden itu yang diambil dulu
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
        # sheet "atm"/"ats"; kalau tidak ada atau kosong, pakai "atm total"/"ats total"
        kandidat = [s for n in (nama, nama + " total") for s in wb.worksheets
                    if " ".join(s.title.lower().split()) == n]
        if not kandidat:
            raise ValueError(f"Sheet '{nama}' / '{nama} total' tidak ada di file")
        data, blok = [], {}
        for ws in kandidat:
            try:
                d, b = _baca_sheet(ws, jenis)
            except Exception:
                continue
            if d:
                data, blok = d, b; break
            if not blok:
                blok = b
        if not data:
            raise ValueError(f"Sheet '{nama}' / '{nama} total' tidak berisi data mesin")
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
FORMAT["H1"][16] = "JAM OPR"          # kolom P = gabungan HARI + JAM
FORMAT["M"].append("P1:P2")
FORMAT["W"][16] = 24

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

FORMULA_KOL = (3, 4, 16)   # kolom berisi rumus, selalu dibuat ulang

def _baris_dt(tgl, data):
    """Ubah data 1 hari DT Harian menjadi baris REKAP DT (list 69 nilai)."""
    hasil = []
    for d in data:
        kol = 1 if d["JENIS"] == "ATM" else 2
        v = [None] * 69
        v[0], v[1], v[4], v[5] = d["JENIS"], str(tgl.day), tgl.day, d["WSID"]
        for col, k in zip(range(7, 16), ["VDR","LOK","LOKASI","KWW","DESCKCU","DESCKCP","M","HARI","JAM"]):
            v[col - 1] = d.get(k)
        v[16] = d.get("OPR")
        c = 18
        for b in BLOK:
            for k, x in enumerate(d[b[kol]]):
                v[c - 1 + k] = x
            c += 3
        hasil.append(v)
    return hasil

def _baris_rekap(file_bytes):
    """Ambil baris dari file REKAP DT sebelumnya (hasil sistem ini / file bulanan)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
    ws = wb["REKAP DT"]
    hasil = []
    for r in ws.iter_rows(min_row=3, max_col=69, values_only=True):
        r = list(r) + [None] * (69 - len(r))
        if r[5] is None or r[4] is None:
            continue
        hasil.append(r)
    wb.close()
    return hasil

def _cell(ws, v, g):
    c = WriteOnlyCell(ws, value=v)
    for k, x in g.items():
        setattr(c, k, x)
    return c

NKOL = 59   # kolom A..BG (kolom BH dst tidak dipakai)

def _tulis(ws, baris):
    for c, w in FORMAT["W"].items():
        if c <= NKOL:
            ws.column_dimensions[COL(c)].width = w
    for c in FORMAT["HID"]:
        if c <= NKOL:
            ws.column_dimensions[COL(c)].hidden = True
    ws.freeze_panes = "G3"
    ws.sheet_view.zoomScale = 70
    for m in FORMAT["M"]:
        if not m.startswith(("BH", "BI")):
            ws.merged_cells.add(m)
    ws.append([_cell(ws, FORMAT["H1"].get(c), G1[c - 1]) for c in range(1, NKOL + 1)])
    ws.append([_cell(ws, FORMAT["H2"].get(c), G2[c - 1]) for c in range(1, NKOL + 1)])
    r = 3
    for v in baris:
        v = list(v)[:NKOL]
        v[2] = f'=CONCATENATE(F{r}," ",B{r})'
        v[3] = f'=IF(E{r}<=7,"W1",IF(E{r}<=14,"W2",IF(E{r}<=21,"W3","W4")))'
        v[15] = f'=CONCATENATE(N{r}," ",O{r})'
        ws.append([_cell(ws, v[c], G3[c]) for c in range(NKOL)])
        r += 1
    ws.auto_filter.ref = f"A2:{COL(NKOL)}{max(r - 1, 2)}"

def _hari(v):
    try:
        return int(v[4])
    except Exception:
        return 0

# =====================================================================
# SHEET SANGGAHAN
# Mesin dengan Total DUR >= 60. K1/K2 = Start/End Time OASE
# (event COM-ATM HAS BEEN MARKED DOWN, dicari pakai WSID + tanggal,
#  kalau ada beberapa kejadian di hari itu diambil yang TERLAMA).
# K1/K2 dibulatkan ke bawah per menit (detik = 0). DURASI = K2 - K1.
# =====================================================================
SFORMAT = json.loads(r'''{"H":[null,"Wsid",null,null,"Lokasi","DESKCP","PKT","Jam Opr","Tgl Awal","K1","Tgl Akhir","K2","DURASI","STATUS","Problem","Kategori DCT","Kategori OASE","Lampiran","Keterangan","Validasi PIC","Nama PIC","Keterangan"],"S1":[{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",8.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"92D050","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"4F81BD","bd":["thin","thin","thin",null],"nf":"dd/mm/yy\\ hh:mm"},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"92D050","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"4F81BD","bd":["thin","thin","thin",null],"nf":"dd/mm/yy\\ hh:mm"},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"EB4747","bd":["thin","thin","thin",null],"nf":"[m]"},{"f":["Calibri",10.0,true,"FFFFFF"],"al":["center","center",false],"bg":"ED0789","bd":["thin","thin","thin",null],"nf":"[m]"},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"FFFF00","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",false],"bg":"FFFF00","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["center","center",true],"bg":"FFFF00","bd":["thin","thin","thin",null]},{"f":["Calibri",10.0,true,null],"al":["center","center",false],"bg":"FFFF00","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,null],"al":["left","center",false],"bg":"A6A6A6","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,"000000"],"al":["center","center",false],"bg":"ED7D31","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,"000000"],"al":["center","center",false],"bg":"ED7D31","bd":["thin","thin","thin",null]},{"f":["Calibri",12.0,true,"000000"],"al":["center","center",false],"bg":"ED7D31","bd":["thin","thin","thin",null]}],"S3":[{"f":["Calibri",11.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"nf":"@"},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"bg":"E2F0D9"},{"f":["Arial",8.0,false,null],"al":["center","top",false],"bg":"FFFF00"},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",9.0,false,"000000"],"al":[null,"center",false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",11.0,false,"000000"],"al":["center","center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"nf":"dd/mm/yy\\ hh:mm"},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"bd":["thin","thin","thin","thin"]},{"f":["Calibri",9.0,false,"000000"],"al":["center","center",false],"nf":"dd/mm/yy\\ hh:mm"},{"f":["Calibri",11.0,false,"000000"],"al":["center","center",false],"nf":"[m]"},{"f":["Calibri",12.0,false,"000000"],"al":["center","center",true],"bg":"AEECC1"},{"f":["Calibri",11.0,false,"000000"],"al":["center","center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["left","center",false]},{"f":["Calibri",9.0,false,"000000"],"al":["left","center",false]},{"f":["Arial",10.0,false,null],"al":[null,null,false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]},{"f":["Calibri",11.0,false,"000000"],"al":[null,null,false]}],"W":{"1":12,"2":9.13,"3":10.63,"4":18.41,"5":18.41,"6":20.47,"7":13.15,"8":27.78,"9":8.89,"10":18.03,"11":8.89,"12":19.14,"13":13.11,"14":21.81,"15":21.81,"16":30.73,"17":41.35,"18":35.55,"19":21.75},"HID":[3,4]}''')
SFORMAT["W"] = {int(k): v for k, v in SFORMAT["W"].items()}
SG1 = [_gaya(s) for s in SFORMAT["S1"]]
SG3 = [_gaya(s) for s in SFORMAT["S3"]]
SNKOL = len(SFORMAT["H"])          # 22 kolom (A..V)
EVENT_OASE = "COM-ATM HAS BEEN MARKED DOWN"
NA = "#N/A"

def _ke_waktu(v):
    if isinstance(v, datetime.datetime):
        return v
    if isinstance(v, str):
        v = v.strip()
        for f in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M:%S", "%m/%d/%Y %H:%M:%S"):
            try:
                return datetime.datetime.strptime(v, f)
            except ValueError:
                pass
    return None

def _cari_header_oase(ws):
    for i, r in enumerate(ws.iter_rows(max_row=10, values_only=True)):
        nama = [str(v).strip() if v is not None else "" for v in r]
        if "WSID" in nama and "Start Time" in nama and "End Time" in nama:
            return i + 1, {n: k for k, n in enumerate(nama) if n}
    return None, None

EVENT_SPV = "SPV-MODE"                       # awalan event "SPV-MODE SWITCH MOVE TO SPV"
EVENT_POWERUP = "Atm s sent a Power Up message"

def _lolos_kriteria(st, et, spv, pu):
    """Kriteria BCA untuk insiden COM mati listrik yang BISA dipotong:
    1. durasi > 15 menit (menit bulat: 15 menit lebih beberapa detik tetap ditolak)
    2. tidak ada SPV Mode dalam 30 menit sebelum insiden mulai
    3. ada Power Up paling jauh 1 menit dari jam selesai insiden"""
    if int((et - st).total_seconds() // 60) <= 15:   # menit bulat (detik dibuang), seperti kolom Duration OASE
        return False
    i = bisect.bisect_left(spv, st - datetime.timedelta(minutes=30))
    if i < len(spv) and spv[i] <= st:
        return False
    i = bisect.bisect_left(pu, et - datetime.timedelta(minutes=1))
    return i < len(pu) and pu[i] <= et + datetime.timedelta(minutes=1)

def baca_oase(file_bytes):
    """Hasil: {(WSID, tanggal): (insiden, comment, event)}
    event = set nama event (Event Code Description) yang terjadi di tanggal itu (untuk Master Problem OASE).
    insiden = daftar (start, end) kejadian COM-ATM HAS BEEN MARKED DOWN yang lolos 3 kriteria BCA
    (lihat _lolos_kriteria), urut jam mulai. comment = untuk Kategori OASE."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
    ws = None
    for s in wb.worksheets:
        baris, kol = _cari_header_oase(s)
        if baris:
            ws = s; break
    if ws is None:
        raise ValueError("Kolom WSID / Start Time / End Time tidak ditemukan di file OASE")
    iw, ist, iet = kol["WSID"], kol["Start Time"], kol["End Time"]
    iev, icm = kol.get("Event Code Description"), kol.get("Comment")
    ino = kol.get("Incident Number")
    com, spv, pu, sudah = [], {}, {}, set()
    komen_com, komen_lain, event = {}, {}, {}
    for r in ws.iter_rows(min_row=baris + 1, values_only=True):
        if r[iw] is None:
            continue
        if ino is not None and r[ino] is not None:      # insiden yang sama jangan dihitung dua kali
            if r[ino] in sudah:
                continue
            sudah.add(r[ino])
        w = str(r[iw]).strip()
        ev = str(r[iev]).strip() if iev is not None else EVENT_OASE
        st, et = _ke_waktu(r[ist]), _ke_waktu(r[iet])
        cm = r[icm] if icm is not None else None
        if st is None:
            continue
        d, akhir = st.date(), (et.date() if et and et >= st else st.date())
        while d <= akhir:          # event dicatat di setiap tanggal yang dilewatinya
            event.setdefault((w, d), set()).add(ev)
            d += datetime.timedelta(days=1)
        if ev == EVENT_OASE:
            if et is None:
                continue
            com.append((w, st, et))
            if _ada_isi(cm):    # Kategori OASE: comment kejadian COM pertama yang terisi
                key = (w, st.date())
                if key not in komen_com or st < komen_com[key][0]:
                    komen_com[key] = (st, cm)
        else:
            if ev.startswith(EVENT_SPV):
                spv.setdefault(w, []).append(st)
            elif ev == EVENT_POWERUP:
                pu.setdefault(w, []).append(st)
            if _ada_isi(cm):
                komen_lain.setdefault((w, st.date()), cm)
    wb.close()
    for d in (spv, pu):
        for v in d.values():
            v.sort()
    inc = {}
    for w, st, et in sorted(com, key=lambda x: x[1]):
        if (_lolos_kriteria(st, et, spv.get(w, []), pu.get(w, [])) if K1K2_KRITERIA_BCA
                else int((et - st).total_seconds() // 60) > 15):
            inc.setdefault((w, st.date()), []).append((st, et))
    out = {}
    for key in set(inc) | set(komen_com) | set(komen_lain) | set(event):
        cm = komen_com[key][1] if key in komen_com else komen_lain.get(key)
        out[key] = (inc.get(key, []), cm, event.get(key, set()))
    return out

def _ada_isi(v):
    return v is not None and str(v).strip() not in ("", "-", "None")

# Comment OASE yang isinya hanya follow up / arahkan tim / jam operasional / progres vendor
# dianggap TIDAK ADA keterangan (mesin tidak masuk SANGGAHAN kalau DCT juga kosong).
_POLA_FOLLOWUP = re.compile(
    r"^(fu\b|fu[-\s]?\d|follow ?up|.*\b(di)?arahkan\b|.*mengarahkan|.*\bmohon\b.*\b(team|tim|flm)\b|"
    r"dear (team|rekan)|rekan \w+\s*$|.*progres vendor|"
    r"(jam operasional\s*)?(mon|tue|wed|thu|fri|sat|sun)-(mon|tue|wed|thu|fri|sat|sun)\s*\(\d\d:\d\d\s*-\s*\d\d:\d\d\)\s*$)",
    re.I | re.S)


# ---------- Master Problem OASE / DCT (problem mana yang Terkena Downtime) ----------
TERKENA = "TERKENA DOWNTIME"

def _kunci(t):
    """Kunci pencocokan nama problem: huruf besar, tanda baca jadi spasi, PREVENTIF = PREVENTIVE."""
    t = re.sub(r"[^A-Z0-9]+", " ", str(t).upper()).strip()
    return t.replace("PREVENTIF", "PREVENTIVE")

def baca_master_dt(file_bytes):
    """File Master Problem OASE / DCT (kolom PROBLEM atau PROBLEM DCT + KETERANGAN).
    Hasil: ("oase" / "dct", {kunci problem: KETERANGAN}). Bukan file master ini -> (None, None)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            for i, r in enumerate(rows):
                h = [str(x).strip().upper() if x is not None else "" for x in r]
                if "KETERANGAN" in h and ("PROBLEM" in h or "PROBLEM DCT" in h):
                    jenis = "dct" if "PROBLEM DCT" in h else "oase"
                    ip, ik = h.index("PROBLEM DCT" if jenis == "dct" else "PROBLEM"), h.index("KETERANGAN")
                    m = {}
                    for r2 in rows:
                        if len(r2) > max(ip, ik) and _ada_isi(r2[ip]):
                            m[_kunci(r2[ip])] = str(r2[ik] or "").strip().upper()
                    return jenis, m
                if i > 10:
                    break
    finally:
        wb.close()
    return None, None

# ---------- Master Problem DCT (problem mana yang bisa disanggah) ----------
SUBFOLDER_MASTER = "Master Problem"

def _norm(t):
    return " ".join(str(t).split()).upper()

def baca_master(file_bytes):
    """Baca file Master Problem DCT. Hasil dict:
    problem: {PROBLEM: "Ya"/"Tidak"/None}, ketikan: {KETIKAN: PROBLEM}, kode: {CODE: set(Ya/Tidak/None)}"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    m = {"problem": {}, "ketikan": {}, "kode": {}}
    nama = {x.strip().lower(): x for x in wb.sheetnames}
    if "master problem" not in nama:
        raise ValueError("sheet 'Master Problem' tidak ada")
    rows = wb[nama["master problem"]].iter_rows(values_only=True)
    h = [_norm(x) if x is not None else "" for x in next(rows)]
    ip, ic, iy = h.index("PROBLEM"), h.index("CODE"), next(i for i, x in enumerate(h) if "SANGGAH" in x)
    for r in rows:
        if len(r) <= max(ip, ic, iy) or not _ada_isi(r[ip]):
            continue
        y = str(r[iy]).strip().capitalize() if _ada_isi(r[iy]) else None
        y = y if y in ("Ya", "Tidak") else None
        m["problem"][_norm(r[ip])] = y
        if _ada_isi(r[ic]):
            m["kode"].setdefault(_norm(r[ic]), set()).add(y)
    if "ketikan dct" in nama:
        rows = wb[nama["ketikan dct"]].iter_rows(values_only=True)
        h = [_norm(x) if x is not None else "" for x in next(rows)]
        ik = next(i for i, x in enumerate(h) if x.startswith("KETIKAN"))
        im = next(i for i, x in enumerate(h) if "PROBLEM" in x)
        for r in rows:
            if len(r) > max(ik, im) and _ada_isi(r[ik]) and _ada_isi(r[im]):
                m["ketikan"][_norm(r[ik])] = _norm(r[im])
    wb.close()
    return m

def _cek_satu(t, master):
    """Satu ketikan problem DCT -> (problem master, "Ya"/"Tidak"/None). None = belum ada di master."""
    t = _norm(t)
    kode = None
    mk = re.match(r"^([A-Z]{3})\s*-\s*(.+)$", t)          # contoh "COM - PADAM LISTRIK"
    if mk and mk.group(1) in master["kode"]:
        kode, t = mk.group(1), mk.group(2).strip()
    prob = t if t in master["problem"] else master["ketikan"].get(t)
    if prob is not None and prob in master["problem"]:
        return prob, master["problem"][prob]
    if kode:   # problem tidak dikenal tapi kode ada: pakai kode kalau artinya cuma satu (Ya saja / Tidak saja)
        v = master["kode"][kode]
        if len(v) == 1:
            return kode, next(iter(v))
    return None, None

def cek_dct_master(dct, master):
    """Isi DCT (beberapa tiket digabung " / ") -> ("Ya"/"Tidak"/"BELUM ADA", [ketikan yang belum ada di master],
    [problem master yang kolom Bisa disanggah-nya masih kosong]). Ya kalau salah satu problem Ya."""
    bag = [x.strip() for x in str(dct).split(" / ") if x.strip()]
    hasil, belum, kosong, i = [], [], [], 0
    while i < len(bag):          # cocokkan potongan terpanjang dulu ("DISPENSER ERROR / LLH" juga ketikan)
        for j in range(len(bag), i, -1):
            prob, y = _cek_satu(" / ".join(bag[i:j]), master)
            if prob is not None or j == i + 1:
                break
        if prob is None:
            belum.append(bag[i])
        elif y is None and prob not in kosong:
            kosong.append(prob)
        hasil.append(y)
        i = j
    if "Ya" in hasil:
        return "Ya", belum, kosong
    if belum:                    # ketikan belum ada di master -> perlu dicek
        return "BELUM ADA", belum, kosong
    # "Bisa disanggah" kosong diperlakukan sama dengan Tidak (yang diambil hanya Ya)
    return "Tidak", belum, kosong

def tambah_ke_master(path, ketikan=None, problem=None, jumlah=None):
    """Tulis jawaban ke file Master Problem (isi, rumus & format lama tetap).
    ketikan: {KETIKAN: ("baru", "Ya"/"Tidak") atau ("problem", NAMA PROBLEM MASTER)}
    problem: {NAMA PROBLEM MASTER: "Ya"/"Tidak"}  (isi kolom Bisa disanggah yang masih kosong)
    jumlah : {KETIKAN: jumlah mesin} untuk kolom Jumlah tiket."""
    import copy
    ketikan, problem, jumlah = ketikan or {}, problem or {}, jumlah or {}
    wb = openpyxl.load_workbook(path)
    nama = {x.strip().lower(): x for x in wb.sheetnames}
    wm = wb[nama["master problem"]]
    h = [_norm(c.value) if c.value is not None else "" for c in wm[1]]
    ip, ic, iy = h.index("PROBLEM") + 1, h.index("CODE") + 1, next(i for i, x in enumerate(h) if "SANGGAH" in x) + 1
    def baris_akhir(ws, col):
        n = 1
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, col).value not in (None, ""):
                n = r
        return n
    def baris_baru(ws, n, nilai):
        for c in range(1, ws.max_column + 1):
            src, dst = ws.cell(n, c), ws.cell(n + 1, c)
            if src.has_style:
                dst._style = copy.copy(src._style)
        for c, v in nilai.items():
            ws.cell(n + 1, c, v)
        return n + 1
    ada = {_norm(wm.cell(r, ip).value): r for r in range(2, wm.max_row + 1) if wm.cell(r, ip).value}
    for prob, y in problem.items():
        if _norm(prob) in ada:
            wm.cell(ada[_norm(prob)], iy, y)
    for t, (jenis, isi) in ketikan.items():
        if jenis == "baru" and _norm(t) not in ada:
            ada[_norm(t)] = baris_baru(wm, baris_akhir(wm, ip), {ip: _norm(t), iy: isi})
    if "ketikan dct" in nama:
        wk = wb[nama["ketikan dct"]]
        h = [_norm(c.value) if c.value is not None else "" for c in wk[1]]
        ik = next(i for i, x in enumerate(h) if x.startswith("KETIKAN")) + 1
        im = next(i for i, x in enumerate(h) if "PROBLEM" in x) + 1
        ij = next((i + 1 for i, x in enumerate(h) if x.startswith("JUMLAH")), None)
        kol_m = openpyxl.utils.get_column_letter(im)
        sudah = {_norm(wk.cell(r, ik).value) for r in range(2, wk.max_row + 1) if wk.cell(r, ik).value}
        n = baris_akhir(wk, ik)
        rumus = {c: wk.cell(2, c).value for c in range(1, wk.max_column + 1)
                 if isinstance(wk.cell(2, c).value, str) and wk.cell(2, c).value.startswith("=")}
        for t, (jenis, isi) in ketikan.items():
            if _norm(t) in sudah:
                continue
            nilai = {ik: _norm(t), im: _norm(t) if jenis == "baru" else isi}
            if ij:
                nilai[ij] = jumlah.get(t, 1)
            for c, f in rumus.items():   # rumus Code / Bisa disanggah ikut, baris disesuaikan
                nilai[c] = re.sub(rf"\${kol_m}2\b", f"${kol_m}{n + 1}", f)
            n = baris_baru(wk, n, nilai)
        # rumus SUMIFS di sheet Kode: perpanjang rentang kalau baris Ketikan DCT bertambah
        if "kode" in nama:
            for row in wb[nama["kode"]].iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        c.value = re.sub(r"\$(\d{3,})\b", lambda m: "$" + str(max(int(m.group(1)), n)), c.value)
    wb.save(path)

# ---------- Potongan Downtime (STATUS) ----------
def _header_potongan(row):
    h = {str(x).strip().upper() for x in row if x is not None}
    return {"WSID", "PROBLEM", "DATE START", "DATE END"} <= h

def baca_potongan(file_bytes):
    """Hasil: set {(WSID, PROBLEM, start, end)} (jam di-floor ke menit) dari sheet Potongan Downtime
    (sheet P01 berisi semua problem). Dipakai untuk kolom STATUS."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    hasil = set()
    urut = sorted(wb.worksheets, key=lambda w: 0 if w.title.strip().upper() == "P01" else 1)
    for ws in urut:
        rows = ws.iter_rows(values_only=True)
        h = None
        for i, r in enumerate(rows):
            if r and _header_potongan(r):
                h = {str(x).strip().upper(): k for k, x in enumerate(r) if x is not None}; break
            if i > 10:
                break
        if h is None:
            continue
        iw, ip, ist, iet = h["WSID"], h["PROBLEM"], h["DATE START"], h["DATE END"]
        for r in rows:
            if len(r) <= max(iw, ip, ist, iet) or r[iw] is None:
                continue
            st, et = _ke_waktu(r[ist]), _ke_waktu(r[iet])
            if st is None or et is None or not _ada_isi(r[ip]):
                continue
            fl = lambda t: t.replace(second=0, microsecond=0)
            hasil.add((str(r[iw]).strip(), " ".join(str(r[ip]).split()).upper(), fl(st), fl(et)))
        if hasil:
            break
    wb.close()
    return hasil

def _dct_tampil(k):
    """Kategori DCT seperti di rekap manual: 1 tiket saja, PADAM diseragamkan,
    kalau tidak ada tiket diisi dari Comment OASE."""
    if k.get("dct"):
        bagian = []
        for x in str(k["dct"]).split(" / "):
            x = " ".join(x.split())
            if "PADAM" in x.upper():
                x = "PADAM LISTRIK"
            if x and x not in bagian:
                bagian.append(x)
        lain = [x for x in bagian if x.upper() not in ("PM", "PADAM LISTRIK")]
        return (lain or bagian or ["-"])[0]
    t = str(k.get("oase") or "").lower()
    if "gamas" in t:
        return "GAMAS"
    if "korslet" in t or "konslet" in t:
        return "KONSLETING LISTRIK GEDUNG"
    if "padam" in t or "listrik" in t:
        return "PADAM LISTRIK"
    return "-"

def _problem(k):
    """Kolom Problem dari keterangan DCT (kalau DCT kosong: dari Comment OASE)."""
    t = str(k.get("dct") or k.get("oase") or "").upper()
    if re.search(r"PADAM|LISTRIK|KONSLET|KORSLET|GAMAS", t):
        return "P05 - Komunikasi"
    if re.search(r"MODEM|VSAT|V-SAT", t):
        return "P06 - DIU"
    return None

def _oase_hanya_followup(v):
    """True kalau semua bagian Comment OASE ([user isi] [user isi] ...) hanya follow up / jam opr."""
    if not _ada_isi(v):
        return True
    bagian = re.findall(r"\[\s*\S+\s+(.*?)\]", str(v), re.S) or [str(v)]
    for b in bagian:
        t = " ".join(b.split())
        if t and not _POLA_FOLLOWUP.match(t):
            return False
    return True

# ---------- RepOverTicket (Kategori DCT) ----------
class _Tiket(dict):
    """dict {(WSID, tanggal): problem} + atribut kategori {(WSID, tanggal): set kolom Kategori}"""
    kategori = {}

def baca_tiket(file_bytes):
    """Hasil: {(WSID, tanggal): "Problem1 / Problem2"} dari kolom Problem, hanya Bank = BCA.
    WSID dari kolom ID ("BCA-ZP3L" -> "ZP3L"), tanggal dari kolom Time Problem."""
    rows = []
    if file_bytes[:2] == b"PK":   # .xlsx
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
        konv = lambda v: _ke_waktu(v) if not isinstance(v, (int, float)) else _serial(v)
    else:                           # .xls
        try:
            import xlrd
        except ImportError:
            import subprocess, sys
            subprocess.run([sys.executable, "-m", "pip", "install", "-q", "xlrd"], check=True)
            import xlrd
        sh = xlrd.open_workbook(file_contents=file_bytes).sheet_by_index(0)
        rows = [sh.row_values(i) for i in range(sh.nrows)]
        konv = lambda v: _serial(v) if isinstance(v, (int, float)) and v else _ke_waktu(v)
    hdr = next(i for i, r in enumerate(rows[:10]) if "Problem" in [str(x).strip() for x in r])
    h = [str(x).strip() if x is not None else "" for x in rows[hdr]]
    ip = h.index("Problem")
    it = h.index("Time Problem") if "Time Problem" in h else 12
    ib = h.index("Bank") if "Bank" in h else None
    ik = h.index("Kategori") if "Kategori" in h else None
    iid = h.index("ID") if "ID" in h else 2
    data, kat = {}, {}
    for r in rows[hdr + 1:]:
        if len(r) <= max(ip, it, iid):
            continue
        bank = str(r[ib]).strip().upper() if ib is not None and r[ib] not in (None, "") else "BCA"
        if bank != "BCA":          # hanya tiket mesin BCA
            continue
        wsid = str(r[iid]).strip() if r[iid] not in (None, "") else ""
        if wsid.upper().startswith("BCA-"):   # kolom ID: "BCA-ZP3L" -> "ZP3L"
            wsid = wsid[4:].strip()
        if not wsid:
            continue
        t = konv(r[it])
        if t is None:
            continue
        p = str(r[ip]).strip() if r[ip] is not None else ""
        if not _ada_isi(p):
            continue
        data.setdefault((wsid, t.date()), []).append((t, p))
        if ik is not None and len(r) > ik and _ada_isi(r[ik]):
            kat.setdefault((wsid, t.date()), set()).add(str(r[ik]).strip())
    out = _Tiket()
    out.kategori = kat
    for k, lst in data.items():
        uniq = []
        for _, p in lst:          # urutan sesuai baris di file tiket
            if p not in uniq:
                uniq.append(p)
        out[k] = " / ".join(uniq)
    return out

def _serial(v):
    return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(v))

SHEET_DATA = "_DATA"

_FMT_INS = "%Y-%m-%d %H:%M:%S"

def _tulis_insiden(inc):
    return ";".join(f"{a.strftime(_FMT_INS)}|{b.strftime(_FMT_INS)}" for a, b in inc)

def _baca_insiden(t):
    out = []
    for x in str(t).split(";"):
        if "|" in x:
            a, b = x.split("|")
            out.append((datetime.datetime.strptime(a, _FMT_INS), datetime.datetime.strptime(b, _FMT_INS)))
    return out

def _k_lama(file_bytes):
    """Isi yang sudah tersimpan di sheet SANGGAHAN rekap sebelumnya:
    {(WSID, hari): {"k1","k2","dct","oase"}}."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
    hasil = {}
    if SHEET_DATA in wb.sheetnames:
        for r in wb[SHEET_DATA].iter_rows(min_row=2, max_col=12, values_only=True):
            r = list(r) + [None] * (12 - len(r))
            if r[0] is None or r[1] is None:
                continue
            e = {}
            if isinstance(r[2], datetime.datetime) and isinstance(r[3], datetime.datetime):
                e["k1"], e["k2"] = r[2], r[3]
                if isinstance(r[6], (int, float)):
                    e["dur"] = datetime.timedelta(days=r[6])
            if _ada_isi(r[4]): e["dct"] = r[4]
            if _ada_isi(r[5]): e["oase"] = r[5]
            if _ada_isi(r[7]): e["status"] = str(r[7])
            if _ada_isi(r[8]):
                e["inc"] = _baca_insiden(r[8])
            elif "k1" in e:   # file lama: satu insiden di K1/K2
                e["inc"] = [(e["k1"], e["k1"] + e.get("dur", e["k2"] - e["k1"]))]
            if _ada_isi(r[10]): e["ev"] = set(str(r[10]).split(" | "))
            if _ada_isi(r[11]): e["kat"] = set(str(r[11]).split(" | "))
            if _ada_isi(r[9]):
                e["pilih"] = (_baca_insiden(r[9]) or [None])[0]
            e.pop("k1", None); e.pop("k2", None); e.pop("dur", None)
            if e:
                hasil[(str(r[0]).strip(), int(r[1]))] = e
        wb.close()
        return hasil
    if "SANGGAHAN" in wb.sheetnames:
        for r in wb["SANGGAHAN"].iter_rows(min_row=2, max_col=17, values_only=True):
            r = list(r) + [None] * (17 - len(r))
            if r[1] is None or r[8] is None:
                continue
            try:
                key = (str(r[1]).strip(), int(r[8]))
            except Exception:
                continue
            e = {}
            if isinstance(r[9], datetime.datetime) and isinstance(r[11], datetime.datetime):
                e["inc"] = [(r[9], r[11])]
            if _ada_isi(r[15]):
                e["dct"] = r[15]
            if _ada_isi(r[16]):
                e["oase"] = r[16]
            if e:
                hasil[key] = e
    wb.close()
    return hasil

def siapkan(rekap_lama=None, dt_harian=(), oase=None, th_bl=None, tiket=None, potongan=None):
    """Baca semua file & cari tanggal dobel. Belum membuat rekap."""
    baru, bulan, dobel_upload = {}, None, []
    for fb in dt_harian:
        tgl, data = baca_dt_harian(fb)
        if tgl.day in baru:
            dobel_upload.append(tgl.day)
        baru[tgl.day] = _baris_dt(tgl, data)          # file terakhir yang dipakai
        bulan = tgl if bulan is None or tgl > bulan else bulan
    lama = _baris_rekap(rekap_lama) if rekap_lama else []
    hari_lama = {_hari(v) for v in lama}
    kmap = _k_lama(rekap_lama) if rekap_lama else {}
    th_bl = th_bl or ((bulan.year, bulan.month) if bulan else None)
    cocok = lambda tgl: th_bl is None or (tgl.year, tgl.month) == th_bl
    if oase:   # data OASE baru menimpa isi lama untuk tanggal yang ada di file OASE
        hari_oase = {t.day for _, t in oase if cocok(t)}
        for key, e in kmap.items():
            if key[1] in hari_oase:
                e.pop("inc", None); e.pop("oase", None); e.pop("status", None); e.pop("pilih", None)
                e.pop("ev", None)
        for (w, tgl), (inc, cm, ev) in oase.items():
            if cocok(tgl):
                e = kmap.setdefault((w, tgl.day), {})
                if ev:
                    e["ev"] = set(ev)
                if inc:
                    e["inc"] = list(inc)   # jam asli (dengan detik); FLOOR ke menit saat ditulis ke K1/K2
                if _ada_isi(cm):
                    e["oase"] = str(cm).strip()
    if tiket:  # RepOverTicket baru menimpa Kategori DCT untuk tanggal yang ada di file tiket
        hari_t = {t.day for _, t in tiket if cocok(t)}
        for key, e in kmap.items():
            if key[1] in hari_t:
                e.pop("dct", None); e.pop("kat", None)
        for (w, tgl), p in tiket.items():
            if cocok(tgl):
                kmap.setdefault((w, tgl.day), {})["dct"] = p
        for (w, tgl), kat in getattr(tiket, "kategori", {}).items():
            if cocok(tgl) and kat:
                kmap.setdefault((w, tgl.day), {})["kat"] = set(kat)
    if potongan is None and rekap_lama:   # tidak diupload: pakai Potongan Downtime yang tersimpan di rekap
        potongan = _potongan_lama(rekap_lama)
    if potongan is not None and th_bl:
        potongan = {x for x in potongan if (x[2].year, x[2].month) == th_bl}
    return {"baru": baru, "bulan": bulan, "lama": lama, "kmap": kmap, "potongan": potongan,
            "dobel_rekap": sorted(set(baru) & hari_lama),
            "dobel_upload": sorted(set(dobel_upload))}

# ---------- Penulis Excel cepat & hemat memori (xlsxwriter, constant_memory) ----------
def _xlsxwriter():
    try:
        import xlsxwriter
    except ImportError:
        import subprocess, sys
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "xlsxwriter"], check=True)
        import xlsxwriter
    return xlsxwriter

class _Penulis:
    def __init__(self):
        xlsxwriter = _xlsxwriter()
        self.buf = io.BytesIO()
        self.wb = xlsxwriter.Workbook(self.buf, {"constant_memory": True, "in_memory": False,
                                                 "strings_to_numbers": False, "strings_to_formulas": False})
        self._cache = {}

    def fmt(self, s):
        key = json.dumps(s, sort_keys=True)
        if key not in self._cache:
            nama, size, bold, warna = s["f"]
            d = {"font_name": nama or "Calibri", "font_size": size or 11, "bold": bool(bold)}
            if warna:
                d["font_color"] = "#" + warna
            if s.get("bg"):
                d["bg_color"] = "#" + s["bg"]; d["pattern"] = 1
            h, v, wrap = s["al"]
            if h: d["align"] = {"centerContinuous": "center_across"}.get(h, h)
            if v: d["valign"] = {"center": "vcenter"}.get(v, v)
            if wrap: d["text_wrap"] = True
            if s.get("bd"):
                for sisi, st in zip(("left", "right", "top", "bottom"), s["bd"]):
                    if st: d[sisi] = 1
            if s.get("nf") and s["nf"] != "General":
                d["num_format"] = s["nf"]
            self._cache[key] = self.wb.add_format(d)
        return self._cache[key]

    def tulis(self, ws, r, c, v, f):
        if v is None:
            ws.write_blank(r, c, None, f)
        elif isinstance(v, str) and v.startswith("="):
            ws.write_formula(r, c, v, f)
        elif isinstance(v, str) and v == "#N/A":
            ws.write_formula(r, c, "=NA()", f, "#N/A")
        elif isinstance(v, bool):
            ws.write_boolean(r, c, v, f)
        elif isinstance(v, (int, float)):
            ws.write_number(r, c, v, f)
        elif isinstance(v, (datetime.datetime, datetime.date)):
            ws.write_datetime(r, c, v, f)
        else:
            ws.write_string(r, c, str(v), f)

    def simpan(self):
        self.wb.close()
        return self.buf.getvalue()

def _rentang(a1):
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(a1)
    return r1 - 1, c1 - 1, r2 - 1, c2 - 1

def _tulis_rekap_xw(P, baris):
    ws = P.wb.add_worksheet("REKAP DT")
    f1 = [P.fmt(s) for s in FORMAT["S1"][:NKOL]]
    f2 = [P.fmt(s) for s in FORMAT["S2"][:NKOL]]
    f3 = [P.fmt(s) for s in FORMAT["S3"][:NKOL]]
    for c in range(1, NKOL + 1):
        w = FORMAT["W"].get(c, 8.43)
        ws.set_column(c - 1, c - 1, w, None, {"hidden": c in FORMAT["HID"]})
    ws.freeze_panes(2, 6)
    ws.set_zoom(70)
    merges = [_rentang(m) for m in FORMAT["M"] if not m.startswith(("BH", "BI"))]
    # constant_memory: baris harus ditulis berurutan, jadi merge dicatat manual
    # lalu sel-selnya ditulis baris per baris.
    induk = {}
    for r1, c1, r2, c2 in merges:
        ws.merge.append([r1, c1, r2, c2])
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                induk[(rr, cc)] = (r1, c1)
    for rr, H, F in ((0, FORMAT["H1"], f1), (1, FORMAT["H2"], f2)):
        for c in range(NKOL):
            if (rr, c) in induk:
                r1, c1 = induk[(rr, c)]
                if (rr, c) == (r1, c1):
                    P.tulis(ws, rr, c, FORMAT["H1"].get(c1 + 1), f1[c1])
                else:
                    ws.write_blank(rr, c, None, f1[c1])
            else:
                P.tulis(ws, rr, c, H.get(c + 1), F[c])
    r = 2
    for v in baris:
        v = list(v)[:NKOL] + [None] * max(0, NKOL - len(v))
        n = r + 1
        v[2] = f'=CONCATENATE(F{n}," ",B{n})'
        v[3] = f'=IF(E{n}<=7,"W1",IF(E{n}<=14,"W2",IF(E{n}<=21,"W3","W4")))'
        v[15] = f'=CONCATENATE(N{n}," ",O{n})'
        for c in range(NKOL):
            P.tulis(ws, r, c, v[c], f3[c])
        r += 1
    ws.autofilter(1, 0, max(r - 1, 1), NKOL - 1)

def _dalam_jam_opr(inc, jam):
    """Buang insiden yang seluruhnya di luar jam operasional (tidak menambah downtime).
    jam contoh: "(07:00 - 22:00)". 24 jam / tidak terbaca / lewat tengah malam -> tidak difilter."""
    m = re.search(r"(\d\d):(\d\d)\s*-\s*(\d\d):(\d\d)", str(jam or ""))
    if not m:
        return list(inc)
    h1, m1, h2, m2 = map(int, m.groups())
    buka, tutup = datetime.timedelta(hours=h1, minutes=m1), datetime.timedelta(hours=h2, minutes=m2)
    if tutup <= buka or (buka == datetime.timedelta(0) and tutup >= datetime.timedelta(hours=23, minutes=59)):
        return list(inc)
    out = []
    for a, b in inc:
        d = datetime.datetime.combine(a.date(), datetime.time())
        while d <= b:
            if a < d + tutup and b > d + buka:
                out.append((a, b)); break
            d += datetime.timedelta(days=1)
    return out

def _menit_opr(ins, jam):
    """Lama insiden (detik) yang jatuh di dalam jam operasional."""
    a, b = ins
    m = re.search(r"(\d\d):(\d\d)\s*-\s*(\d\d):(\d\d)", str(jam or ""))
    if not m:
        return (b - a).total_seconds()
    h1, m1, h2, m2 = map(int, m.groups())
    buka, tutup = datetime.timedelta(hours=h1, minutes=m1), datetime.timedelta(hours=h2, minutes=m2)
    if tutup <= buka:
        return (b - a).total_seconds()
    tot, d = 0, datetime.datetime.combine(a.date(), datetime.time())
    while d <= b:
        x, y = max(a, d + buka), min(b, d + tutup)
        tot += max(0, (y - x).total_seconds())
        d += datetime.timedelta(days=1)
    return tot

def _tulis_sanggahan_xw(P, baris_rekap, kmap, potongan=None, master=None, master_dt=None):
    ws = P.wb.add_worksheet("SANGGAHAN")
    f1 = [P.fmt(s) for s in SFORMAT["S1"]]
    f3 = [P.fmt(s) for s in SFORMAT["S3"]]
    for c in range(1, SNKOL + 1):
        ws.set_column(c - 1, c - 1, SFORMAT["W"].get(c, 8.43), None, {"hidden": c in SFORMAT["HID"]})
    ws.freeze_panes(1, 2)
    ws.set_row(0, 22)
    for c in range(SNKOL):
        P.tulis(ws, 0, c, SFORMAT["H"][c], f1[c])
    r, n_k, jml = 1, 0, {"dct": 0, "oase": 0, "buang": 0, "status": 0,
                         "buang_master": 0, "cek": 0, "belum_master": {}, "kosong_master": {},
                         "buang_dt": 0, "buang_dt_wsid": [], "tak_dikenal": {}, "multi": []}
    hari_ev = {h for (_, h), e in kmap.items() if e.get("ev")}   # tanggal yang data event OASE-nya ada
    pot_wsid = None
    for v in baris_rekap:
        if (v[30] or 0) < BATAS_MENIT:
            continue
        wsid, hari = str(v[5]), _hari(v)
        k = kmap.get((wsid, hari), {})
        if "dct" not in k and _oase_hanya_followup(k.get("oase")):
            # filter: Problem DCT tidak ada DAN Comment OASE "-"/tidak ada/hanya follow up -> tidak masuk SANGGAHAN
            jml["buang"] += 1
            continue
        if master_dt and hari in hari_ev:   # Master Problem OASE: harus ada event OASE yang "Terkena Downtime"
            kena = False                    # (DCT tidak dipakai sebagai syarat)
            for ev in k.get("ev", ()):
                kt = master_dt.get(_kunci(ev))
                if kt is None:
                    jml["tak_dikenal"].setdefault(ev, set()).add(wsid)
                kena = kena or kt == TERKENA
            if not kena:
                jml["buang_dt"] += 1
                jml["buang_dt_wsid"].append(wsid)
                continue
        prob = _problem(k)
        # K1/K2 hanya untuk Problem P05 - Komunikasi: insiden COM >= 16 menit yang mulai di tanggal itu
        inc = sorted(k.get("inc", [])) if ISI_K1K2 and prob == "P05 - Komunikasi" else []
        cek = None
        if master is not None and "dct" in k:   # Master Problem DCT: hanya problem "Ya" yang diambil
            hasil, belum, kosong = cek_dct_master(k["dct"], master)
            if hasil == "Ya":
                kosong = []   # mesin sudah diambil karena problem lain "Ya"
            if belum or kosong:
                ins = max(inc, key=lambda i: _menit_opr(i, v[14])) if inc else None
                det = {"wsid": wsid, "lokasi": v[8], "hari": hari, "dct": k["dct"], "dur": v[30],
                       "k1": ins[0] if ins else None, "k2": ins[1] if ins else None,
                       "oase": k.get("oase", "-"), "masuk": hasil != "Tidak" or bool(inc)}
                for b in belum:
                    jml["belum_master"].setdefault(b, []).append(det)
                for b in kosong:
                    jml["kosong_master"].setdefault(b, []).append(det)
            if hasil == "Tidak":
                if not inc:
                    jml["buang_master"] += 1
                    continue
                cek = "CEK: problem DCT bukan 'Ya' di master, tapi ada insiden COM yang lolos kriteria BCA"
            elif hasil == "BELUM ADA":
                cek = "; ".join(x for x in (
                    "CEK: belum ada di master: " + ", ".join(belum) if belum else "",
                    "CEK: 'Bisa disanggah' masih kosong di master: " + ", ".join(kosong) if kosong else "") if x)
            if cek:
                jml["cek"] += 1
        fl = lambda t: t.replace(second=0, microsecond=0)
        if potongan is not None and pot_wsid is None:
            pot_wsid = {(x[0], x[2], x[3]) for x in potongan}
        dipotong = lambda i: pot_wsid is not None and (wsid, fl(i[0]), fl(i[1])) in pot_wsid
        # satu baris per mesin per hari: pilih SATU insiden
        pilih = None
        if inc:
            calon = [i for i in inc if dipotong(i)] if UTAMAKAN_POTONGAN else []
            calon = calon or inc
            if len(calon) == 1:
                pilih = calon[0]
            else:   # lebih dari satu: yang durasinya <= Total Durasi (REKAP DT kolom AE) dan paling mendekati
                bawah = [i for i in calon if (i[1] - i[0]).total_seconds() / 60 <= (v[30] or 0)]
                pilih = max(bawah, key=lambda i: i[1] - i[0]) if bawah else calon[0]
            if len(inc) > 1:
                jml["multi"].append((wsid, hari, v[30], inc, pilih))
        k["pilih"] = pilih
        if potongan is not None and ISI_K1K2:   # STATUS dari Potongan Downtime
            k["status"] = wsid if (pilih is not None and dipotong(pilih)) else "SANGGAH"
            if (wsid, hari) not in kmap:
                kmap[(wsid, hari)] = k
        n_k += pilih is not None; jml["dct"] += "dct" in k; jml["oase"] += "oase" in k
        for ins in [pilih]:
            n = r + 1
            x = [None] * SNKOL
            x[0] = f'=CONCATENATE(B{n}," ",I{n})'
            x[1] = wsid
            x[2] = f"{wsid} {hari}"
            x[3] = f'=CONCATENATE(B{n}," ",I{n}," ",R{n})'
            x[4] = v[8]
            x[5] = v[11]
            x[7] = f"{v[13] or ''} {v[14] or ''}".strip()
            x[8] = hari
            x[10] = hari
            if ins:
                x[9] = ins[0].replace(second=0, microsecond=0)    # K1 (FLOOR ke menit)
                x[11] = ins[1].replace(second=0, microsecond=0)   # K2
                x[12] = (ins[1] - ins[0]).total_seconds() / 86400  # DURASI dari jam asli (dengan detik)
            elif ISI_K1K2:
                x[9] = x[11] = NA
                x[12] = f"=L{n}-J{n}"
            x[14] = prob
            x[13] = k.get("status") if ISI_K1K2 else None
            jml["status"] += x[13] is not None
            x[15] = _dct_tampil(k)
            x[16] = k.get("oase", "-")
            x[18] = cek            # Keterangan
            for c in range(SNKOL):
                P.tulis(ws, r, c, x[c], f3[c])
            r += 1
    ws.autofilter(0, 0, max(r - 1, 0), SNKOL - 1)
    # sheet tersembunyi: simpan semua K1/K2/DCT/OASE (termasuk mesin yang tidak lolos filter)
    # supaya tidak hilang saat file OASE / RepOverTicket diupload terpisah
    wd = P.wb.add_worksheet(SHEET_DATA)
    wd.hide()
    for c, h in enumerate(["WSID", "HARI", "K1", "K2", "DCT", "OASE", "DURASI", "STATUS", "INSIDEN", "DIPILIH", "EVENT OASE", "KATEGORI DCT"]):
        wd.write(0, c, h)
    fdt = P.wb.add_format({"num_format": "yyyy-mm-dd hh:mm"})
    i = 1
    for (w, h), e in sorted(kmap.items(), key=lambda x: (x[0][1], x[0][0])):
        wd.write(i, 0, w); wd.write(i, 1, h)
        if e.get("inc"):
            a, b = e["pilih"] if e.get("pilih") in e["inc"] else e["inc"][0]
            wd.write_datetime(i, 2, a.replace(second=0, microsecond=0), fdt)
            wd.write_datetime(i, 3, b.replace(second=0, microsecond=0), fdt)
            wd.write_number(i, 6, (b - a).total_seconds() / 86400)
            wd.write_string(i, 8, _tulis_insiden(e["inc"]))
            if e.get("pilih") in e["inc"]:
                wd.write_string(i, 9, _tulis_insiden([e["pilih"]]))
        if "dct" in e: wd.write_string(i, 4, str(e["dct"]))
        if "oase" in e: wd.write_string(i, 5, str(e["oase"]))
        if "status" in e: wd.write_string(i, 7, str(e["status"]))
        if e.get("ev"): wd.write_string(i, 10, " | ".join(sorted(e["ev"])))
        if e.get("kat"): wd.write_string(i, 11, " | ".join(sorted(e["kat"])))
        i += 1
    if potongan:   # simpan Potongan Downtime supaya STATUS tetap bisa dihitung tanpa upload ulang
        wp = P.wb.add_worksheet(SHEET_POT)
        wp.hide()
        for c, h in enumerate(["WSID", "PROBLEM", "DATE START", "DATE END"]):
            wp.write(0, c, h)
        for i, (w, pr, a, b) in enumerate(sorted(potongan, key=lambda x: (x[2], x[0])), start=1):
            wp.write_string(i, 0, w); wp.write_string(i, 1, pr)
            wp.write_datetime(i, 2, a, fdt); wp.write_datetime(i, 3, b, fdt)
    return r - 1, n_k, jml

SHEET_POT = "_POTONGAN"

def _potongan_lama(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
    try:
        if SHEET_POT not in wb.sheetnames:
            return None
        return {(str(r[0]), str(r[1]), r[2], r[3]) for r in wb[SHEET_POT].iter_rows(min_row=2, max_col=4, values_only=True)
                if r[0] is not None and isinstance(r[2], datetime.datetime) and isinstance(r[3], datetime.datetime)}
    finally:
        wb.close()

def proses(p):
    """Gabungkan (tanggal dobel di rekap lama DIGANTI data baru) lalu buat file Excel."""
    baru, bulan = p["baru"], p["bulan"]
    lama = [v for v in p["lama"] if _hari(v) not in baru]
    semua = lama + [v for h in sorted(baru) for v in baru[h]]
    semua.sort(key=lambda v: (_hari(v), 0 if v[0] == "ATM" else 1))
    P = _Penulis()
    _tulis_rekap_xw(P, semua)
    n_sang, n_k, jml = _tulis_sanggahan_xw(P, semua, p["kmap"], p.get("potongan"), p.get("master"), p.get("master_dt"))
    data_xlsx = P.simpan()
    hari = sorted({_hari(v) for v in semua})
    if bulan:
        a, b = bulan.replace(day=hari[0]), bulan.replace(day=hari[-1])
        nama = (f"REKAP DT Harian {a:%d-%m-%Y}.xlsx" if a == b
                else f"REKAP DT Harian {a:%d-%m-%Y} sd {b:%d-%m-%Y}.xlsx")
    else:
        nama = "REKAP DT Harian.xlsx"
    info = {"hari": hari, "baru": sorted(baru), "mesin": len(semua), "durasi>=60": n_sang, "k_ketemu": n_k, "dct": jml["dct"], "oase": jml["oase"], "buang": jml["buang"], "status": jml["status"], "potongan": p.get("potongan") is not None,
            "buang_master": jml["buang_master"], "cek": jml["cek"], "belum_master": jml["belum_master"], "kosong_master": jml["kosong_master"],
            "buang_dt": jml["buang_dt"], "multi": jml["multi"], "buang_dt_wsid": jml["buang_dt_wsid"], "tak_dikenal": jml["tak_dikenal"],
            "master_dt": bool(p.get("master_dt")), "hari_tanpa_ev": sorted(set(baru) - {h for (_, h), e in p["kmap"].items() if e.get("ev")}), "master": p.get("master") is not None,
            "diganti": p["dobel_rekap"]}
    return nama, data_xlsx, info

def gabung(rekap_lama=None, dt_harian=(), oase=None, tiket=None):
    """Tanpa konfirmasi: tanggal dobel langsung diganti data baru."""
    return proses(siapkan(rekap_lama, dt_harian, oase, None, tiket))

def buat_rekap(file_bytes):
    """Versi lama (1 file DT Harian saja)."""
    return gabung(None, [file_bytes])

# ---------- Konversi format: .xls / HTML-xls / XML-2003 / CSV -> .xlsx ----------
def _pastikan_xlrd():
    try:
        import xlrd
    except ImportError:
        import subprocess, sys
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "xlrd"], check=True)
        import xlrd
    return xlrd

def _sheets_ke_xlsx(sheets):
    """sheets: list (nama, iterable baris). Hasil: bytes .xlsx (nilai saja)."""
    wb = openpyxl.Workbook(write_only=True)
    for nama, baris in sheets:
        ws = wb.create_sheet(str(nama)[:31] or "Sheet")
        for r in baris:
            ws.append(list(r))
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()

def _xls_biner(fb):
    xlrd = _pastikan_xlrd()
    bk = xlrd.open_workbook(file_contents=fb)
    def baris(sh):
        for i in range(sh.nrows):
            r = []
            for j in range(sh.ncols):
                c = sh.cell(i, j)
                if c.ctype == xlrd.XL_CELL_DATE:
                    try:
                        r.append(xlrd.xldate.xldate_as_datetime(c.value, bk.datemode))
                    except Exception:
                        r.append(c.value)
                elif c.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    r.append(None)
                elif c.ctype == xlrd.XL_CELL_ERROR:
                    r.append(None)
                elif c.ctype == xlrd.XL_CELL_NUMBER and float(c.value).is_integer():
                    r.append(int(c.value))
                else:
                    r.append(c.value)
            yield r
    return _sheets_ke_xlsx([(sh.name, baris(sh)) for sh in bk.sheets()])

def _xml2003(teks):
    import xml.etree.ElementTree as ET
    ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
    root = ET.fromstring(teks)
    sheets = []
    for wsx in root.findall("ss:Worksheet", ns):
        rows = []
        for row in wsx.findall(".//ss:Row", ns):
            r = []
            for cell in row.findall("ss:Cell", ns):
                idx = cell.get("{urn:schemas-microsoft-com:office:spreadsheet}Index")
                if idx:
                    r += [None] * (int(idx) - 1 - len(r))
                d = cell.find("ss:Data", ns)
                v = d.text if d is not None else None
                if d is not None and v is not None:
                    t = d.get("{urn:schemas-microsoft-com:office:spreadsheet}Type")
                    if t == "Number":
                        v = float(v); v = int(v) if v.is_integer() else v
                    elif t == "DateTime":
                        v = _ke_waktu(v.replace("T", " ").split(".")[0]) or v
                r.append(v)
            rows.append(r)
        sheets.append((wsx.get("{urn:schemas-microsoft-com:office:spreadsheet}Name") or "Sheet", rows))
    return _sheets_ke_xlsx(sheets)

def _html_xls(teks):
    import pandas as pd
    tabel = pd.read_html(io.StringIO(teks), header=None)
    def bersih(v):
        try:
            if pd.isna(v):
                return None
        except Exception:
            pass
        return v.item() if hasattr(v, "item") else v
    def baris(t):
        if not isinstance(t.columns, pd.RangeIndex):   # judul tabel (thead) ikut jadi baris pertama
            if isinstance(t.columns, pd.MultiIndex):
                for lv in range(t.columns.nlevels):
                    yield [str(c[lv]) if not str(c[lv]).startswith("Unnamed") else None for c in t.columns]
            else:
                yield [str(c) if not str(c).startswith("Unnamed") else None for c in t.columns]
        for r in t.itertuples(index=False):
            yield [bersih(v) for v in r]
    return _sheets_ke_xlsx([(f"Sheet{i+1}", baris(t)) for i, t in enumerate(tabel)])

def _csv(teks):
    import csv
    dialek = csv.Sniffer().sniff(teks[:5000], delimiters=",;\t|")
    return _sheets_ke_xlsx([("Sheet1", csv.reader(io.StringIO(teks), dialek))])

def ke_xlsx(fb):
    """Ubah file apa pun (xlsx/xls/HTML-xls/XML-2003/CSV) menjadi bytes .xlsx."""
    if fb[:2] == b"PK":
        return fb
    if fb[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":     # .xls asli (Excel 97-2003)
        return _xls_biner(fb)
    for enc in ("utf-8-sig", "utf-16", "cp1252"):
        try:
            teks = fb.decode(enc); break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("format file tidak dikenali")
    awal = teks.lstrip()[:2000].lower()
    if "urn:schemas-microsoft-com:office:spreadsheet" in teks[:5000] and awal.startswith("<?xml"):
        return _xml2003(teks)
    if "<table" in teks.lower():
        return _html_xls(teks)
    return _csv(teks)

def _header_tiket(rows):
    for r in rows[:10]:
        h = [str(x).strip() for x in r]
        if "Problem" in h and "Time Problem" in h:
            return True
    return False

def _jenis_file(fb):
    if fb[:2] != b"PK":   # bukan .xlsx -> coba sebagai .xls (RepOverTicket)
        try:
            import xlrd
        except ImportError:
            import subprocess, sys
            subprocess.run([sys.executable, "-m", "pip", "install", "-q", "xlrd"], check=True)
            import xlrd
        sh = xlrd.open_workbook(file_contents=fb).sheet_by_index(0)
        return "tiket" if _header_tiket([sh.row_values(i) for i in range(min(10, sh.nrows))]) else None
    wb = openpyxl.load_workbook(io.BytesIO(fb), read_only=True)
    try:
        nama = [x.strip().lower() for x in wb.sheetnames]
        if "rekap dt" in nama:
            return "rekap"
        nama2 = {" ".join(x.split()) for x in nama}
        if nama2 & {"atm", "atm total"} and nama2 & {"ats", "ats total"}:
            return "dt"
        for ws in wb.worksheets[:3]:
            if any(r and _header_potongan(r) for r in ws.iter_rows(max_row=10, values_only=True)):
                return "potongan"
        for ws in wb.worksheets[:3]:
            if _cari_header_oase(ws)[0]:
                return "oase"
        if _header_tiket([list(r) for r in wb.worksheets[0].iter_rows(max_row=10, values_only=True)]):
            return "tiket"
        return None
    finally:
        wb.close()

# ---------- dipanggil dari notebook Colab ----------
def _tombol_download(nama, data):
    from IPython.display import HTML, display
    import base64
    b64 = base64.b64encode(data).decode()
    display(HTML(
        f'<a download="{nama}" '
        f'href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" '
        f'style="display:inline-block;margin:6px 0 16px;padding:10px 18px;background:#1a8f3c;color:#fff;'
        f'border-radius:6px;text-decoration:none;font-weight:bold;">&#11015; Download {nama}</a>'))

def _buat_dan_tampilkan(p):
    print("Memproses... (kalau rekap sudah 1 bulan, bisa makan waktu beberapa menit)")
    try:
        nama, data, info = proses(p)
    except Exception as e:
        print(f"GAGAL: {e}"); return
    with open(nama, "wb") as f:
        f.write(data)
    print(f"\nSelesai: {nama}")
    print(f"  Tanggal di rekap : {', '.join(map(str, info['hari']))}")
    print(f"  Tanggal baru     : {', '.join(map(str, info['baru'])) or '-'}")
    if info["diganti"]:
        print(f"  Diganti data baru: {', '.join(map(str, info['diganti']))}")
    print(f"  Total baris      : {info['mesin']}  |  Durasi >= 60: {info['durasi>=60']}")
    _tombol_download(nama, data)

BULAN_ID = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
            "Agustus", "September", "Oktober", "November", "Desember"]
FOLDER_DRIVE = "/content/drive/MyDrive/Rekap Sanggahan"
SUBFOLDER_INPUT = "INPUT"
LABEL_JENIS = {"dt": "harian", "oase": "harian", "tiket": "harian",
               "potongan": "bulanan - 1x di akhir bulan, untuk STATUS", "rekap": "file rekap"}
SUBFOLDER_SELESAI = "SUDAH DIPROSES"
EKSTENSI_INPUT = (".xlsx", ".xls", ".csv", ".xlsm")

def nama_file_bulan(tgl, sd=None):
    """Nama file rekap per bulan. sd = tanggal terakhir di rekap, contoh "REKAP DT November 2026 - sd 13.xlsx"."""
    dasar = f"REKAP DT {BULAN_ID[tgl.month]} {tgl.year}"
    return f"{dasar} - sd {sd}.xlsx" if sd else f"{dasar}.xlsx"

def _path_bulan(th, bl):
    """File rekap bulan itu yang sudah ada di Drive (nama lama tanpa tanggal atau "- sd NN"), atau None."""
    import os, glob
    dasar = os.path.join(FOLDER_DRIVE, nama_file_bulan(datetime.date(th, bl, 1))[:-5])
    calon = [x for x in glob.glob(glob.escape(dasar) + "*.xlsx")
             if "cadangan" not in x and (x == dasar + ".xlsx" or os.path.basename(x)[len(os.path.basename(dasar)):].startswith(" - sd "))]
    return max(calon, key=os.path.getmtime) if calon else None

def _tombol_file(path, label=None):
    """Tombol Download untuk file yang sudah tersimpan (diunduh hanya saat diklik)."""
    import os
    from google.colab import files
    from IPython.display import display
    import ipywidgets as w
    nama = os.path.basename(path)
    b = w.Button(description=label or f"Download {nama}", button_style="success", icon="download",
                 layout=w.Layout(width="auto"))
    def _klik(_):
        files.download(path)
    b.on_click(_klik)
    display(b)

def _rekap_di_drive():
    import os, glob
    return sorted(p for p in glob.glob(os.path.join(FOLDER_DRIVE, "REKAP DT *.xlsx")) if "cadangan" not in p)

def _esc(t):
    import html
    return html.escape(str(t))

def jalankan():
    """Mode Google Drive: rekap per bulan disimpan di My Drive/Rekap Sanggahan.
    Cukup upload DT Harian; rekap bulan itu di Drive otomatis bertambah."""
    import os, shutil
    from google.colab import files, drive
    from IPython.display import HTML, display
    import ipywidgets as w

    import contextlib
    if not os.path.ismount("/content/drive"):
        with contextlib.redirect_stdout(io.StringIO()):
            drive.mount("/content/drive")
    os.makedirs(FOLDER_DRIVE, exist_ok=True)
    folder_in = os.path.join(FOLDER_DRIVE, SUBFOLDER_INPUT)
    folder_ok = os.path.join(folder_in, SUBFOLDER_SELESAI)
    os.makedirs(folder_ok, exist_ok=True)

    file_input = sorted(f for f in os.listdir(folder_in)
                        if f.lower().endswith(EKSTENSI_INPUT) and os.path.isfile(os.path.join(folder_in, f)))
    if file_input:
        print(f"Ada {len(file_input)} file di folder INPUT, dipakai langsung (tidak perlu upload):")
        up = {}
        for f in file_input:
            with open(os.path.join(folder_in, f), "rb") as fh:
                up[f] = fh.read()
            try:
                label = LABEL_JENIS.get(_jenis_file(up[f]), "format tidak dikenali")
            except Exception:
                label = "format tidak dikenali"
            print(f"  - {f}  [{label}]")
        print()
    else:
        print("File yang diupload:")
        print("  - HARIAN (tiap hari)       : Laporan DT Harian, OASE, RepOverTicket")
        print("  - BULANAN (1x, akhir bulan): Potongan Downtime dari BCA, untuk mengisi kolom STATUS")
        print("Upload lewat tombol di bawah.")
        print(f"Kalau file besar: taruh file di Google Drive folder Rekap Sanggahan/{SUBFOLDER_INPUT},")
        print("lalu jalankan kode lagi tanpa upload.")
        print("Hanya mau download rekap? Klik Cancel upload.\n")
        with contextlib.redirect_stdout(io.StringIO()):
            up = files.upload()

    dipakai, dilewati = [], []   # dilewati: (nama file, alasan)
    def lewati(nama, alasan):
        dilewati.append((nama, alasan))
        print(f"  >> DILEWATI {nama}: {alasan}")

    def pindahkan_input():
        pindah = [f for f in file_input if f in dipakai]
        if not pindah:
            return
        cap = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        for f in pindah:
            try:
                shutil.move(os.path.join(folder_in, f), os.path.join(folder_ok, f"{cap} {f}"))
            except Exception as e:
                print(f"  (gagal memindahkan {f}: {e})")
        sisa = [f for f in file_input if f not in dipakai]
        if sisa:
            print(f"File yang dilewati tetap di folder INPUT: {', '.join(sisa)}")

    print("Membaca file... (file OASE bisa 1-2 menit)")
    per_bulan = {}   # (tahun, bulan) -> list bytes
    oase, tiket, potongan = {}, {}, None
    asal_oase, asal_tiket, asal_pot = {}, {}, {}   # nama file -> set (tahun, bulan)
    for nama_file, isi in up.items():
        try:
            if isi[:2] != b"PK":
                isi = ke_xlsx(isi)
            j = _jenis_file(isi)
        except Exception as e:
            lewati(nama_file, f"file tidak bisa dibuka sebagai Excel/CSV ({e})"); continue
        if j == "oase":
            try:
                o = baca_oase(isi)
            except Exception as e:
                lewati(nama_file, f"terbaca sebagai OASE tapi isinya tidak cocok ({e})"); continue
            if not o:
                lewati(nama_file, "terbaca sebagai OASE tapi tidak ada data yang bisa dipakai"); continue
            oase.update(o)
            asal_oase[nama_file] = {(t.year, t.month) for _, t in o}
            continue
        if j == "potongan":
            try:
                pt = baca_potongan(isi)
            except Exception as e:
                lewati(nama_file, f"terbaca sebagai Potongan Downtime tapi isinya tidak cocok ({e})"); continue
            if not pt:
                lewati(nama_file, "terbaca sebagai Potongan Downtime tapi tidak ada data yang bisa dipakai"); continue
            potongan = (potongan or set()) | pt
            asal_pot[nama_file] = {(x[2].year, x[2].month) for x in pt}
            continue
        if j == "tiket":
            try:
                t = baca_tiket(isi)
            except Exception as e:
                lewati(nama_file, f"terbaca sebagai RepOverTicket tapi isinya tidak cocok ({e})"); continue
            if not t:
                lewati(nama_file, "terbaca sebagai RepOverTicket tapi tidak ada data yang bisa dipakai"); continue
            tiket.update(t)
            asal_tiket[nama_file] = {(d.year, d.month) for _, d in t}
            continue
        if j == "rekap":
            lewati(nama_file, "ini file REKAP (ada sheet REKAP DT), bukan DT Harian / OASE / RepOverTicket. "
                              "File rekap tidak perlu diupload, sistem memakai rekap yang ada di Drive"); continue
        if j != "dt":
            lewati(nama_file, "format tidak cocok. DT Harian harus punya sheet 'atm' dan 'ats'; "
                              "OASE harus punya kolom WSID, Start Time, End Time; "
                              "RepOverTicket harus punya kolom Problem dan Time Problem; "
                              "Potongan Downtime harus punya kolom WSID, PROBLEM, DATE START, DATE END"); continue
        try:
            tgl = _tanggal(openpyxl.load_workbook(io.BytesIO(isi), read_only=True))
            baca_dt_harian(isi)
        except Exception as e:
            lewati(nama_file, f"terbaca sebagai DT Harian tapi formatnya tidak cocok ({e})"); continue
        dipakai.append(nama_file)
        per_bulan.setdefault((tgl.year, tgl.month), []).append(isi)
    # bulan yang hanya ada di OASE: perbarui K1/K2 rekap yang sudah ada di Drive
    bulan_pot = {b for v in asal_pot.values() for b in v}
    for th, bl in sorted({(t.year, t.month) for _, t in list(oase) + list(tiket)} | bulan_pot):
        if (th, bl) not in per_bulan and _path_bulan(th, bl):
            per_bulan[(th, bl)] = []
    for asal in (asal_oase, asal_tiket, asal_pot):
        for f, bln in asal.items():
            if bln & set(per_bulan):
                dipakai.append(f)
            else:
                lewati(f, "tanggalnya (" + ", ".join(f"{BULAN_ID[b]} {t}" for t, b in sorted(bln)) +
                          ") belum punya rekap di Drive dan tidak ada DT Harian bulan itu yang diupload")
    if dilewati:
        display(HTML('<div style="background:#f8d7da;border:1px solid #dc3545;border-radius:6px;padding:10px 14px;'
                     'margin:8px 0;color:#842029;font-size:14px">&#10060; <b>FILE DILEWATI (format tidak cocok / tidak bisa dipakai)</b><br>'
                     + "<br>".join(f"&bull; <b>{_esc(n)}</b>: {_esc(a)}" for n, a in dilewati)
                     + "<br><br>File lain tetap diproses. Perbaiki/ganti file di atas lalu Run all lagi.</div>"))
    if not per_bulan:
        print("Tidak ada file DT Harian yang diupload.")
        ada = _rekap_di_drive()
        if not ada:
            print("Belum ada rekap di Drive.")
        if ada:
            print("\nRekap yang sudah ada di Drive (klik untuk download):")
            for p in ada:
                _tombol_file(p)
        return

    tugas, pesan = [], []
    master, master_nama = None, None   # Master Problem DCT di Drive (kalau ada)
    folder_m = os.path.join(FOLDER_DRIVE, SUBFOLDER_MASTER)
    calon = sorted(f for f in os.listdir(folder_m) if f.lower().endswith(".xlsx") and not f.startswith("~$")) \
        if os.path.isdir(folder_m) else []
    if calon and PAKAI_MASTER:
        master_nama = calon[0]
        master_path = os.path.join(folder_m, master_nama)
        master_mtime = [os.path.getmtime(master_path)]
        try:
            master = baca_master(open(master_path, "rb").read())
        except Exception as e:
            display(HTML('<div style="background:#f8d7da;border:1px solid #dc3545;border-radius:6px;padding:10px 14px;'
                         f'margin:8px 0;color:#842029;font-size:14px">&#10060; Master Problem <b>{_esc(master_nama)}</b> '
                         f'tidak bisa dibaca ({_esc(e)}). Rekap dibuat tanpa Master Problem.</div>'))
    master_dt, master_dt_nama = None, None   # Master Problem OASE (event mana yang Terkena Downtime)
    if PAKAI_MASTER_DT:
        for f in calon:
            try:
                jenis, isi_m = baca_master_dt(open(os.path.join(folder_m, f), "rb").read())
            except Exception:
                continue
            if jenis == "oase":
                master_dt, master_dt_nama = isi_m, f
                break
    for (th, bl), dts in sorted(per_bulan.items()):
        path = _path_bulan(th, bl) or os.path.join(FOLDER_DRIVE, nama_file_bulan(datetime.date(th, bl, 1)))
        lama = open(path, "rb").read() if os.path.exists(path) else None
        try:
            if not dts and not lama:
                continue
            p = siapkan(lama, dts, oase, (th, bl), tiket, potongan)
        except Exception as e:
            print(f"GAGAL membaca: {e}"); return
        p["master"] = master
        p["master_dt"] = master_dt
        tugas.append((path, p))
        nb = f"{BULAN_ID[bl]} {th}"
        if p["dobel_rekap"]:
            pesan.append(f"Tanggal <b>{', '.join(map(str, p['dobel_rekap']))} {nb}</b> sudah ada di rekap. "
                         f"Data lama tanggal tersebut akan <b>diganti</b> dengan data baru.")
        if p["dobel_upload"]:
            pesan.append(f"Ada lebih dari 1 file DT Harian untuk tanggal <b>{', '.join(map(str, p['dobel_upload']))} {nb}</b>. "
                         f"Yang dipakai hanya file yang terakhir dipilih.")

    def simpan(path, p):
        """Proses + simpan ke Drive. Hasil: path file baru (atau None kalau gagal), info."""
        try:
            _, data, info = proses(p)
        except Exception as e:
            print(f"GAGAL: {e}"); return None, None
        dasar = os.path.basename(path)[:-5].split(" - sd ")[0]
        baru = os.path.join(FOLDER_DRIVE, f"{dasar} - sd {info['hari'][-1]}.xlsx")   # nama pakai tanggal terakhir
        if os.path.exists(path):   # cadangan versi sebelumnya (satu per bulan)
            shutil.copyfile(path, os.path.join(FOLDER_DRIVE, f"{dasar} (cadangan sebelumnya).xlsx"))
        with open(baru, "wb") as f:
            f.write(data)
        if os.path.exists(path) and os.path.abspath(path) != os.path.abspath(baru):
            os.remove(path)   # file lama sudah digantikan file bernama baru (isinya ikut)
        print(f"Tersimpan: My Drive/Rekap Sanggahan/{os.path.basename(baru)}")
        print(f"Sheet SANGGAHAN: {info['durasi>=60']} mesin")
        if info["master"]:
            print(f"Master Problem ({master_nama}): {info['buang_master']} mesin tidak diambil "
                  f"(problem DCT bukan 'Ya'), {info['cek']} mesin perlu dicek (lihat kolom Keterangan)")
        peringatan = []
        if PAKAI_MASTER_DT:
            if not info["master_dt"]:
                peringatan.append(f"File <b>Master Problem OASE</b> tidak ditemukan di Drive folder "
                                  f"<b>Rekap Sanggahan/{SUBFOLDER_MASTER}</b>, jadi cek 'Terkena Downtime' dilewati.")
            else:
                print(f"Master Problem OASE ({master_dt_nama}): {info['buang_dt']} mesin tidak masuk "
                      f"karena tidak ada event OASE yang Terkena Downtime"
                      + (f" ({', '.join(info['buang_dt_wsid'][:30])})" if info["buang_dt_wsid"] else ""))
                if info["hari_tanpa_ev"]:
                    peringatan.append("Data event OASE belum ada untuk tanggal "
                                      f"<b>{', '.join(map(str, info['hari_tanpa_ev']))}</b>, jadi cek 'Terkena Downtime' "
                                      "untuk tanggal itu dilewati. Upload OASE untuk melengkapinya.")
                if info["tak_dikenal"]:
                    daftar = sorted(info["tak_dikenal"].items(), key=lambda x: -len(x[1]))
                    peringatan.append(f"<b>{len(daftar)} event OASE belum ada di Master Problem OASE</b> "
                                      "(dianggap tidak terkena downtime). Tambahkan ke file master:<br>"
                                      + "<br>".join(f"&bull; {_esc(t)} ({len(w_)} mesin)" for t, w_ in daftar[:30])
                                      + ("<br>&bull; ..." if len(daftar) > 30 else ""))
        if info["baru"] and (not oase or not tiket):
            kurang = " dan ".join(x for x, ada in (("OASE", oase), ("RepOverTicket", tiket)) if not ada)
            peringatan.append(f"File <b>{kurang}</b> belum diupload untuk tanggal "
                              f"{', '.join(map(str, info['baru']))}. Kolom K1/K2"
                              f"{', Kategori DCT' if not tiket else ''}{', Kategori OASE' if not oase else ''} "
                              f"masih kosong. Upload file itu kapan saja, rekap akan dilengkapi.")
        if peringatan:
            display(HTML('<div style="background:#fff3cd;border:1px solid #e0a800;border-radius:6px;padding:10px 14px;'
                         'margin:8px 0;color:#664d03;font-size:14px">&#9888; '
                         + "<br>".join(peringatan) + "</div>"))
        _tombol_file(baru)
        return baru, info

    def form_master(path, p, info):
        """Form jawab Ya/Tidak untuk problem DCT yang belum ada / masih kosong di Master Problem."""
        belum, kosong = info["belum_master"], info["kosong_master"]
        if not (belum or kosong):
            return
        def tabel(mesin):
            baris = "".join(
                "<tr>" + "".join(f"<td style='padding:2px 8px;border-bottom:1px solid #ddd'>{_esc(x)}</td>" for x in [
                    m["wsid"], m["lokasi"], m["hari"], m["dur"]] +
                    ([f"{m['k1']:%H:%M} - {m['k2']:%H:%M}" if m["k1"] else "#N/A"] if ISI_K1K2 else []) +
                    [m["dct"], str(m["oase"])[:120], "masuk (CEK)" if m["masuk"] else "tidak diambil"]) + "</tr>"
                for m in mesin[:15])
            kepala = "".join(f"<th style='padding:2px 8px;text-align:left'>{h}</th>" for h in
                             ["WSID", "Lokasi", "Tgl", "Total DUR"] + (["K1 - K2"] if ISI_K1K2 else []) +
                             ["Ketikan DCT", "Comment OASE", "Sekarang"])
            lebih = f"<div style='font-size:12px'>... dan {len(mesin) - 15} mesin lain</div>" if len(mesin) > 15 else ""
            return w.HTML(f"<table style='font-size:12px;border-collapse:collapse'><tr>{kepala}</tr>{baris}</table>{lebih}")
        BELUM = "(belum dijawab)"
        opsi_ketik = [BELUM, "Ya - problem baru", "Tidak - problem baru"] + \
            [f"{pr} [{y or 'kosong'}]" for pr, y in master["problem"].items()]
        isian_k, isian_p, kotak = {}, {}, []
        kotak.append(w.HTML('<div style="background:#fff3cd;border:1px solid #e0a800;border-radius:6px;padding:10px 14px;'
                            'color:#664d03;font-size:14px">&#9888; <b>Problem DCT perlu dijawab.</b> Pilih jawabannya, '
                            'lalu klik <b>Simpan ke Master & hitung ulang</b>. Yang tidak dijawab tetap seperti sekarang.</div>'))
        for t, mesin in sorted(belum.items(), key=lambda x: -len(x[1])):
            dd = w.Dropdown(options=opsi_ketik, value=BELUM, layout=w.Layout(width="420px"))
            isian_k[t] = dd
            kotak += [w.HTML(f"<b>Belum ada di master:</b> {_esc(t)} &nbsp;({len(mesin)} mesin)"),
                      w.HBox([w.Label("Masuk ke problem / Bisa disanggah:"), dd]), tabel(mesin)]
        for pr, mesin in sorted(kosong.items(), key=lambda x: -len(x[1])):
            dd = w.Dropdown(options=[BELUM, "Ya", "Tidak"], value=BELUM, layout=w.Layout(width="200px"))
            isian_p[pr] = dd
            kotak += [w.HTML(f"<b>'Bisa disanggah' masih kosong:</b> {_esc(pr)} &nbsp;({len(mesin)} mesin)"),
                      w.HBox([w.Label("Bisa disanggah:"), dd]), tabel(mesin)]
        tombol = w.Button(description="Simpan ke Master & hitung ulang", button_style="warning", icon="save",
                          layout=w.Layout(width="auto"))
        hasil = w.Output()
        def _simpan(_):
            jk = {}
            for t, dd in isian_k.items():
                if dd.value == BELUM:
                    continue
                if dd.value.endswith("problem baru"):
                    jk[t] = ("baru", dd.value.split(" - ")[0])
                else:
                    jk[t] = ("problem", dd.value.rsplit(" [", 1)[0])
            jp = {pr: dd.value for pr, dd in isian_p.items() if dd.value != BELUM}
            with hasil:
                hasil.clear_output()
                if not jk and not jp:
                    print("Belum ada yang dijawab."); return
                if os.path.getmtime(master_path) != master_mtime[0]:
                    print("File Master Problem berubah sejak kode dijalankan (mungkin sedang diedit). "
                          "Tidak ditulis supaya editan Anda tidak hilang. Jalankan ulang (Run all)."); return
                tombol.disabled = True
                os.makedirs(os.path.join(folder_m, "cadangan"), exist_ok=True)
                cap = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
                shutil.copyfile(master_path, os.path.join(folder_m, "cadangan", f"{cap} {master_nama}"))
                try:
                    tambah_ke_master(master_path, jk, jp, {t: len(belum[t]) for t in jk})
                except Exception as e:
                    print(f"GAGAL menulis Master Problem: {e}"); tombol.disabled = False; return
                master_mtime[0] = os.path.getmtime(master_path)
                tombol.disabled = False
                print(f"Master Problem diperbarui: {len(jk)} ketikan, {len(jp)} problem. "
                      f"Versi sebelumnya disimpan di Master Problem/cadangan.")
                p["master"] = baca_master(open(master_path, "rb").read())
                print("\nMenghitung ulang rekap...")
                simpan(path, p)
        tombol.on_click(_simpan)
        display(w.VBox(kotak + [tombol, hasil]))

    def kerjakan():
        for path, p in tugas:
            print("\nMemproses rekap... (1 bulan bisa beberapa menit)")
            baru, info = simpan(path, p)
            if baru and info.get("master"):
                form_master(baru, p, info)

    if not pesan:
        kerjakan(); pindahkan_input(); return
    display(HTML('<div style="background:#fff3cd;border:1px solid #e0a800;border-radius:6px;padding:10px 14px;'
                 'margin:8px 0;color:#664d03;font-size:14px">&#9888; <b>PERINGATAN</b><br>'
                 + "<br>".join(pesan) + "<br><br>Yakin mau lanjut?</div>"))
    lanjut = w.Button(description="Lanjut", button_style="success", icon="check")
    batal = w.Button(description="Batal", button_style="danger", icon="times")
    out = w.Output()
    def _lanjut(_):
        lanjut.disabled = batal.disabled = True
        with out:
            kerjakan(); pindahkan_input()
    def _batal(_):
        lanjut.disabled = batal.disabled = True
        with out:
            print("Dibatalkan. Rekap di Drive tidak diubah. Jalankan ulang (Run all) untuk upload lagi.")
            if file_input:
                print(f"File di folder INPUT tidak dipindah. Hapus/ganti file yang salah di folder INPUT dulu.")
            ada = [path for path, _ in tugas if os.path.exists(path)]
            if ada:
                print("\nDownload rekap yang sekarang ada di Drive:")
                for p in ada:
                    _tombol_file(p)
    lanjut.on_click(_lanjut); batal.on_click(_batal)
    display(w.HBox([lanjut, batal]), out)
