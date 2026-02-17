import pandas as pd

def dosyaEkle():
    pass  # fonksiyon içeriği eksik görünüyor, ancak orijinal haliyle bırakıyorum

def ilce(rf, yil):
    if yil == 0:
        filtre = rf["İLÇE"]
    else:
        filtre = rf[rf["YIL"] == yil]["İLÇE"]
    temiz_icle = filtre.str.strip().unique()
    return {
        "type": "number",
        "value": len(temiz_icle),
        "next": "MENU"
    }

def tad_p(rf, yil):
    if yil == 0:
        result = rf["TADPORTAL NO"].nunique()
    else:
        result = rf[rf["YIL"] == yil]["TADPORTAL NO"].nunique()
    return {
        "type": "data",
        "value": [result],
        "next": "MENU"
    }

def araziVasfi(rf, yil):
    if yil == 0:
        temiz_arazi = rf["ARAZİ VASFI"].str.strip()
    else:
        temiz_arazi = rf[rf["YIL"] == yil]["ARAZİ VASFI"].str.strip()
    dagilim = temiz_arazi.value_counts()
    return {
        "type": "table",
        "value": dagilim.to_dict(),
        "toplam": int(dagilim.sum()),
        "next": "MENU"
    }

def redkabul(rf, yil):
    if yil == 0:
        temiz_durum = rf["DURUM"].str.strip()
    else:
        temiz_durum = rf[rf["YIL"] == yil]["DURUM"].str.strip()
    dagilim = temiz_durum.value_counts()
    return {
        "type": "table",
        "value": dagilim.to_dict(),
        "toplam": int(dagilim.sum()),
        "next": "MENU"
    }

def who(rf, yil):
    rf.columns = rf.columns.str.strip()
    
    rf["DURUM"] = rf["DURUM"].str.strip()
    if yil != 0:
        rf = rf[rf["YIL"] == yil]
    stats = rf.groupby(["KİMDE", "DURUM"]).size().unstack(fill_value=0)
    stats["TOPLAM"] = stats.sum(axis=1)
    return {
        "type": "table",
        "value": stats,
        "genel_toplam": int(stats["TOPLAM"].sum()),
        "next": "MENU"
    }

def m2Olcer(rf, yil, sutunIsmi):
    rf.columns = rf.columns.str.strip()
    if sutunIsmi not in rf.columns:
        return {
            "type": "error",
            "message": f"{sutunIsmi} sütunu bulunamadı"
        }
    if yil == 0:
        data = rf[sutunIsmi]
    else:
        data = rf[rf["YIL"] == yil][sutunIsmi]
    toplam = pd.to_numeric(data, errors="coerce").sum()
    return {
        "type": "number",
        "value": float(toplam),
        "unit": "m2",
        "next": "MENU"
    }

def buyukova(rf, yil):
    if yil == 0:
        filtre = rf["BÜYÜKOVA"]
    else:
        filtre = rf[rf["YIL"] == yil]["BÜYÜKOVA"]
    temiz_bova = filtre.str.strip()
    dagilim = temiz_bova.value_counts()
    return {
        "type": "table",
        "value": dagilim.to_dict(),
        "toplam": int(dagilim.sum()),
        "next": "MENU"
    }

def menu(state, rf, payload=None):
    if state == "MENU":
        return {
            "state": "MENU",
            "options": ["yil", "genel", "cikis"]
        }
    if state == "YIL_MENU":
        return {
            "state": "YIL_MENU",
            "yillar": sorted(rf["YIL"].unique().tolist())
        }
    if state == "FILTER":
        yil = payload.get("yil", 0)
        filtre = payload.get("filtre")
        if filtre == "ilce":
            return ilce(rf, yil)
        if filtre == "tadportal":
            return tad_p(rf, yil)
        if filtre == "arazi vasfi":
            return araziVasfi(rf, yil)
        if filtre == "durum":
            return redkabul(rf, yil)
        if filtre == "kim":
            return who(rf, yil)
        return {"type": "error", "message": "Gecersiz filtre"}

def load_file(file_path):
    try:
        rf = pd.read_excel(file_path)
        return {
            "status": "ok",
            "rf": rf
        }
    except Exception as e:
        return {
            "status": "error",
            "message": str(e)
        }

def run(file_path):
    try:
        rf = pd.read_excel(file_path)
        print("Dosya başarıyla yüklendi.")
        menu(rf)
    except Exception as e:
        print(f"Dosya okuma hatası: {e}")
