"""Dati Istat per comune: anagrafica, confini, popolazione, bilancio demografico,
abitazioni (censimento permanente) e capacità ricettiva.

Parti (si possono eseguire singolarmente: python aggiorna_istat.py comuni popolazione ...):
  comuni       elenco ufficiale dei comuni attuali (codici Istat, catastali, NUTS, province)
  confini      confini generalizzati di comuni, province e regioni (GeoJSON WGS84), ultimo anno
  popolazione  popolazione residente al 1° gennaio per sesso e classi di età (dal 2019)
  bilancio     bilancio demografico annuale: nati, morti, iscritti, cancellati (dal 2019)
  abitazioni   abitazioni occupate e non occupate, titolo di godimento (censimento permanente)
  flussi       arrivi e presenze turistiche per comune (annuali per tipo di esercizio e residenza
               dei clienti, mensili), per provincia e paese di provenienza, serie Italia dal 1956
  pendolarismo matrici origine-destinazione degli spostamenti per lavoro e per studio (censimento 2021)
  imprese      unità locali delle imprese e addetti per comune e attività economica (ASIA, dal 2018)
  bes          BES dei territori: indicatori di benessere e qualità della vita per provincia
  geografia    altimetria, comuni litoranei, corone urbane, distanze e tempi in auto tra comuni
  nidi         nidi e servizi per la prima infanzia: posti, servizi comunali, indicatori
  previsioni   previsioni comunali della popolazione 2025-2050 (scenario mediano)
  prezzi_abitazioni  indice dei prezzi delle abitazioni (IPAB), nuove ed esistenti, trimestrale
  turismo      capacità degli esercizi ricettivi per comune (posti letto, esercizi)
  disoccupazione  occupati, in cerca di occupazione e tassi di disoccupazione per comune ed età
               (censimento permanente, dal 2018)

Ogni parte scarica solo gli anni che mancano (lo stato è in dati/stato.json); i file
dell'ultimo anno vengono ricontrollati perché Istat a volte li ripubblica.
"""
from __future__ import annotations

import csv
import gzip
import hashlib
import io
import json
import re
import sys
import time
import zipfile
from collections import defaultdict
from datetime import date, datetime, timezone
from pathlib import Path

import requests

UA = "Mozilla/5.0 (X11; Linux x86_64) dati-comuni/1.0"
DATI = Path("dati")
STATO_PATH = DATI / "stato.json"
S = requests.Session()
S.headers["User-Agent"] = UA
ANNO = date.today().year


def get(url: str, tentativi: int = 4, timeout: int = 300, **kw) -> requests.Response | None:
    for n in range(tentativi):
        try:
            r = S.get(url, timeout=timeout, **kw)
            if r.status_code == 200:
                return r
            if r.status_code == 404:
                return None
            print(f"  HTTP {r.status_code} {url}")
        except requests.RequestException as e:
            print(f"  errore {e}")
        time.sleep(10 * (n + 1))
    return None


def scrivi(path: Path, intestazione: list[str], righe) -> int:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    n = 0
    with tmp.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(intestazione)
        for r in righe:
            w.writerow(r)
            n += 1
    tmp.replace(path)
    return n


def sha(b: bytes) -> str:
    return hashlib.sha256(b).hexdigest()


# ---------------------------------------------------------------- comuni
# Istat aggiorna solo l'xlsx (permalink); il csv allo stesso indirizzo è fermo e non ha
# le variazioni recenti (per esempio la riforma delle province della Sardegna del 2025).
COMUNI_URL = "https://www.istat.it/storage/codici-unita-amministrative/Elenco-comuni-italiani.xlsx"
COMUNI_URL_CSV = "https://www.istat.it/storage/codici-unita-amministrative/Elenco-comuni-italiani.csv"
NOMI_COLONNE = {
    "codice regione": "codice_regione",
    "codice dell'unità territoriale sovracomunale (valida a fini statistici)": "codice_provincia",
    "codice provincia (storico)(1)": "codice_provincia_storico",
    "progressivo del comune (2)": "progressivo_comune",
    "codice comune formato alfanumerico": "codice_istat",
    "denominazione (italiana e straniera)": "comune_completo",
    "denominazione in italiano": "comune",
    "denominazione altra lingua": "comune_altra_lingua",
    "codice ripartizione geografica": "codice_ripartizione",
    "ripartizione geografica": "ripartizione",
    "denominazione regione": "regione",
    "denominazione dell'unità territoriale sovracomunale (valida a fini statistici)": "provincia",
    "tipologia di unità territoriale sovracomunale": "tipo_provincia",
    "flag comune capoluogo di provincia/città metropolitana/libero consorzio": "capoluogo",
    "sigla automobilistica": "sigla_provincia",
    "codice catastale del comune": "codice_catastale",
}


def comuni(stato: dict) -> None:
    r = get(COMUNI_URL)
    if r is not None:
        from openpyxl import load_workbook
        ws = load_workbook(io.BytesIO(r.content), read_only=True, data_only=True).worksheets[0]
        righe = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)).strip()
                    for v in row]
            if any(vals):
                righe.append(vals)
        # salta eventuali righe di titolo sopra l'intestazione
        i = next(n for n, x in enumerate(righe) if any(c.lower().startswith("codice regione") for c in x))
        righe = righe[i:]
        ncol = max(n for n, c in enumerate(righe[0]) if c) + 1
        righe = [x[:ncol] + [""] * (ncol - len(x)) for x in righe]
    else:
        print("  xlsx non disponibile, uso il csv (potrebbe non essere aggiornato)")
        r = get(COMUNI_URL_CSV)
        if r is None:
            raise RuntimeError("elenco comuni Istat non disponibile")
        righe = list(csv.reader(io.StringIO(r.content.decode("cp1252")), delimiter=";"))
    head = []
    for h in righe[0]:
        k = re.sub(r"\s+", " ", h.replace("\n", " ")).strip().lower()
        head.append(NOMI_COLONNE.get(k, re.sub(r"[^a-z0-9]+", "_", k).strip("_")))
    # nell'xlsx i codici possono essere numeri: rimette gli zeri iniziali
    zeri = {"codice_regione": 2, "codice_provincia": 3, "codice_provincia_storico": 3,
            "progressivo_comune": 3, "codice_istat": 6}
    for x in righe[1:]:
        for col, w in zeri.items():
            if col in head and len(x) == len(head) and x[head.index(col)].isdigit():
                x[head.index(col)] = x[head.index(col)].zfill(w)
    corpo = sorted((x for x in righe[1:] if len(x) == len(head)), key=lambda x: x[head.index("codice_istat")])
    if len(corpo) < 7000:
        raise RuntimeError(f"elenco comuni Istat incompleto ({len(corpo)} righe)")
    n = scrivi(DATI / "comuni" / "comuni_italiani.csv", head, corpo)
    stato["comuni"] = {"righe": n, "sha256": sha(r.content), "aggiornato": str(date.today())}
    print(f"comuni: {n}")


# ---------------------------------------------------------------- confini
CONFINI_URL = "https://www.istat.it/storage/cartografia/confini_amministrativi/generalizzati/{a}/Limiti0101{a}_g.zip"


def confini(stato: dict) -> None:
    import shapefile  # pyshp
    from pyproj import Transformer
    anno = next((a for a in range(ANNO + 1, ANNO - 4, -1) if (r := get(CONFINI_URL.format(a=a), tentativi=2))), None)
    if anno is None:
        print("confini: nessun file trovato")
        return
    impronta = sha(r.content)
    if stato.get("confini", {}).get("sha256") == impronta:
        print(f"confini {anno}: invariati")
        return
    z = zipfile.ZipFile(io.BytesIO(r.content))
    tr = None
    livelli = {"Com": "comuni", "ProvCM": "province", "Reg": "regioni"}
    for pref, nome in livelli.items():
        shp = next((n for n in z.namelist() if re.search(rf"/{pref}\d+_g_WGS84\.shp$", n)), None)
        if not shp:
            continue
        base = shp[:-4]
        prj = z.read(base + ".prj").decode()
        if tr is None:
            tr = Transformer.from_crs(prj, "EPSG:4326", always_xy=True)
        sf = shapefile.Reader(shp=io.BytesIO(z.read(base + ".shp")), dbf=io.BytesIO(z.read(base + ".dbf")),
                              shx=io.BytesIO(z.read(base + ".shx")), encoding="utf-8")
        campi = [f[0] for f in sf.fields[1:]]
        feats = []
        for sr in sf.iterShapeRecords():
            geo = sr.shape.__geo_interface__

            def conv(c):
                if isinstance(c[0], (int, float)):
                    x, y = tr.transform(c[0], c[1])
                    return [round(x, 5), round(y, 5)]
                return [conv(p) for p in c]
            feats.append({"type": "Feature", "properties": dict(zip(campi, sr.record)),
                          "geometry": {"type": geo["type"], "coordinates": conv(geo["coordinates"])}})
        out = DATI / "confini" / f"{nome}.geojson"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps({"type": "FeatureCollection", "anno": anno, "features": feats},
                                  ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
        print(f"confini {anno} {nome}: {len(feats)}")
    stato["confini"] = {"anno": anno, "sha256": impronta, "aggiornato": str(date.today())}


# ---------------------------------------------------------------- popolazione
POSAS_URL = "https://demo.istat.it/data/posas/POSAS_{a}_it_Comuni.zip"
CLASSI = [(0, 4), (5, 9), (10, 14), (15, 19), (20, 24), (25, 29), (30, 34), (35, 39), (40, 44), (45, 49),
          (50, 54), (55, 59), (60, 64), (65, 69), (70, 74), (75, 79), (80, 84), (85, 89), (90, 200)]


def popolazione(stato: dict) -> None:
    st = stato.setdefault("popolazione", {})
    for anno in range(2019, ANNO + 2):
        out = DATI / "popolazione" / f"popolazione_{anno}.csv"
        if out.exists() and str(anno) in st and anno < ANNO:
            continue
        r = get(POSAS_URL.format(a=anno), tentativi=2)
        if r is None:
            continue
        impronta = sha(r.content)
        if out.exists() and st.get(str(anno), {}).get("sha256") == impronta:
            continue
        z = zipfile.ZipFile(io.BytesIO(r.content))
        testo = z.read(next(n for n in z.namelist() if n.lower().endswith(".csv"))).decode("utf-8-sig", "replace")
        linee = testo.splitlines()
        inizio = next(i for i, l in enumerate(linee) if l.startswith('"Codice comune"') or l.startswith("Codice comune"))
        rd = csv.reader(linee[inizio:], delimiter=";")
        h = next(rd)
        i_m, i_f = h.index("Totale maschi"), h.index("Totale femmine")
        i_eta = h.index("Età")
        acc = defaultdict(lambda: {"nome": "", "m": [0] * len(CLASSI), "f": [0] * len(CLASSI), "eta_x_pop": 0})
        for x in rd:
            if len(x) <= i_f:
                continue
            try:
                eta = int(x[i_eta])
            except ValueError:
                continue
            if eta > 150:  # riga dei totali
                continue
            a = acc[x[0].zfill(6)]
            a["nome"] = x[1]
            k = next(j for j, (lo, hi) in enumerate(CLASSI) if lo <= eta <= hi)
            m, f = int(x[i_m] or 0), int(x[i_f] or 0)
            a["m"][k] += m
            a["f"][k] += f
            a["eta_x_pop"] += (eta + 0.5) * (m + f)
        nomi_cl = [f"{lo}_{hi}" if hi < 200 else f"{lo}_oltre" for lo, hi in CLASSI]
        head = ["anno", "codice_istat", "comune", "totale", "maschi", "femmine", "eta_media",
                "eta_0_14", "eta_15_64", "eta_65_oltre"] + [f"m_{c}" for c in nomi_cl] + [f"f_{c}" for c in nomi_cl]

        def righe():
            for cod in sorted(acc):
                a = acc[cod]
                m, f = sum(a["m"]), sum(a["f"])
                tot = m + f
                tot_cl = [a["m"][j] + a["f"][j] for j in range(len(CLASSI))]
                yield [anno, cod, a["nome"], tot, m, f, round(a["eta_x_pop"] / tot, 1) if tot else "",
                       sum(tot_cl[:3]), sum(tot_cl[3:13]), sum(tot_cl[13:])] + a["m"] + a["f"]
        n = scrivi(out, head, righe())
        st[str(anno)] = {"sha256": impronta, "comuni": n}
        print(f"popolazione {anno}: {n} comuni")


# ---------------------------------------------------------------- bilancio demografico
D7B_URL = "https://demo.istat.it/data/d7b/D7B{a}.csv.zip"
FLUSSI_D7B = ["Nati vivi", "Morti", "Saldo naturale", "Immigrati da altro comune", "Emigrati per altro comune",
              "Saldo migratorio interno", "Immigrati dall'estero", "Emigrati per l'estero",
              "Saldo migratorio con l'estero", "Unità in più/meno dovute a variazioni territoriali"]


def bilancio(stato: dict) -> None:
    st = stato.setdefault("bilancio", {})
    for anno in range(2019, ANNO + 1):
        out = DATI / "bilancio_demografico" / f"bilancio_{anno}.csv"
        if out.exists() and st.get(str(anno), {}).get("completo"):
            continue
        r = get(D7B_URL.format(a=anno), tentativi=2)
        if r is None:
            continue
        impronta = sha(r.content)
        if out.exists() and st.get(str(anno), {}).get("sha256") == impronta:
            continue
        z = zipfile.ZipFile(io.BytesIO(r.content))
        testo = z.read(next(n for n in z.namelist() if n.lower().endswith(".csv"))).decode("utf-8-sig", "replace")
        acc: dict[str, dict] = {}
        mesi = set()
        for x in csv.DictReader(io.StringIO(testo), delimiter=";"):
            if x.get("Sesso") != "Totale" or not (x.get("Codice comune") or "").strip():
                continue  # righe per sesso e totali provinciali senza codice comune
            mese = int(x["Mese"])
            if not 1 <= mese <= 12:
                continue  # righe riassuntive (mesi 13-15)
            cod = x["Codice comune"].zfill(6)
            mesi.add(mese)
            a = acc.setdefault(cod, {"comune": x["Comune"], "provincia": x["Provincia"], "regione": x["Regione"],
                                     "inizio": None, "fine": None, "mese_min": 99, "mese_max": 0,
                                     **{k: 0 for k in FLUSSI_D7B}})
            for k in FLUSSI_D7B:
                a[k] += int(x.get(k) or 0)
            if mese < a["mese_min"]:
                a["mese_min"], a["inizio"] = mese, x["Popolazione inizio periodo"]
            if mese > a["mese_max"]:
                a["mese_max"], a["fine"] = mese, x["Popolazione fine periodo"]
        completo = max(mesi) == 12 if mesi else False
        head = ["anno", "codice_istat", "comune", "provincia", "regione", "mesi", "popolazione_inizio",
                "nati", "morti", "saldo_naturale", "iscritti_da_altro_comune", "cancellati_per_altro_comune",
                "saldo_migratorio_interno", "iscritti_dall_estero", "cancellati_per_l_estero",
                "saldo_migratorio_estero", "variazioni_territoriali", "popolazione_fine"]
        n = scrivi(out, head, ([anno, c, a["comune"], a["provincia"], a["regione"], f"{a['mese_min']}-{a['mese_max']}",
                                a["inizio"]] + [a[k] for k in FLUSSI_D7B] + [a["fine"]] for c, a in sorted(acc.items())))
        st[str(anno)] = {"sha256": impronta, "comuni": n, "completo": completo, "ultimo_mese": max(mesi) if mesi else 0}
        print(f"bilancio {anno}: {n} comuni, mesi fino a {max(mesi) if mesi else '-'}")


# ---------------------------------------------------------------- SDMX (abitazioni, turismo)
SDMX = "https://esploradati.istat.it/SDMXWS/rest"
ACCEPT = {"Accept": "application/vnd.sdmx.data+csv;version=1.0.0"}
_ultima = [0.0]


def sdmx(url: str, timeout: int = 900, csv_dati: bool = True) -> str | None:
    """Istat: massimo 5 richieste al minuto per indirizzo, quindi almeno 15 s tra due richieste."""
    for n in range(3):
        attesa = 15 - (time.time() - _ultima[0])
        if attesa > 0:
            time.sleep(attesa)
        _ultima[0] = time.time()
        try:
            r = S.get(url, headers=ACCEPT if csv_dati else {}, timeout=timeout)
            if r.status_code == 200:
                return r.text
            print(f"  HTTP {r.status_code} {url[:160]}")
            if r.status_code in (400, 404, 422):
                return None
        except requests.RequestException as e:
            print(f"  errore {str(e)[:120]}")
        time.sleep(60)
    return None


def n_dimensioni(flusso: str) -> int:
    t = sdmx(f"{SDMX}/dataflow/IT1/{flusso}/latest?references=datastructure", csv_dati=False)
    return len(re.findall(r"<structure:Dimension ", t or "")) or 0


def codici_comuni() -> list[str]:
    p = DATI / "comuni" / "comuni_italiani.csv"
    with p.open(encoding="utf-8") as f:
        return [r["codice_istat"] for r in csv.DictReader(f)]


class _Righe:
    """Raccoglie le risposte CSV SDMX tenendo solo le colonne utili e le righe con un valore."""

    def __init__(self) -> None:
        self.righe: list[list[str]] = []
        self.head: list[str] | None = None

    def append(self, t: str) -> None:
        rd = csv.reader(io.StringIO(t))
        h = next(rd, None)
        if not h:
            return
        tieni = [i for i, c in enumerate(h) if c not in ("DATAFLOW",) and not c.startswith("NOTE_")]
        if self.head is None:
            self.head = [h[i] for i in tieni]
        i_v = h.index("OBS_VALUE")
        self.righe += [[x[i] for i in tieni] for x in rd if len(x) == len(h) and x[i_v] != ""]

    def __bool__(self) -> bool:
        return bool(self.righe)


def scarica_sdmx(nome: str, flusso: str, stato: dict, a_blocchi: bool, frequenza: str = "A",
                 per_anno: bool = False) -> None:
    """Scarica l'intero flusso (tutti gli anni) e lo salva così com'è in formato CSV SDMX
    ridotto alle colonne utili. a_blocchi=True: richieste per gruppi di 35 comuni.
    per_anno=True: un file compresso per anno (flussi che in un unico CSV supererebbero i 100 MB
    consentiti da GitHub per file)."""
    nd = n_dimensioni(flusso)
    if nd < 2:
        print(f"{nome}: struttura non disponibile")
        return
    vuota = "." * (nd - 1)
    testi = _Righe()  # ogni risposta viene ridotta subito alle righe utili: in memoria non restano i testi interi
    if not a_blocchi:
        t = sdmx(f"{SDMX}/data/{flusso}/{frequenza + vuota}")
        if t is not None:
            testi.append(t)
        else:  # flusso troppo grande per una sola richiesta: un anno alla volta
            print(f"  {nome}: scarico un anno alla volta")
            for anno in range(2000, date.today().year + 1):
                t = sdmx(f"{SDMX}/data/{flusso}/{frequenza + vuota}?startPeriod={anno}&endPeriod={anno}")
                if t and t.count("\n") > 1:
                    testi.append(t)
            if not testi:
                print(f"{nome}: non disponibile")
                return
    else:
        cod = codici_comuni()
        dopo = "." * (nd - 2)
        for i in range(0, len(cod), 35):
            blocco = "+".join(cod[i:i + 35])
            t = sdmx(f"{SDMX}/data/{flusso}/A.{blocco}{dopo}")
            if t:
                testi.append(t)
            if i % 700 == 0:
                print(f"  {nome}: {i}/{len(cod)} comuni")
    righe, head = testi.righe, testi.head
    if not righe:
        print(f"{nome}: nessun dato")
        return
    righe.sort()
    h = hashlib.sha256()
    for i, r in enumerate(righe):
        h.update((("\n" if i else "") + ",".join(r)).encode())
    impronta = h.hexdigest()
    if stato.get(nome, {}).get("sha256") == impronta:
        print(f"{nome}: invariato")
        return
    i_t = head.index("TIME_PERIOD")
    anni = sorted({r[i_t] for r in righe})
    if per_anno:
        cartella = DATI / nome
        cartella.mkdir(parents=True, exist_ok=True)
        for vecchio in list(cartella.glob(f"{nome}*.csv")) + list(cartella.glob(f"{nome}_*.csv.gz")):
            vecchio.unlink()
        n = 0
        for anno in anni:
            out = cartella / f"{nome}_{anno}.csv.gz"
            with gzip.GzipFile(out, "wb", mtime=0) as g, io.TextIOWrapper(g, encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(head)
                for r in righe:
                    if r[i_t] == anno:
                        w.writerow(r)
                        n += 1
    else:
        n = scrivi(DATI / nome / f"{nome}.csv", head, righe)
    stato[nome] = {"flusso": flusso, "righe": n, "anni": f"{anni[0]}-{anni[-1]}", "sha256": impronta,
                   "aggiornato": str(date.today())}
    print(f"{nome}: {n} righe, anni {anni[0]}-{anni[-1]}")


def abitazioni(stato: dict) -> None:
    scarica_sdmx("abitazioni_occupate_non_occupate", "DF_DCSS_ABITAZIONI_TV_1", stato, a_blocchi=False)
    scarica_sdmx("abitazioni_titolo_godimento", "DF_DCSS_ABITAZIONI_TV_2", stato, a_blocchi=False)


def turismo(stato: dict) -> None:
    scarica_sdmx("capacita_ricettiva", "122_54_DF_DCSC_TUR_1", stato, a_blocchi=True, per_anno=True)



# ------------------------------------------------------------ flussi turistici (arrivi e presenze)
FLUSSI_URL = "https://esploradati.istat.it/databrowser/DWL/Servizi/DCSC_Occupancy_in_collective_accommodation.zip"


def _slug(t) -> str:
    t = str(t or "").split("/")[0].lower()
    t = t.replace("extra-alberghieri", "extralberghieri").replace("non residenti", "non_residenti")
    return re.sub(r"[^a-z0-9]+", "_", t).strip("_")


def _foglio(ws, righe_testata: int, inizio: int = 8):
    """Legge un foglio Istat con più righe di intestazione (celle unite) e restituisce
    intestazione piatta e righe. Le celle '(*)' (dato riservato) diventano vuote."""
    rows = ws.iter_rows(values_only=True)
    testata, sopra = [], []
    for row in rows:
        if row and row[0] is not None and str(row[0]).strip().lower().startswith("anno"):
            testata = list(row)
            break
        sopra.append(list(row))
    sopra = sopra[-(righe_testata - 1):] if righe_testata > 1 else []
    for r in sopra:  # riempimento delle celle unite verso destra
        ult = None
        for i, v in enumerate(r):
            if v is not None and str(v).strip():
                ult = v
            elif i >= inizio:
                r[i] = ult
    head = []
    for i, v in enumerate(testata):
        parti = [_slug(r[i]) for r in sopra if i < len(r) and i >= inizio and r[i]] + [_slug(v) if v else "flag"]
        head.append("_".join(x for x in parti if x))
    ren = {"anno": "anno", "cod_reg": "codice_regione", "regione": "regione", "cod_prov": "codice_provincia",
           "cod_pro": "codice_provincia", "provincia": "provincia", "comune": "comune",
           "cod_istat": "codice_istat", "flags": "flag", "flag": "flag", "cre": "codice_residenza",
           "residenza": "residenza"}
    head = [ren.get(h, h) for h in head]
    corpo = []
    for row in rows:
        if not row or row[0] is None or not str(row[0]).strip()[:4].isdigit():
            continue
        corpo.append(["" if v is None or "*" in str(v) or str(v).strip() == "-" else str(v).strip() for v in row[:len(head)]])
    return head, corpo


def flussi(stato: dict) -> None:
    import openpyxl
    r = get(FLUSSI_URL, timeout=600)
    if r is None:
        print("flussi turistici: non disponibile")
        return
    impronta = sha(r.content)
    if stato.get("flussi_turistici", {}).get("sha256") == impronta:
        print("flussi turistici: invariati")
        return
    z = zipfile.ZipFile(io.BytesIO(r.content))
    uscite = {"comunali annuali": ("flussi_comuni_annuali", 3, 8), "comunali mensili": ("flussi_comuni_mensili", 2, 8),
              "per provenienza": ("flussi_province_provenienza", 2, 7), "italia": ("flussi_italia_serie_storica", 3, 1)}
    info = {"sha256": impronta, "aggiornato": str(date.today())}
    for nome in z.namelist():
        wb = openpyxl.load_workbook(io.BytesIO(z.read(nome)), read_only=True)
        for ws in wb.worksheets:
            chiave = next((k for k in uscite if k in ws.title.lower()), None)
            if not chiave:
                continue
            file, nt, inizio = uscite[chiave]
            if chiave == "italia":
                head, corpo = _foglio_italia(ws)
            else:
                head, corpo = _foglio(ws, nt, inizio)
            n = scrivi(DATI / "turismo" / f"{file}.csv", head, corpo)
            anni = sorted({c[0] for c in corpo})
            info[file] = {"righe": n, "anni": f"{anni[0]}-{anni[-1]}" if anni else ""}
            print(f"{file}: {n} righe, anni {info[file]['anni']}")
    stato["flussi_turistici"] = info


def _foglio_italia(ws):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    i = next(k for k, r in enumerate(rows) if r and r[0] and str(r[0]).lower().startswith("anni"))
    sopra = [rows[i][:], rows[i + 1][:]]
    for r in sopra:
        ult = None
        for k, v in enumerate(r):
            if k == 0:
                continue
            if v is not None and str(v).strip():
                ult = v
            else:
                r[k] = ult
    head = ["anno"] + ["_".join(_slug(x) for x in (sopra[0][k], sopra[1][k], rows[i + 2][k]) if x)
                       for k in range(1, len(rows[i + 2])) if rows[i + 2][k]]
    corpo = [["" if v is None or str(v).strip() == "-" else str(v).strip() for v in r[:len(head)]]
             for r in rows[i + 3:] if r and r[0] is not None and str(r[0]).strip()[:4].isdigit()]
    return head, corpo


# ------------------------------------------------------------ pendolarismo (matrici origine-destinazione)
PENDOLARISMO_URL = "https://esploradati.istat.it/databrowser/DWL/PERMPOP/MATPEN/matrix_pendo{motivo}_{anno}.zip"


def pendolarismo(stato: dict) -> None:
    """Matrici del censimento permanente: per ogni coppia comune di residenza - comune di
    destinazione, persone che si spostano per lavoro o studio. Salvate compresse (.csv.gz)."""
    st = stato.setdefault("pendolarismo", {})
    for motivo in ("lavoro", "studio"):
        for anno in range(2021, date.today().year + 1):  # edizioni del censimento permanente
            url = PENDOLARISMO_URL.format(motivo=motivo.upper(), anno=anno)
            z_r = get(url, tentativi=1, timeout=900)
            if z_r is None or z_r.content[:2] != b"PK":
                continue
            impronta = sha(z_r.content)
            if st.get(url, {}).get("sha256") == impronta:
                print(f"pendolarismo {motivo}: invariato")
                continue
            z = zipfile.ZipFile(io.BytesIO(z_r.content))
            print(f"pendolarismo {motivo} {anno}: {z.namelist()}")
            for nome in z.namelist():
                if not nome.lower().endswith((".csv", ".txt")):
                    continue
                b = z.read(nome)
                t = next((b.decode(e) for e in ("utf-8-sig", "cp1252") if _decodifica_ok(b, e)), b.decode("latin-1"))
                base = re.sub(r"[^a-z0-9]+", "_", Path(nome).stem.lower()).strip("_")
                out = DATI / "pendolarismo" / f"{motivo}_{anno}_{base}.csv.gz"
                out.parent.mkdir(parents=True, exist_ok=True)
                with gzip.open(out, "wt", encoding="utf-8", newline="") as f:
                    f.write(t.replace("\r\n", "\n"))
                print(f"pendolarismo {motivo}: {out.name} {t.count(chr(10))} righe")
            st[url] = {"sha256": impronta, "aggiornato": str(date.today())}


def _decodifica_ok(b: bytes, enc: str) -> bool:
    try:
        b.decode(enc)
        return True
    except UnicodeDecodeError:
        return False


# ------------------------------------------------------------ imprese e addetti (ASIA unità locali)
ASIA = "183_1163_DF_DICA_ASIAULP_TERRIFDATA_7"


def imprese(stato: dict) -> None:
    """Unità locali delle imprese attive e addetti per comune e attività economica (ATECO a 2 cifre),
    un file per anno. Misura il tessuto economico e il lavoro sul territorio."""
    st = stato.setdefault("imprese", {})
    ultimo = date.today().year - 1
    for anno in range(2018, ultimo + 1):
        out = DATI / "imprese" / f"imprese_{anno}.csv.gz"
        if out.exists() and str(anno) in st and anno < ultimo - 1:
            continue
        t = sdmx(f"{SDMX}/data/{ASIA}/A..LU+LUEMPDAA..TOTAL?startPeriod={anno}&endPeriod={anno}", timeout=1200)
        if not t:
            print(f"imprese {anno}: non disponibile")
            continue
        rd = csv.reader(io.StringIO(t))
        h = next(rd, [])
        try:
            i_a, i_t, i_n, i_v = (h.index(c) for c in ("REF_AREA", "DATA_TYPE", "ECON_ACTIVITY_NACE_2007", "OBS_VALUE"))
        except ValueError:
            print(f"imprese {anno}: intestazione inattesa {h[:10]}")
            continue
        acc = defaultdict(dict)
        for x in rd:
            if len(x) != len(h) or not re.fullmatch(r"\d{6}", x[i_a]) or x[i_v] == "":
                continue
            acc[(x[i_a], x[i_n])][x[i_t]] = x[i_v]
        if not acc:
            print(f"imprese {anno}: nessun dato")
            continue
        impronta = sha(repr(sorted(acc.items())).encode())
        if st.get(str(anno), {}).get("sha256") == impronta and out.exists():
            print(f"imprese {anno}: invariato")
            continue
        out.parent.mkdir(parents=True, exist_ok=True)
        with gzip.GzipFile(out, "wb", mtime=0) as g, io.TextIOWrapper(g, encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(["anno", "codice_istat", "ateco", "unita_locali", "addetti"])
            for (com, ateco), v in sorted(acc.items()):
                w.writerow([anno, com, "TOTALE" if ateco == "0010" else ateco, v.get("LU", ""), v.get("LUEMPDAA", "")])
        st[str(anno)] = {"sha256": impronta, "righe": len(acc), "comuni": len({k[0] for k in acc})}
        print(f"imprese {anno}: {len(acc)} righe, {st[str(anno)]['comuni']} comuni")


# ------------------------------------------------------------ utilità: fogli Excel -> CSV
def _xlsx_in_csv(b: bytes, cartella: Path, prefisso: str) -> list[str]:
    """Ogni foglio del file Excel diventa un CSV (righe vuote tolte, valori così come sono)."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(b), read_only=True, data_only=True)
    scritti = []
    for ws in wb.worksheets:
        righe = [["" if v is None else str(v).strip() for v in r] for r in ws.iter_rows(values_only=True)]
        righe = [r for r in righe if any(r)]
        if not righe:
            continue
        nome = f"{prefisso}_{re.sub(r'[^a-z0-9]+', '_', ws.title.lower()).strip('_')}.csv" if len(wb.worksheets) > 1 else f"{prefisso}.csv"
        cartella.mkdir(parents=True, exist_ok=True)
        with (cartella / nome).open("w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerows(righe)
        scritti.append(nome)
    return scritti


# ------------------------------------------------------------ BES dei territori (qualità della vita per provincia)
def bes(stato: dict) -> None:
    """Indicatori del Benessere equo e sostenibile per provincia (salute, istruzione, lavoro, reddito,
    sicurezza, ambiente, servizi...): ultima edizione pubblicata, serie storiche incluse."""
    st = stato.setdefault("bes", {})
    for anno in range(date.today().year, 2023, -1):
        r = get(f"https://www.istat.it/notizia/bes-dei-territori-edizione-{anno}/", tentativi=1)
        if r is None:
            continue
        link = re.findall(r'href="(https://www\.istat\.it/wp-content/uploads/[^"]+\.zip)"', r.text)
        if not link:
            continue
        z_r = get(link[0], timeout=600)
        if z_r is None:
            continue
        impronta = sha(z_r.content)
        if st.get("sha256") == impronta:
            print(f"BES {anno}: invariato")
            return
        z = zipfile.ZipFile(io.BytesIO(z_r.content))
        scritti = []
        for n in z.namelist():
            if n.lower().endswith(".xlsx"):
                base = re.sub(r"[^a-z0-9]+", "_", Path(n).stem.lower()).strip("_")
                scritti += _xlsx_in_csv(z.read(n), DATI / "bes", base)
        stato["bes"] = {"edizione": anno, "sha256": impronta, "file": scritti, "aggiornato": str(date.today())}
        print(f"BES edizione {anno}: {scritti}")
        return
    print("BES: nessuna edizione trovata")


# ------------------------------------------------------------ geografia dei comuni e distanze
GEOGRAFIA = "https://www.istat.it/classificazione/principali-statistiche-geografiche-sui-comuni/"
DISTANZE = "https://www.istat.it/notizia/matrici-di-contiguita-distanza-e-pendolarismo/"


def geografia(stato: dict) -> None:
    """Altimetria, fasce altimetriche, comuni litoranei, corone urbane (poli e cinture) e matrici
    delle distanze (km e minuti in auto) tra comuni, per regione."""
    st = stato.setdefault("geografia", {})
    r = get(GEOGRAFIA, tentativi=2)
    if r is not None:
        for url in sorted(set(re.findall(r'href="(https://www\.istat\.it/wp-content/uploads/[^"]+\.xlsx)"', r.text))):
            f_r = get(url)
            if f_r is None:
                continue
            impronta = sha(f_r.content)
            base = re.sub(r"_?(al|dal)?_?\d{2}_\d{2}_\d{4}.*$", "", re.sub(r"[^a-z0-9]+", "_", Path(url).stem.lower())).strip("_")
            if st.get(base, {}).get("sha256") == impronta:
                continue
            scritti = _xlsx_in_csv(f_r.content, DATI / "geografia", base)
            st[base] = {"url": url, "sha256": impronta, "file": scritti}
            print(f"geografia {base}: {scritti}")
    r = get(DISTANZE, tentativi=2)
    if r is not None:
        for rel in sorted(set(re.findall(r'href="([^"]*/matrici_distanze/[^"]+\.zip)"', r.text))):
            url = rel if rel.startswith("http") else "https://www.istat.it" + rel
            regione = Path(url).stem.lower()
            z_r = get(url, timeout=600)
            if z_r is None:
                continue
            impronta = sha(z_r.content)
            if st.get(f"distanze_{regione}", {}).get("sha256") == impronta:
                continue
            z = zipfile.ZipFile(io.BytesIO(z_r.content))
            scritti = []
            for n in z.namelist():
                if n.lower().endswith((".csv", ".txt")):
                    out = DATI / "distanze" / f"{regione}_{re.sub(r'[^a-z0-9]+', '_', Path(n).stem.lower()).strip('_')}.csv.gz"
                    out.parent.mkdir(parents=True, exist_ok=True)
                    b = z.read(n)
                    t = next((b.decode(e) for e in ("utf-8-sig", "cp1252") if _decodifica_ok(b, e)), b.decode("latin-1"))
                    with gzip.GzipFile(out, "wb", mtime=0) as g:
                        g.write(t.replace("\r\n", "\n").encode("utf-8"))
                    scritti.append(out.name)
                elif n.lower().endswith(".xlsx"):
                    scritti += _xlsx_in_csv(z.read(n), DATI / "distanze", f"{regione}_{Path(n).stem.lower()}")
            st[f"distanze_{regione}"] = {"sha256": impronta, "contenuto": z.namelist()[:20], "file": scritti}
            print(f"distanze {regione}: {z.namelist()[:10]}")


def nidi(stato: dict) -> None:
    """Nidi e servizi integrativi per la prima infanzia: servizi e posti autorizzati sul territorio
    e servizi offerti dai comuni (iscritti, spesa), per provincia e comune."""
    scarica_sdmx("nidi_servizi_territorio", "47_850_DF_DCIS_SERVSOCEDU1_6", stato, a_blocchi=False)
    scarica_sdmx("nidi_servizi_comunali", "47_850_DF_DCIS_SERVSOCEDU1_3", stato, a_blocchi=False)
    scarica_sdmx("nidi_indicatori_province", "47_850_DF_DCIS_SERVSOCEDU1_1", stato, a_blocchi=False)


def previsioni(stato: dict) -> None:
    """Previsioni comunali della popolazione 2025-2050 (scenario mediano): indicatori strutturali
    (popolazione, età media, indice di vecchiaia...) e componenti del bilancio demografico."""
    scarica_sdmx("previsioni_indicatori", "165_1245_DF_DCIS_PREVCOM_4", stato, a_blocchi=False)
    scarica_sdmx("previsioni_bilancio", "165_1245_DF_DCIS_PREVCOM_2", stato, a_blocchi=False)




def prezzi_abitazioni(stato: dict) -> None:
    """Indice dei prezzi delle abitazioni (IPAB, Istat): abitazioni nuove ed esistenti, trimestrale,
    Italia e ripartizioni / grandi comuni dove disponibili."""
    flussi = []
    t = sdmx(f"{SDMX}/dataflow/IT1/all/latest", csv_dati=False) or ""
    for m in re.finditer(r'<structure:Dataflow [^>]*id="(143_497[^"]*)"[^>]*>(.*?)</structure:Dataflow>', t, re.S):
        nome = re.findall(r'<common:Name xml:lang="it">([^<]+)', m.group(2))
        flussi.append((m.group(1), nome[0] if nome else m.group(1)))
    print(f"IPAB: flussi {flussi}")
    for fid, nome in flussi:
        if not fid.startswith("143_497_DF"):
            continue
        breve = re.sub(r"[^a-z0-9]+", "_", nome.lower()).strip("_")[:50]
        scarica_sdmx(f"ipab_{breve}", fid, stato, a_blocchi=False, frequenza="")


def foi(stato: dict) -> None:
    """Indice FOI (prezzi al consumo per le famiglie di operai e impiegati), Italia, mensile: indice generale
    e indice senza tabacchi, con variazione sul mese precedente e sullo stesso mese dell'anno prima.
    La variazione annua del FOI senza tabacchi è quella usata per l'aggiornamento ISTAT dei canoni d'affitto
    (di solito al 75% o al 100%). Flussi "Foi - mensili ... Ecoicop 2" trovati per nome: il più recente
    (base 2025) ha la precedenza, quello storico (basi 1995, 2010, 2015) copre i mesi precedenti."""
    t = sdmx(f"{SDMX}/dataflow/IT1/all/latest", csv_dati=False) or ""
    flussi = []
    for m in re.finditer(r'<structure:Dataflow [^>]*id="([^"]+)"[^>]*>(.*?)</structure:Dataflow>', t, re.S):
        nomi = re.findall(r'<common:Name xml:lang="it">([^<]+)', m.group(2))
        nome = (nomi[0] if nomi else "").lower()
        if nome.startswith("foi") and "mensili" in nome and "ecoicop 2" in nome and "_DF_" in m.group(1):
            anni = [int(a) for a in re.findall(r"(?:19|20)\d\d", nome)]
            flussi.append((max(anni) if anni else 0, m.group(1), nome))
    flussi.sort(reverse=True)  # prima il più recente
    print(f"FOI: flussi {[f[1] for f in flussi]}")
    misure = {"4": "indice", "6": "var_mensile_pct", "7": "var_annua_pct"}
    serie = {"00": "generale", "00ST": "senza_tabacchi"}
    righe: dict[tuple[str, str], dict] = {}
    for _, fid, nome in flussi:
        testo = sdmx(f"{SDMX}/data/{fid}/M.IT...00+00ST")
        if not testo:
            continue
        for r in csv.DictReader(io.StringIO(testo)):
            if r.get("MEASURE") not in misure or r.get("ECOICOP_2") not in serie or not r.get("OBS_VALUE"):
                continue
            k = (r["TIME_PERIOD"], serie[r["ECOICOP_2"]])
            base = re.findall(r"base (\d{4})", nome)
            riga = righe.setdefault(k, {"periodo": k[0], "serie": k[1], "base": base[0] if base else "",
                                        "flusso": fid})
            if riga["flusso"] != fid:
                continue  # il mese c'è già nel flusso più recente
            riga[misure[r["MEASURE"]]] = r["OBS_VALUE"]
    if not righe:
        print("FOI: nessun dato")
        return
    ordinate = [righe[k] for k in sorted(righe)]
    campi = ["periodo", "serie", "indice", "var_mensile_pct", "var_annua_pct", "base", "flusso"]
    h = hashlib.sha256(json.dumps(ordinate, sort_keys=True).encode()).hexdigest()
    if stato.get("foi", {}).get("sha256") == h:
        print("FOI: invariato")
        return
    n = scrivi(DATI / "foi" / "foi_italia.csv", campi, [[r.get(c, "") for c in campi] for r in ordinate])
    stato["foi"] = {"flussi": [f[1] for f in flussi], "righe": n, "dal": ordinate[0]["periodo"],
                    "al": ordinate[-1]["periodo"], "sha256": h, "aggiornato": str(date.today())}
    print(f"FOI: {n} righe, {ordinate[0]['periodo']} - {ordinate[-1]['periodo']}")


def permessi(stato: dict) -> None:
    """Permessi di costruire (Istat): abitazioni e superfici autorizzate per nuovi fabbricati residenziali
    e non residenziali. Tutti i flussi del tema, trovati per nome (gli identificativi cambiano tra edizioni)."""
    flussi = []
    t = sdmx(f"{SDMX}/dataflow/IT1/all/latest", csv_dati=False) or ""
    for m in re.finditer(r'<structure:Dataflow [^>]*id="([^"]+)"[^>]*>(.*?)</structure:Dataflow>', t, re.S):
        nome = re.findall(r'<common:Name xml:lang="it">([^<]+)', m.group(2))
        nome = nome[0] if nome else m.group(1)
        # solo i permessi di costruire (non i permessi di soggiorno né altri flussi con "PERM" nel codice)
        if "DCSC_PERM" in m.group(1).upper() or re.search(r"permess\w* di costruire", nome, re.I):
            flussi.append((m.group(1), nome))
    print(f"Permessi di costruire: flussi {flussi}")
    for fid, nome in flussi:
        breve = re.sub(r"[^a-z0-9]+", "_", nome.lower()).strip("_")[:50]
        scarica_sdmx(f"permessi_{breve}", fid, stato, a_blocchi=False, frequenza="")
    permessi_territorio(stato)


def permessi_territorio(stato: dict) -> None:
    """Tavole annuali "Statistiche sui permessi di costruire" (dettaglio per regione e provincia):
    i flussi SDMX hanno solo il totale Italia. Ultima edizione pubblicata, un CSV per foglio."""
    st = stato.get("permessi_territorio", {})
    for anno in range(date.today().year, 2020, -1):
        r = get(f"https://www.istat.it/tavole-di-dati/statistiche-sui-permessi-di-costruire-anno-{anno}/", tentativi=1)
        if r is None:
            continue
        link = sorted(set(re.findall(r'href="(https://www\.istat\.it/wp-content/uploads/[^"]+\.(?:xlsx|zip))"', r.text)))
        if not link:
            continue
        print(f"Permessi per territorio, anno {anno}: {link}")
        contenuti = []
        for u in link:
            x = get(u, timeout=600)
            if x is not None:
                contenuti.append((u, x.content))
        impronta = sha(b"".join(c for _, c in contenuti))
        if st.get("sha256") == impronta:
            print("Permessi per territorio: invariati")
            return
        cartella = DATI / "permessi_territorio"
        for vecchio in cartella.glob("*.csv") if cartella.exists() else []:
            vecchio.unlink()
        scritti = []
        for u, c in contenuti:
            base = re.sub(r"[^a-z0-9]+", "_", Path(u).stem.lower()).strip("_")[:40]
            if u.endswith(".zip"):
                z = zipfile.ZipFile(io.BytesIO(c))
                for n in z.namelist():
                    if n.lower().endswith(".xlsx"):
                        try:
                            scritti += _xlsx_in_csv(z.read(n), cartella,
                                                    re.sub(r"[^a-z0-9]+", "_", Path(n).stem.lower())[:40])
                        except Exception as e:  # es. vecchio formato .xls con estensione .xlsx
                            print(f"  {n}: non leggibile ({e})")
            else:
                scritti += _xlsx_in_csv(c, cartella, base)
        stato["permessi_territorio"] = {"anno": anno, "sha256": impronta, "file": scritti, "aggiornato": str(date.today())}
        print(f"Permessi per territorio {anno}: {len(scritti)} tabelle")
        return
    print("Permessi per territorio: nessuna edizione trovata")


DISOCC_FLUSSO = "DF_DCSS_ISTR_LAV_PEN_2_TV_3"  # censimento permanente: pop. 15+ per condizione professionale ed età, comuni
DISOCC_STATI = {"1": "occupati", "12": "in_cerca", "22": "forze_lavoro", "99": "popolazione"}


def _tasso(num: float, den: float) -> str:
    return f"{100 * num / den:.2f}" if den > 0 else ""


def disoccupazione(stato: dict) -> None:
    """Occupati, persone in cerca di occupazione, forze di lavoro e tassi di disoccupazione,
    occupazione e attività per comune e classe di età (censimento permanente della popolazione,
    un anno alla volta). Sesso: totale."""
    nd = n_dimensioni(DISOCC_FLUSSO)
    if nd != 10:
        print(f"disoccupazione: struttura cambiata ({nd} dimensioni), controllare il flusso")
        return
    # FREQ.REF_AREA.INDICATOR.GENDER.AGE_NOCLASS.CITIZENSHIP.EDU_ATTAIN.CUR_ACT_STAT.LOC_DEST.REAS_COMMUTING
    chiave = "A..RESPOP_AV.T..TOTAL.ALL." + "+".join(DISOCC_STATI) + ".ALL.ALL"
    comuni_ok = set(codici_comuni())
    valori: dict[tuple, dict] = defaultdict(dict)  # (codice, anno, eta) -> {stato: valore}
    for anno in range(2018, ANNO + 1):
        t = sdmx(f"{SDMX}/data/{DISOCC_FLUSSO}/{chiave}?startPeriod={anno}&endPeriod={anno}")
        if not t or t.count("\n") < 2:
            continue
        rd = csv.DictReader(io.StringIO(t))
        n = 0
        for r in rd:
            area = r["REF_AREA"]
            if len(area) != 6 or not area.isdigit() or r["OBS_VALUE"] == "":
                continue
            valori[(area, r["TIME_PERIOD"], r["AGE_NOCLASS"])][DISOCC_STATI[r["CUR_ACT_STAT"]]] = float(r["OBS_VALUE"])
            n += 1
        print(f"  disoccupazione {anno}: {n} valori")
    if not valori:
        print("disoccupazione: nessun dato")
        return
    righe = []
    for (cod, anno, eta), v in valori.items():
        occ, cerca = v.get("occupati", 0.0), v.get("in_cerca", 0.0)
        fl = v.get("forze_lavoro", occ + cerca)
        pop = v.get("popolazione", 0.0)
        righe.append([cod, anno, eta, round(occ), round(cerca), round(fl), round(pop),
                      _tasso(cerca, fl), _tasso(occ, pop), _tasso(fl, pop),
                      "" if cod in comuni_ok else "codice non più in uso"])
    righe.sort()
    intest = ["codice_istat", "anno", "eta", "occupati", "in_cerca_occupazione", "forze_lavoro",
              "popolazione_15_anni_e_piu", "tasso_disoccupazione", "tasso_occupazione", "tasso_attivita", "nota"]
    impronta = hashlib.sha256(repr(righe).encode()).hexdigest()
    if stato.get("disoccupazione", {}).get("sha256") == impronta:
        print("disoccupazione: invariato")
        return
    cartella = DATI / "disoccupazione"
    tot = [r for r in righe if r[2] == "Y_GE15"]
    scrivi(cartella / "disoccupazione_comuni.csv", intest, tot)
    out = cartella / "disoccupazione_comuni_eta.csv.gz"
    out.parent.mkdir(parents=True, exist_ok=True)
    with gzip.GzipFile(out, "wb", mtime=0) as g, io.TextIOWrapper(g, encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(intest)
        w.writerows(righe)
    anni = sorted({r[1] for r in righe})
    stato["disoccupazione"] = {"flusso": DISOCC_FLUSSO, "righe": len(righe), "anni": f"{anni[0]}-{anni[-1]}",
                               "classi_eta": sorted({r[2] for r in righe}), "sha256": impronta,
                               "aggiornato": str(date.today())}
    print(f"disoccupazione: {len(tot)} righe comune/anno, {len(righe)} con le classi di età, anni {anni[0]}-{anni[-1]}")


PARTI = {"comuni": comuni, "confini": confini, "popolazione": popolazione, "bilancio": bilancio,
         "abitazioni": abitazioni, "flussi": flussi, "pendolarismo": pendolarismo, "imprese": imprese, "bes": bes, "geografia": geografia, "nidi": nidi, "previsioni": previsioni, "prezzi_abitazioni": prezzi_abitazioni, "foi": foi, "turismo": turismo,
         "permessi": permessi, "disoccupazione": disoccupazione}


def main() -> int:
    scelte = sys.argv[1:] or list(PARTI)
    stato = json.loads(STATO_PATH.read_text(encoding="utf-8")) if STATO_PATH.exists() else {}
    errori = 0
    for p in scelte:
        print(f"== {p}", flush=True)
        try:
            PARTI[p](stato)
        except Exception as e:  # una parte che fallisce non blocca le altre
            print(f"ERRORE in {p}: {e}")
            errori += 1
        STATO_PATH.parent.mkdir(parents=True, exist_ok=True)
        STATO_PATH.write_text(json.dumps(stato, indent=1, ensure_ascii=False), encoding="utf-8")
    return 1 if errori == len(scelte) else 0


if __name__ == "__main__":
    sys.exit(main())
