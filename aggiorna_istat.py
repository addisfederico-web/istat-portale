"""Dati Istat per comune: anagrafica, confini, popolazione, bilancio demografico,
abitazioni (censimento permanente) e capacità ricettiva.

Parti (si possono eseguire singolarmente: python aggiorna_istat.py comuni popolazione ...):
  comuni       elenco ufficiale dei comuni attuali (codici Istat, catastali, NUTS, province)
  confini      confini generalizzati di comuni, province e regioni (GeoJSON WGS84), ultimo anno
  popolazione  popolazione residente al 1° gennaio per sesso e classi di età (dal 2019)
  bilancio     bilancio demografico annuale: nati, morti, iscritti, cancellati (dal 2019)
  abitazioni   abitazioni occupate e non occupate, titolo di godimento (censimento permanente)
  turismo      capacità degli esercizi ricettivi per comune (posti letto, esercizi)

Ogni parte scarica solo gli anni che mancano (lo stato è in dati/stato.json); i file
dell'ultimo anno vengono ricontrollati perché Istat a volte li ripubblica.
"""
from __future__ import annotations

import csv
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
COMUNI_URL = "https://www.istat.it/storage/codici-unita-amministrative/Elenco-comuni-italiani.csv"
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
    if r is None:
        raise RuntimeError("elenco comuni Istat non disponibile")
    righe = list(csv.reader(io.StringIO(r.content.decode("cp1252")), delimiter=";"))
    head = []
    for h in righe[0]:
        k = re.sub(r"\s+", " ", h.replace("\n", " ")).strip().lower()
        head.append(NOMI_COLONNE.get(k, re.sub(r"[^a-z0-9]+", "_", k).strip("_")))
    corpo = sorted((x for x in righe[1:] if len(x) == len(head)), key=lambda x: x[head.index("codice_istat")])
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


def scarica_sdmx(nome: str, flusso: str, stato: dict, a_blocchi: bool) -> None:
    """Scarica l'intero flusso (tutti gli anni) e lo salva così com'è in formato CSV SDMX
    ridotto alle colonne utili. a_blocchi=True: richieste per gruppi di 35 comuni."""
    nd = n_dimensioni(flusso)
    if nd < 2:
        print(f"{nome}: struttura non disponibile")
        return
    vuota = "." * (nd - 1)
    testi = []
    if not a_blocchi:
        t = sdmx(f"{SDMX}/data/{flusso}/{'A' + vuota}")
        if t is None:
            print(f"{nome}: non disponibile")
            return
        testi.append(t)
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
    righe, head = [], None
    for t in testi:
        rd = csv.reader(io.StringIO(t))
        h = next(rd, None)
        if not h:
            continue
        tieni = [i for i, c in enumerate(h) if c not in ("DATAFLOW",) and not c.startswith("NOTE_")]
        if head is None:
            head = [h[i] for i in tieni]
        righe += [[x[i] for i in tieni] for x in rd if len(x) == len(h) and x[h.index("OBS_VALUE")] != ""]
    if not righe:
        print(f"{nome}: nessun dato")
        return
    righe.sort()
    impronta = sha("\n".join(",".join(r) for r in righe).encode())
    if stato.get(nome, {}).get("sha256") == impronta:
        print(f"{nome}: invariato")
        return
    n = scrivi(DATI / nome / f"{nome}.csv", head, righe)
    i_t = head.index("TIME_PERIOD")
    anni = sorted({r[i_t] for r in righe})
    stato[nome] = {"flusso": flusso, "righe": n, "anni": f"{anni[0]}-{anni[-1]}", "sha256": impronta,
                   "aggiornato": str(date.today())}
    print(f"{nome}: {n} righe, anni {anni[0]}-{anni[-1]}")


def abitazioni(stato: dict) -> None:
    scarica_sdmx("abitazioni_occupate_non_occupate", "DF_DCSS_ABITAZIONI_TV_1", stato, a_blocchi=False)
    scarica_sdmx("abitazioni_titolo_godimento", "DF_DCSS_ABITAZIONI_TV_2", stato, a_blocchi=False)


def turismo(stato: dict) -> None:
    scarica_sdmx("capacita_ricettiva", "122_54_DF_DCSC_TUR_1", stato, a_blocchi=True)


PARTI = {"comuni": comuni, "confini": confini, "popolazione": popolazione, "bilancio": bilancio,
         "abitazioni": abitazioni, "turismo": turismo}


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
