# istat-portale

Dati Istat per comune, aggiornati in automatico ogni mese da GitHub Actions.

## File

| File | Contenuto | Storico |
|---|---|---|
| `dati/comuni/comuni_italiani.csv` | Elenco ufficiale dei comuni: codice Istat, codice catastale, provincia, sigla, regione, NUTS | situazione attuale |
| `dati/confini/comuni.geojson`, `province.geojson`, `regioni.geojson` | Confini generalizzati (WGS84) | ultimo anno pubblicato |
| `dati/popolazione/popolazione_ANNO.csv` | Popolazione al 1° gennaio: totale, maschi, femmine, età media, 0-14 / 15-64 / 65+, classi quinquennali per sesso | dal 2019 |
| `dati/bilancio_demografico/bilancio_ANNO.csv` | Nati, morti, iscritti e cancellati (altro comune ed estero), popolazione inizio/fine anno | dal 2019 (`mesi` indica i mesi disponibili per l'anno in corso) |
| `dati/abitazioni_occupate_non_occupate/*.csv` | Abitazioni occupate e non occupate per comune (censimento permanente) | anni del censimento permanente |
| `dati/abitazioni_titolo_godimento/*.csv` | Abitazioni in proprietà, in affitto, altro titolo, per comune | anni del censimento permanente |
| `dati/capacita_ricettiva/capacita_ricettiva_<anno>.csv.gz` | Esercizi ricettivi, posti letto, camere per comune e tipo di struttura (un file compresso per anno) | tutti gli anni disponibili |
| `dati/turismo/flussi_comuni_annuali.csv` | Arrivi e presenze turistiche per comune: residenti/non residenti, alberghiero/extralberghiero (vuoto = dato riservato) | anni pubblicati da Istat |
| `dati/turismo/flussi_comuni_mensili.csv` | Arrivi e presenze per comune e mese (stagionalità) | anni pubblicati da Istat |
| `dati/turismo/flussi_province_provenienza.csv` | Arrivi e presenze per provincia, tipo di struttura e paese di provenienza | dal 2019 |
| `dati/turismo/flussi_italia_serie_storica.csv` | Arrivi e presenze in Italia | dal 1956 |
| `dati/pendolarismo/lavoro_*.csv.gz`, `studio_*.csv.gz` | Matrici del pendolarismo: persone che si spostano ogni giorno dal comune di residenza al comune di lavoro o di studio (formato originale Istat, compresso) | censimento permanente 2021 |
| `dati/imprese/imprese_<anno>.csv.gz` | Unità locali delle imprese attive e addetti (media annua) per comune e attività economica ATECO a 2 cifre (`TOTALE` = tutte) | dal 2018 |
| `dati/bes/*.csv` | BES dei territori: indicatori di benessere e qualità della vita per provincia (salute, istruzione, lavoro, reddito, sicurezza, ambiente, servizi), con metadati | ultima edizione, serie storiche incluse |
| `dati/geografia/*.csv` | Altimetria e fasce altimetriche dei comuni, corone urbane (poli e comuni di cintura) | ultima classificazione |
| `dati/distanze/*` | Matrici delle distanze in km e dei tempi di percorrenza in auto tra comuni, per regione | ultima versione |
| `dati/nidi_servizi_territorio/*.csv`, `dati/nidi_servizi_comunali/*.csv`, `dati/nidi_indicatori_province/*.csv` | Nidi e servizi per la prima infanzia: servizi e posti autorizzati, servizi offerti dai comuni, indicatori (posti ogni 100 bambini) | anni educativi disponibili |
| `dati/previsioni_indicatori/*.csv`, `dati/previsioni_bilancio/*.csv` | Previsioni comunali della popolazione (scenario mediano): popolazione, struttura per età, nascite, decessi, migrazioni | 2025-2050 |
| `dati/ipab_*/*.csv` | Indice dei prezzi delle abitazioni (IPAB): abitazioni nuove ed esistenti, indici e variazioni, trimestrale | dal 2010 |
| `dati/foi/foi_italia.csv` | Indice FOI (prezzi al consumo per le famiglie di operai e impiegati), Italia, mensile: `serie` generale e senza tabacchi, `indice`, `var_mensile_pct`, `var_annua_pct`. La variazione annua del FOI senza tabacchi è quella usata per l'aggiornamento ISTAT dei canoni d'affitto (di solito al 75% o al 100%) | dal 1996 |
| `dati/permessi_*/*.csv` | Permessi di costruire, totale Italia: numero di nuove abitazioni e superfici autorizzate (residenziale e non residenziale), trimestrale e annuale, cioè l'offerta di nuove costruzioni in arrivo | dal 2000 |
| `dati/permessi_territorio/*.csv` | Tavole annuali dei permessi di costruire per regione e provincia (un CSV per foglio Excel Istat) | ultima edizione |
| `dati/disoccupazione/disoccupazione_comuni.csv` | Mercato del lavoro per comune (censimento permanente della popolazione, persone di 15 anni e più): occupati, persone in cerca di occupazione, forze di lavoro, popolazione, tasso di disoccupazione, di occupazione e di attività (%) | dal 2018, annuale (2020 non pubblicato da Istat per il totale) |
| `dati/disoccupazione/disoccupazione_comuni_eta.csv.gz` | Gli stessi valori per classe di età (`Y15-24`, `Y25-49`, `Y50-64`, `Y_GE65`, `Y_GE15` = totale): il tasso dei 15-24 anni è la disoccupazione giovanile. `nota` segnala i codici di comuni poi soppressi | dal 2018 |
| `dati/stato.json` | Impronta e data di ogni file scaricato | |

I file SDMX (abitazioni, capacità ricettiva) mantengono i codici Istat delle dimensioni (`REF_AREA` = codice comune, `TIME_PERIOD` = anno, `OBS_VALUE` = valore).

## Aggiornamento

Il workflow gira ogni mese il giorno 3 (o a mano da Actions → *Run workflow*). Si possono eseguire anche singole parti: `python aggiorna_istat.py popolazione bilancio`.
Ogni file viene riscritto solo se la fonte è cambiata.

Fonte: Istat, licenza CC-BY 4.0.
