#!/usr/bin/env python3
"""Agente Gym Artistic – risultati della ginnastica artistica (World Gymnastics/FIG -> Notion) (scheda 90)

Versione 0.2 (23/12/2026) · legge anche i codici FIG dei componenti dal file dei libri ufficiali
---------------------------------------------------------------------------
Legge dal sito ufficiale (www.gymnastics.sport, pagina «Results») le classifiche di ginnastica
artistica maschile e femminile e le scrive nel database Notion «Agente Gym Artistic»:
UNA RIGA PER GINNASTA, PER SPECIALITÀ E PER GARA (una riga per squadra nella prova a squadre).

Le 14 prove olimpiche per genere: concorso generale (All-Around), attrezzi, squadre.
La 15ª prova di LA28, la squadra mista, sul sito non ha una classifica (scheda 90 §4).

Gare lette (campo TIER del workflow: «1», «1,2» oppure «1,2,3»):
  TIER 1  Olimpiadi, Mondiali, Coppa del Mondo di specialità, World Challenge Cup
  TIER 2  campionati continentali, Giochi multisport, campionati regionali, Mondiali Juniores
  TIER 3  Jesolo, DTB Pokal, Gymnix (il sito ha solo il libro in PDF: servono le integrazioni)
  Le gare NAZIONALI (Italia, USA, Giappone, Cina) non sono sul sito FIG e qui non ci sono.

Due fonti, in quest'ordine:
  1. le chiamate JSON usate dalla pagina «Results» del sito (nessuna password);
  2. integrazioni_gym.csv: righe trascritte dai «Results book» ufficiali in PDF, per le
     classifiche in cui il sito è vuoto, incompleto o sbagliato. Dove c'è, il libro VINCE sul sito.

Regole:
- scrive SOLO righe nuove: non modifica e non cancella mai (regola 10 del README);
- poiché una riga scritta non si corregge più, una classifica vuota, tagliata o incoerente NON viene
  scritta: il rapporto la elenca come «DA INTEGRARE», con il link al libro;
- «Posizione»: prima i finalisti, poi gli altri nell'ordine della qualificazione;
- volteggio: chi fa un solo salto non è classificato per l'attrezzo e non viene scritto;
- russi e bielorussi hanno sempre NOC RUS / BLR, anche dove il sito scrive AIN;
- «ID univoco» = FIG|<id gara>|<S o J>|<M o W>|<prova>|<ID FIG>   (squadre: il NOC, o il nome
  se una nazione ha più squadre, es. England e Scotland al Commonwealth: NOC GBR).

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.
    In prova (DRY_RUN = true) possono mancare: l'agente legge il sito e prepara solo il rapporto.
Variabili del workflow: DRY_RUN, TIER, SOLO_GARA (testo o numero), DATA_INIZIO (AAAA-MM-GG).
Risultati del lancio: rapporto_gym.txt e prova_gym.csv (punto e virgola, per Excel).
"""

import csv
import os
import re
import sys
import time
import unicodedata
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import requests

# ====================================================================== IMPOSTAZIONI
VERSIONE = "0.2"
CARTELLA = Path(".")
SITO = "https://www.gymnastics.sport"
API = SITO + "/api"
FILE_INTEGRAZIONI = CARTELLA / "integrazioni_gym.csv"
PAUSA = 1.0                 # secondi tra una richiesta e l'altra al sito (cortesia)
PAUSA_NOTION = 0.35         # secondi tra una scrittura e l'altra su Notion
TEMPO_MAX_MINUTI = float(os.getenv("TEMPO_MAX_MINUTI", "").strip() or 330)


def valore_campo(nome, predefinito=""):
    """Legge un campo del workflow. Nel campo va scritto solo il valore; tolgo comunque
    «solo_gara =» e le virgolette (errore già capitato con altri agenti, README §5)."""
    v = os.getenv(nome, "") or ""
    v = re.sub(rf"^\s*{nome}\s*[:=]\s*", "", v, flags=re.I).strip().strip("'\"").strip()
    return v or predefinito


NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)      # accetta anche il link completo
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo
DRY_RUN = valore_campo("DRY_RUN", "true").lower() != "false"
DATA_INIZIO = valore_campo("DATA_INIZIO", "2025-01-01")
SOLO_GARA = valore_campo("SOLO_GARA")
TIER = set(re.findall(r"[123]", valore_campo("TIER", "1,2")))

# Prove del sito (codici verificati il 23/12/2026): numero -> (sigla, «Specialità» come «Disciplina» di Athletes)
PROVE = {
    "M": {57: ("AA", "Men's All-Around"), 58: ("FX", "Men's Floor"), 59: ("PH", "Men's Pommel Horse"),
          60: ("SR", "Men's Still Rings"), 61: ("VT", "Men's Vault"), 62: ("PB", "Men's Parallel Bars"),
          63: ("HB", "Men's Horizontal Bar"), 64: ("TEAM", "MAG Team")},
    "W": {65: ("AA", "Women's All-Around"), 66: ("VT", "Women's Vault"), 67: ("UB", "Women's Uneven Bars"),
          68: ("BB", "Women's Beam"), 69: ("FX", "Women's Floor"), 70: ("TEAM", "WAG Team")},
}
GENDER = {"M": "Men", "W": "Women"}
DISCIPLINE = {"M": 2, "W": 3}       # MAG e WAG nel filtro della pagina Results

# Categorie d'età: (sesso, fascia) -> numeri usati dal sito
ETA = {("M", "S"): (2,), ("W", "S"): (4,), ("M", "J"): (83, 3), ("W", "J"): (73, 5)}
# Africani 2026: nella gara Senior (18377) le donne sono registrate per errore come «Junior»
ETA_CORRETTA = {(18377, "W"): (5,)}
FASCE = {"S": "Senior", "J": "Junior"}

LIVELLO_TIER = {
    "Giochi Olimpici": "1", "Campionati del Mondo": "1", "Coppa del Mondo": "1", "World Challenge Cup": "1",
    "Campionati continentali": "2", "Giochi multisport": "2", "Campionati regionali": "2",
    "Mondiali Juniores": "2", "Tornei internazionali": "3",
}
TORNEI_A_INVITO = re.compile(r"jesolo|dtb.pokal|gymnix", re.I)

# Giorno vero dell'ultima finale di artistica: nei Giochi il sito dà la fine di TUTTI i Giochi
DATE_VERE = {
    17746: "2025-07-26",    # Universiadi Rhine-Ruhr
    18468: "2025-11-29",    # Bolivariani, Lima
    18222: "2026-07-28",    # Commonwealth, Glasgow
    18708: "2026-09-16",    # Sudamericani, Rosario
    18608: "2026-09-25",    # Asiatici, Nagoya
}

# Prove decise in una gara sola: le medaglie vengono dalla classifica che il sito chiama «qualifica».
# La scrivo come «Finale». (Asiatici 2026: podio confermato da olympics.com)
GARA_UNICA = {(18608, "AA"), (17861, "TEAM"), (17746, "TEAM")}
# Prove che non esistono in quella gara: niente avviso
NON_DISPUTATE = {(17810, "TEAM")}         # Mondiali 2025: nessuna gara a squadre

# Atleti neutrali (AIN): paese per codice FIG. Se ne compare uno nuovo, la sua classifica si ferma.
NEUTRALI = {
    # paese confermato dal sito stesso, che da settembre 2026 scrive RUS / BLR
    **dict.fromkeys(("76027", "76543", "83788", "103096", "103118", "103119", "106504", "106507", "106521",
                     "106534"), "RUS"),       # IAKUBOV MARINOV ZAIKA SIEEDIN OSOKINA ROSHCHINA AKINSHIN DUKHNO KAIUMOVA US
    **dict.fromkeys(("54796", "74261", "105276", "106260"), "BLR"),   # SHARAMKOU SMANTSAR KUZMENKOVA SHTYKHETSKAYA
    # paese attribuito da Claude, da verificare (scheda 90, Q3)
    **dict.fromkeys(("29932", "40917", "66251", "87691", "103102", "103108", "103117", "106532"), "RUS"),
    # POLIASHOV MELNIKOVA KARTSEV AGAFONOVA USACHEV VASILEVA KALMYKOVA ANDREEVA
    **dict.fromkeys(("66404", "74441", "86502", "98360", "105387"), "BLR"),
    # TSIASELSKI PARFIANOVICH TSITAVETS MAHAREVICH KRUTAU
}

POCHI = 12          # fuori dalle Coppe, una classifica così corta può essere tagliata: va vista sul libro
POCHE_SQUADRE = 8   # lo stesso per le squadre (Panamericani 2025: il sito si ferma a 8)
UN_SALTO = 7.5      # volteggio: chi fa un solo salto ha la media dimezzata (sotto 7,3) oppure 0
MASSIMO = {"AA": 95, "TEAM": 300}       # punteggi oltre questi valori sono impossibili (attrezzi: 17,5)

# Nomi delle colonne del database (scheda 90 §7.1)
COLONNE = {
    "titolo": "Riga", "ginnasta": "Ginnasta", "noc": "NOC", "idfig": "ID FIG", "componenti": "Componenti",
    "idcomponenti": "ID FIG componenti", "gender": "Gender", "fascia": "Fascia", "specialita": "Specialità",
    "posizione": "Posizione", "fase": "Fase raggiunta", "fin_pos": "Finale pos", "fin_punti": "Finale punti",
    "qual_pos": "Qualificazione pos", "qual_punti": "Qualificazione punti", "partenti": "Partenti",
    "torneo": "Torneo", "livello": "Livello", "data": "Data", "fonte": "Fonte", "uid": "ID univoco",
}
NUMERI = ("posizione", "fin_pos", "fin_punti", "qual_pos", "qual_punti", "partenti")
TESTI = ("ginnasta", "noc", "idfig", "componenti", "idcomponenti", "uid")
SCELTE = ("gender", "fascia", "specialita", "fase", "torneo", "livello")

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_TOKEN}",
    "Notion-Version": "2022-06-28",          # stessa versione degli altri agenti dei risultati
    "Content-Type": "application/json",
}

INIZIO_LANCIO = time.time()
righe_rapporto = []
sessione = requests.Session()
sessione.headers.update({
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    "User-Agent": f"agente-gym-artistic-LA28/{VERSIONE} (+https://github.com/vier80/agente-gym-artistic)",
    "Accept": "application/json",
})
richieste_fatte = 0
errori_sito = []


# ====================================================================== PICCOLI AIUTI
def log(testo=""):
    """Stampa nel log di GitHub e conserva la riga per il rapporto."""
    print(testo, flush=True)
    righe_rapporto.append(str(testo))


def minuti():
    return (time.time() - INIZIO_LANCIO) / 60


def pulisci(testo):
    """Toglie tabulazioni e spazi doppi."""
    return re.sub(r"\s+", " ", str(testo) if testo is not None else "").strip()


def chiave_nome(nome):
    """«LOFTY-EATON Noa» -> «EATON LOFTY NOA»: senza accenti, trattini e ordine delle parole."""
    s = unicodedata.normalize("NFKD", nome)
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    return " ".join(sorted(re.findall(r"[A-Z0-9']+", s)))


def intero(v):
    return int(v) if str(v).strip() not in ("", "None") else None


def decimale(v):
    return round(float(str(v).replace(",", ".")), 3) if str(v).strip() not in ("", "None") else None


def livello_di(etichetta, titolo):
    """«level» del sito -> Livello di Notion; None = gara da non leggere."""
    n = pulisci(etichetta).lower()
    if n == "junior world championships":
        return "Mondiali Juniores"
    if "junior" in n or "youth" in n or n.startswith("test event"):
        return None                                    # continentali Junior, EYOF, Olimpiadi giovanili
    if n == "olympic games":
        return "Giochi Olimpici"
    if n == "world championships":
        return "Campionati del Mondo"
    if n == "world challenge cup":
        return "World Challenge Cup"
    if n.startswith("world") and " cup" in n:
        return "Coppa del Mondo"
    if n == "continental championships":
        return "Campionati continentali"
    if n in ("continental games", "commonwealth games", "mediterranean games",
             "fisu world universisty games", "fisu world university games",       # il primo è un refuso del sito
             "other multisport events / games", "multisport events / games"):
        return "Giochi multisport"
    if n == "other regional championships / games":
        # la stessa etichetta copre i Giochi (Sudamericani, Bolivariani) e i campionati di area
        if re.search(r"juventud|junior", titolo, re.I):
            return None
        return "Giochi multisport" if re.search(r"\b(games|juegos|jeux|giochi)\b", titolo, re.I) \
            else "Campionati regionali"
    if n == "international tournaments" and TORNEI_A_INVITO.search(titolo):
        return "Tornei internazionali"
    return None


def libro_di(g):
    """Indirizzo del «Results book» ufficiale della gara, se il sito ce l'ha."""
    n = g.get("resultbook")
    return f"{SITO}/asset.php?id=fidb_{n}" if n else "non presente sul sito"


def nome_torneo(g):
    """Nome per il select «Torneo»: senza virgole, con anno, città e paese. Le tappe di Coppa hanno
    tutte lo stesso titolo: la città le distingue."""
    titolo = pulisci((g.get("title") or "").replace(",", " "))
    anno = g["endevent"][:4]
    if anno not in titolo:
        titolo = f"{titolo} {anno}"
    citta = g.get("city") or {}
    nome_citta = pulisci(str(citta.get("name") or "").replace(",", " ")).title()
    coda = f" - {nome_citta} ({(citta.get('country') or {}).get('code') or '?'})"
    return titolo[:100 - len(coda)].rstrip(" -") + coda    # un'opzione di Notion ha al massimo 100 caratteri


# ====================================================================== SITO FIG
def chiama(percorso, parametri=None):
    """Una chiamata al sito con 3 tentativi. Restituisce il contenuto di «data» (oppure None)."""
    global richieste_fatte
    errore = ""
    for tentativo in range(1, 4):
        try:
            r = sessione.get(API + percorso, params=parametri, timeout=60)
            richieste_fatte += 1
            time.sleep(PAUSA)
            if r.status_code == 200:
                try:
                    return r.json()["data"]
                except (ValueError, KeyError, TypeError):
                    errore = "risposta non JSON o senza «data»"
            else:
                errore = f"HTTP {r.status_code}"
                if r.status_code in (401, 403, 404):      # inutile insistere
                    break
        except requests.RequestException as e:
            errore = f"{type(e).__name__}: {e}"
        time.sleep(3 * tentativo)
    errori_sito.append(f"{percorso} {parametri or ''}: {errore}")
    return None


def elenco_gare():
    """Gare di artistica già concluse dal DATA_INIZIO, dei TIER scelti."""
    oggi = date.today().isoformat()
    tutte = {}
    for sesso, numero in DISCIPLINE.items():       # l'elenco si chiede una volta per gli uomini e una per le donne
        blocco = chiama("/sporteventswithresult/", {
            "from": DATA_INIZIO, "to": oggi, "level": "", "discipline": numero,
            "ageGroupType": "", "country": "", "title": "", "id": ""})
        if blocco is None:
            sys.exit(f"ERRORE: il sito non dà l'elenco delle gare ({errori_sito[-1]}).")
        for g in blocco:
            tutte.setdefault(g["id"], {**g, "_sessi": []})["_sessi"].append(sesso)
    gare, scartate = [], Counter()
    for g in tutte.values():
        if not g.get("endevent") or g["endevent"] < DATA_INIZIO or g["endevent"] >= oggi:
            continue                                       # in corso: si legge quando è finita
        if SOLO_GARA and SOLO_GARA != str(g["id"]) and SOLO_GARA.lower() not in nome_torneo(g).lower():
            continue
        dettaglio = chiama(f"/sportevents/{g['id']}/")     # il livello c'è solo nella scheda della gara
        if dettaglio is None:
            continue
        etichetta = (dettaglio.get("level") or {}).get("name") or "senza livello"
        g["_livello"] = livello_di(etichetta, g.get("title") or "")
        if g["_livello"] is None or LIVELLO_TIER[g["_livello"]] not in TIER:
            scartate[etichetta] += 1
            continue
        g["_fascia"] = "J" if g["_livello"] == "Mondiali Juniores" else "S"
        eta = {a["id"] for a in chiama(f"/sportevents/{g['id']}/agecategories/") or []}
        g["_eta"] = {}                                     # sesso -> numero della categoria d'età
        for sesso in g["_sessi"]:
            possibili = ETA_CORRETTA.get((g["id"], sesso)) or ETA[(sesso, g["_fascia"])]
            trovata = next((n for n in possibili if n in eta), None)
            if trovata:
                g["_eta"][sesso] = trovata
        if not g["_eta"]:
            scartate[f"{etichetta} senza {FASCE[g['_fascia']]}"] += 1
            continue
        g["_data"] = DATE_VERE.get(g["id"], g["endevent"])
        gare.append(g)
    log(f"  elenco del sito: {len(tutte)} gare di artistica, {len(gare)} da leggere")
    for k, v in scartate.most_common():
        log(f"    non lette: {v} · {k}")
    gare.sort(key=lambda g: (g["_data"], g["id"]))
    return gare


def leggi_integrazioni():
    """Righe dei libri ufficiali: {(id gara, sesso, sigla prova): [righe]}. Colonne del file:
    id_gara;sesso;prova;id_fig;cognome;nome;noc;componenti;id_componenti;qual_pos;qual_punti;fin_pos;
    fin_punti;libro   (squadre: nel cognome il NOC, oppure il nome della squadra)"""
    gruppi = {}
    if not FILE_INTEGRAZIONI.exists():
        if not DRY_RUN:
            sys.exit("ERRORE: manca integrazioni_gym.csv nella cartella principale del repository.")
        log("integrazioni_gym.csv non c'è: uso solo il sito; le classifiche dubbie restano «DA INTEGRARE».")
        return gruppi
    with open(FILE_INTEGRAZIONI, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            gruppi.setdefault((int(r["id_gara"]), r["sesso"], r["prova"]), []).append({
                "id": pulisci(r["id_fig"]), "nome": pulisci(f"{r['cognome']} {r['nome']}"), "noc": r["noc"].strip(),
                "componenti": pulisci(r.get("componenti")), "idcomponenti": pulisci(r.get("id_componenti")),
                **{f"{k}_pos": intero(r[f"{k}_pos"]) for k in ("qual", "fin")},
                **{f"{k}_punti": decimale(r[f"{k}_punti"]) for k in ("qual", "fin")}, "libro": r["libro"].strip()})
    return gruppi


def dal_sito(risultati, sigla, note):
    """Righe dell'API -> stessa forma delle integrazioni. Toglie chi non ha nessun posto in classifica
    (iscritti, concorsi generali incompleti) e, al volteggio, chi ha fatto un solo salto."""
    righe, un_salto = [], 0
    for x in risultati or []:
        persone = x.get("gymnasts") or []
        r = {"noc": pulisci(x.get("country")), "componenti": "", "idcomponenti": "",
             "qual_pos": intero(x.get("rankqualif")), "qual_punti": decimale(x.get("scorequalif")),
             "fin_pos": intero(x.get("rankfinal")), "fin_punti": decimale(x.get("scorefinal"))}
        if r["qual_pos"] is None and r["fin_pos"] is None:
            continue
        nomi = [pulisci(f"{p.get('lastname')} {p.get('firstname')}") for p in persone]
        if sigla == "TEAM":
            r.update(id="", nome=r["noc"], componenti=" / ".join(nomi),
                     idcomponenti=",".join(str(p.get("id") or "") for p in persone))
        elif len(persone) == 1:
            r.update(id=str(persone[0].get("id") or ""), nome=nomi[0])
        else:
            note.append(f"⚠ riga con {len(persone)} ginnasti, saltata")
            continue
        if sigla == "VT" and r["fin_pos"] is None and (r["qual_punti"] or 0) < UN_SALTO:
            un_salto += 1
            continue
        righe.append(r)
    if un_salto:
        note.append(f"{un_salto} con un solo salto, non classificati al volteggio (non scritti)")
    return righe


def problemi(righe, g, sigla):
    """Perché una classifica del sito NON va scritta (elenco vuoto = va bene)."""
    trovati = []
    coppa = g["_livello"] in ("Coppa del Mondo", "World Challenge Cup")
    limite = MASSIMO.get(sigla, 17.5)
    for f, nome in (("qual", "qualificazione"), ("fin", "finale")):
        fase = sorted((r for r in righe if r[f"{f}_pos"] is not None), key=lambda r: r[f"{f}_pos"])
        if not fase:
            trovati.append(f"manca la {nome}")
            continue
        posti = [r[f"{f}_pos"] for r in fase]
        if any(p > i + 1 and (i == 0 or p != posti[i - 1]) for i, p in enumerate(posti)):
            trovati.append(f"{nome}: posti mancanti ({len(fase)} righe, ultimo posto {posti[-1]})")
        punti = [r[f"{f}_punti"] for r in fase]
        if any(p is None or p > limite for p in punti):
            trovati.append(f"{nome}: punteggi mancanti o impossibili")
        elif any(b > a + 0.0005 for a, b in zip(punti, punti[1:])):
            trovati.append(f"{nome}: punteggi non in ordine con i posti")
    if not coppa and g.get("resultbook") and len(righe) <= (POCHE_SQUADRE if sigla == "TEAM" else POCHI):
        trovati.append(f"solo {len(righe)} " + ("squadre" if sigla == "TEAM" else "ginnasti"))
    return trovati


def classifica(righe):
    """Calcola «Posizione»: prima i finalisti, poi gli altri nell'ordine della qualificazione.
    Alla pari nella fase = stessa posizione. Scrive anche «Fase raggiunta»."""
    base, restanti = 0, list(righe)
    for f, nome in (("fin", "Finale"), ("qual", "Qualificazione")):
        gruppo = [r for r in restanti if r[f"{f}_pos"] is not None]
        for r in gruppo:
            r["posizione"] = base + 1 + sum(x[f"{f}_pos"] < r[f"{f}_pos"] for x in gruppo)
            r["fase"] = nome
        base += len(gruppo)
        restanti = [r for r in restanti if r[f"{f}_pos"] is None]
    return sorted(righe, key=lambda r: r["posizione"])


def leggi_gara(g, integrazioni):
    """Righe pronte per Notion di una gara, note per il rapporto, classifiche «da integrare»."""
    righe, note, da_integrare = [], [], []
    torneo, vuote = nome_torneo(g), []
    for sesso, eta in g["_eta"].items():
        for numero, (sigla, specialita) in PROVE[sesso].items():
            if g["_livello"] in ("Coppa del Mondo", "World Challenge Cup") and sigla in ("AA", "TEAM"):
                continue                                   # le Coppe di specialità hanno solo gli attrezzi
            if (g["id"], sigla) in NON_DISPUTATE:
                continue
            mie = []
            libro = integrazioni.get((g["id"], sesso, sigla))
            if libro:                                      # il libro ufficiale vince sul sito
                blocco = [dict(r) for r in libro]
                fonte = f"{SITO}/asset.php?id=fidb_{libro[0]['libro']}"
                mie.append(f"{len(libro)} righe dal libro ufficiale")
            else:
                fonte = f"{SITO}/site/events/results.php?idEvent={g['id']}"
                risposta = chiama(f"/sportevents/{g['id']}/results/",
                                  {"ageCategory": eta, "category": numero, "country": ""})
                blocco = dal_sito(risposta, sigla, mie)
                if not blocco:
                    if risposta is not None:
                        vuote.append(specialita)
                    continue
                unica = (g["id"], sigla) in GARA_UNICA
                guai = problemi(blocco, g, sigla)
                if unica:
                    guai = [x for x in guai if x != "manca la finale"]
                if guai:
                    da_integrare.append(f"{torneo} · {specialita}: {'; '.join(guai)} · libro: {libro_di(g)}")
                    continue
                if unica:                                  # la gara unica assegna le medaglie: è una finale
                    for r in blocco:
                        r["fin_pos"], r["fin_punti"] = r["qual_pos"], r["qual_punti"]
                        r["qual_pos"] = r["qual_punti"] = None
            blocco = classifica(blocco)
            for r in blocco:
                if r["noc"].startswith("AIN"):
                    r["noc"] = NEUTRALI.get(r["id"], r["noc"])
            ignoti = [f"{r['nome']} (ID FIG {r['id'] or '?'})" for r in blocco
                      if not r["noc"] or r["noc"].startswith("AIN")]
            if ignoti:                                     # fermo tutta la classifica: entrerà completa
                da_integrare.append(f"{torneo} · {specialita}: paese sconosciuto per {', '.join(ignoti)}: "
                                    "aggiungerlo all'elenco NEUTRALI (classifica non scritta)")
                continue
            for r in blocco:
                paese = r["noc"]
                chi = (paese if r["nome"] == paese else r["nome"].upper()) if sigla == "TEAM" or r["componenti"] else (r["id"] or f"{chiave_nome(r['nome'])} {paese}")
                gruppo = f"{g['id']}|{g['_fascia']}|{sesso}|{sigla}"
                valori = {
                    "titolo": f"{r['nome']} · {specialita} · {torneo}", "ginnasta": r["nome"], "noc": paese,
                    "idfig": r["id"], "componenti": r["componenti"], "idcomponenti": r["idcomponenti"],
                    "gender": GENDER[sesso], "fascia": FASCE[g["_fascia"]], "specialita": specialita,
                    "posizione": r["posizione"], "fase": r["fase"], "fin_pos": r["fin_pos"],
                    "fin_punti": r["fin_punti"], "qual_pos": r["qual_pos"], "qual_punti": r["qual_punti"],
                    "partenti": len(blocco), "torneo": torneo, "livello": g["_livello"], "data": g["_data"],
                    "fonte": fonte, "uid": f"FIG|{gruppo}|{chi}",      # NON va mai cambiato (creerebbe doppioni)
                }
                righe.append({**{COLONNE[k]: v for k, v in valori.items()},
                              "_gruppo": gruppo, "_nome": (gruppo, chiave_nome(r["nome"]))})
            note.extend(f"{specialita}: {n}" for n in mie)
    if vuote:
        elenco = "TUTTE le classifiche" if not righe and not da_integrare else ", ".join(vuote)
        da_integrare.append(f"{torneo} · {elenco}: nessun risultato sul sito · libro: {libro_di(g)}")
    return righe, note, da_integrare


# ====================================================================== NOTION
class ErroreServer(RuntimeError):
    """Notion non ha risposto bene a una scrittura: non si sa se la riga è stata creata."""


def notion(metodo, percorso, **kwargs):
    """Chiamata all'API di Notion; riprova se Notion è occupato (429) o in errore (5xx).
    Una scrittura finita in errore 5xx NON si ripete qui: la riga potrebbe esserci già (vedi crea_riga)."""
    scrittura = percorso == "/pages"
    r = None
    for tentativo in range(5):
        r = requests.request(metodo, "https://api.notion.com/v1" + percorso,
                             headers=NOTION_HEADERS, timeout=60, **kwargs)
        if r.status_code >= 500 and scrittura:
            raise ErroreServer(f"Notion ha risposto {r.status_code}")
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(float(r.headers.get("Retry-After", 2)) + tentativo)
            continue
        break
    if r.status_code == 404:
        raise RuntimeError("Notion non trova il database: aprilo, ••• → Connessioni, "
                           "aggiungi la connessione «Agente Squash».")
    if not r.ok:
        raise RuntimeError(f"Notion ha risposto {r.status_code}: {r.text[:400]}")
    return r.json()


def controlla_colonne():
    """Si ferma se nel database manca una colonna con il nome esatto della scheda 90."""
    props = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    mancanti = [c for c in COLONNE.values() if c not in props]
    if mancanti:
        sys.exit("ERRORE: nel database non trovo le colonne: " + ", ".join(mancanti)
                 + ". Colonne presenti: " + ", ".join(props))


# Se una classifica è già in Notion e le mancano al massimo tante righe così, quasi certamente Notion
# le sta nascondendo: non le scrivo e le segnalo (README, regola 12).
POCHE_MANCANTI = 5
LIMITE_NOTION = 10000   # una ricerca dell'API restituisce al massimo 10.000 righe (regola 11 del README)


def mesi(inizio, fine):
    """Coppie (primo giorno del mese, primo giorno del mese dopo) da «inizio» a «fine»."""
    anno, mese = int(inizio[:4]), int(inizio[5:7])
    while f"{anno}-{mese:02d}" <= fine[:7]:
        dopo = (anno + mese // 12, mese % 12 + 1)
        yield f"{anno}-{mese:02d}-01", f"{dopo[0]}-{dopo[1]:02d}-01"
        anno, mese = dopo


def testo_di(props, chiave):
    """Testo di una colonna di una riga letta da Notion."""
    parti = (props.get(COLONNE[chiave]) or {}).get("rich_text") or []
    return "".join(x.get("plain_text", "") for x in parti)


def righe_notion(filtro, ordine):
    """Tutte le righe di una ricerca, una alla volta. L'ordine fisso serve: senza, Notion può
    rimescolare le righe tra una pagina e l'altra (scheda 61 §12). Salta le righe nel cestino."""
    n, cursore = 0, None
    while True:
        corpo = {"page_size": 100, "filter": filtro, "sorts": [ordine]}
        if cursore:
            corpo["start_cursor"] = cursore
        dati = notion("POST", f"/databases/{DATABASE_ID}/query", json=corpo)
        for pagina in dati["results"]:
            n += 1
            if not (pagina.get("archived") or pagina.get("in_trash")):
                yield pagina["properties"]
        if not dati.get("has_more"):
            break
        cursore = dati["next_cursor"]
    if n >= LIMITE_NOTION:
        sys.exit(f"ERRORE: una lettura ha {n} righe, il limite di Notion. Va divisa ancora.")


PER_ID = {"property": COLONNE["uid"], "direction": "ascending"}
PER_CREAZIONE = {"timestamp": "created_time", "direction": "ascending"}


def ricorda(props, ids, nomi):
    """Aggiunge una riga di Notion ai due insiemi usati per non scrivere doppioni."""
    uid = testo_di(props, "uid")
    if uid:
        ids.add(uid)
        pezzi = uid.split("|")
        if len(pezzi) >= 6:            # stessa classifica e stesso nome = stesso ginnasta
            nomi.add(("|".join(pezzi[1:5]), chiave_nome(testo_di(props, "ginnasta"))))


def gia_in_notion():
    """Legge le righe già scritte, un mese e un genere alla volta (così nessuna lettura supera le
    10.000 righe). Ogni blocco si legge DUE volte, in due ordini diversi, e si uniscono le letture:
    Notion a volte nasconde qualche riga, e quali dipende dall'ordine (README, regola 12).
    Restituisce gli «ID univoco» e le coppie (classifica, nome), che riconoscono il ginnasta anche
    se il suo codice FIG arriva dopo."""
    ids, nomi = set(), set()
    for da, a in mesi(DATA_INIZIO, date.today().isoformat()):
        for gender in ("Men", "Women"):
            filtro = {"and": [{"property": COLONNE["data"], "date": {"on_or_after": da}},
                              {"property": COLONNE["data"], "date": {"before": a}},
                              {"property": COLONNE["gender"], "select": {"equals": gender}}]}
            for ordine in (PER_ID, PER_CREAZIONE):
                for props in righe_notion(filtro, ordine):
                    ricorda(props, ids, nomi)
    return ids, nomi


def crea_riga(r):
    """Scrive una riga nuova (non modifica e non cancella mai righe esistenti)."""
    props = {COLONNE["titolo"]: {"title": [{"text": {"content": r[COLONNE["titolo"]][:2000]}}]},
             COLONNE["data"]: {"date": {"start": r[COLONNE["data"]]}},
             COLONNE["fonte"]: {"url": r[COLONNE["fonte"]]}}
    for k in TESTI:
        v = r[COLONNE[k]]
        props[COLONNE[k]] = {"rich_text": [{"text": {"content": str(v)[:2000]}}] if v else []}
    for k in SCELTE:
        v = r[COLONNE[k]]
        props[COLONNE[k]] = {"select": {"name": str(v).replace(",", " ")[:100]} if v else None}
    for k in NUMERI:
        props[COLONNE[k]] = {"number": r[COLONNE[k]]}
    for tentativo in range(1, 5):
        try:
            notion("POST", "/pages", json={"parent": {"database_id": DATABASE_ID}, "properties": props})
            return
        except (ErroreServer, requests.ConnectionError, requests.Timeout) as e:
            time.sleep(5 * tentativo)
            filtro = {"property": COLONNE["uid"], "rich_text": {"equals": r["ID univoco"]}}
            if any(True for _ in righe_notion(filtro, PER_CREAZIONE)):
                return                                         # era stata scritta lo stesso
            if tentativo == 4:
                raise RuntimeError(f"riga non scritta dopo 4 tentativi: {e}") from e


# ====================================================================== GIRO COMPLETO
def main():
    log(f"Agente Gym Artistic {VERSIONE} · {datetime.now(timezone.utc):%d/%m/%Y %H:%M} UTC · "
        f"{'PROVA (non scrive su Notion)' if DRY_RUN else 'LANCIO VERO'} · dal {DATA_INIZIO} · "
        f"TIER {','.join(sorted(TIER))}" + (f" · solo gara «{SOLO_GARA}»" if SOLO_GARA else ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", DATA_INIZIO):
        sys.exit(f"ERRORE: DATA_INIZIO deve essere AAAA-MM-GG (ho ricevuto «{DATA_INIZIO}»).")
    if not TIER:
        sys.exit("ERRORE: TIER deve contenere 1, 2 o 3 (es. 1,2).")

    # 1. Notion: controllo delle colonne e lettura delle righe già scritte
    ids, nomi = set(), set()
    if NOTION_TOKEN and DATABASE_ID:
        controlla_colonne()
        ids, nomi = gia_in_notion()
        log(f"Righe già in Notion: {len(ids):,}")
    elif not DRY_RUN:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    else:
        log("Notion non letto (prova senza Secrets): tutte le righe risultano nuove.")

    # 2. Libri ufficiali ed elenco delle gare
    integrazioni = leggi_integrazioni()
    gare = elenco_gare()
    log(f"Gare da leggere: {len(gare)}\n")
    if not gare:
        log("Nessuna gara scelta: controlla TIER, DATA_INIZIO e SOLO_GARA.")

    # 3. Lettura delle classifiche e scrittura delle righe nuove
    tutte, visti, scritte, errori_notion, fermato, aperte = [], Counter(), 0, 0, False, []
    pieno, ritrovate = bool(ids), 0
    for g in gare:
        if minuti() > TEMPO_MAX_MINUTI:
            log(f"\n⏱ Limite di {TEMPO_MAX_MINUTI:.0f} minuti: mi fermo, il prossimo lancio riprende da qui.")
            fermato = True
            break
        righe, note, da_integrare = leggi_gara(g, integrazioni)
        aperte.extend(da_integrare)
        # Ultimo controllo prima di scrivere: rileggo da Notion il torneo, se ha righe «nuove».
        # Notion a volte nasconde qualche riga (README, regola 12). Se era vuoto all'inizio non serve.
        if pieno and not DRY_RUN and any(r["ID univoco"] not in ids for r in righe):
            prima = len(ids)
            for props in righe_notion({"property": COLONNE["torneo"], "select": {"equals": nome_torneo(g)}},
                                      PER_CREAZIONE):
                ricorda(props, ids, nomi)
            ritrovate += len(ids) - prima
        # Classifica già in Notion a cui mancano pochissime righe: quasi certamente sono nascoste
        sospette = set()
        for gruppo in {r["_gruppo"] for r in righe}:
            blocco = [r["ID univoco"] for r in righe if r["_gruppo"] == gruppo]
            mancano = {u for u in blocco if u not in ids}
            if 0 < len(mancano) <= POCHE_MANCANTI and len(mancano) < len(blocco):
                sospette |= mancano
        for r in righe:
            uid = r["ID univoco"]
            visti[uid] += 1
            if visti[uid] > 1:
                r["Esito"] = "ripetuta nel lancio (non scritta)"
            elif uid in ids:
                r["Esito"] = "già in Notion"
            elif not r["ID FIG"] and r["_nome"] in nomi:
                r["Esito"] = "possibile doppione (non scritta)"
            elif uid in sospette:
                r["Esito"] = "da controllare (non scritta)"
                note.append(f"{r['Riga']}: manca in Notion ma la sua classifica c'è già: non scritta")
            else:
                r["Esito"] = "nuova"
                if not DRY_RUN:
                    try:
                        crea_riga(r)
                        scritte += 1
                        r["Esito"] = "scritta"
                        time.sleep(PAUSA_NOTION)
                    except (RuntimeError, requests.RequestException) as e:
                        errori_notion += 1
                        r["Esito"] = f"ERRORE: {e}"[:200]
                        log(f"      Errore Notion: {e}")
        tutte.extend(righe)
        log(f"· {g['_data']} {nome_torneo(g)} [{g['_livello']}, {g['id']}] · righe {len(righe)}, "
            f"nuove {sum(r['Esito'] in ('nuova', 'scritta') for r in righe)}")
        for gruppo in dict.fromkeys(r["_gruppo"] for r in righe):      # una riga per ogni classifica
            blocco = [r for r in righe if r["_gruppo"] == gruppo]
            log(f"    {blocco[0]['Specialità']}: {len(blocco)} · " + ", ".join(
                f"{r['Ginnasta']} {r['Finale punti'] or r['Qualificazione punti']}"
                for r in blocco if r["Posizione"] <= 3))
        for n in note:
            log(f"    nota: {n}")

    # 4. Rapporto
    with open(CARTELLA / "prova_gym.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=[*COLONNE.values(), "Esito"], delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(tutte)

    def conta(chiave):
        return " · ".join(f"{k} {v:,}" for k, v in Counter(r[chiave] for r in tutte if r[chiave]).most_common())

    log("\n" + "=" * 70)
    log(f"Gare lette: {len(gare)} · con righe: {len({r['Torneo'] for r in tutte})} · righe: {len(tutte):,} · "
        f"ginnasti diversi: {len({r['ID FIG'] for r in tutte if r['ID FIG']}):,}"
        f" · nuove: {sum(r['Esito'] in ('nuova', 'scritta') for r in tutte):,} · scritte: {scritte:,}"
        f" · errori Notion: {errori_notion}")
    log(f"Per livello: {conta('Livello')}")
    log(f"Per genere: {conta('Gender')}")
    log(f"Per specialità: {conta('Specialità')}")
    log(f"Classifiche: {len({r['_gruppo'] for r in tutte})}"
        f" · righe con Posizione 1: {sum(r['Posizione'] == 1 for r in tutte)} (di norma uguali, salvo ex aequo)")
    log(f"NOC neutrali: RUS {sum(r['NOC'] == 'RUS' for r in tutte)}, BLR {sum(r['NOC'] == 'BLR' for r in tutte)}")
    log(f"ID univoci ripetuti nel lancio: {sum(v > 1 for v in visti.values())} (deve essere 0) · "
        f"possibili doppioni non scritti: {sum(r['Esito'].startswith('possibile') for r in tutte)} · "
        f"da controllare a mano: {sum(r['Esito'].startswith('da controllare') for r in tutte)}")
    log(f"Righe che Notion aveva nascosto, ritrovate al controllo prima di scrivere: {ritrovate}")
    italiani = [r for r in tutte if r["NOC"] == "ITA"]
    log(f"Italia: {len(italiani)} righe · migliori piazzamenti:")
    for r in sorted(italiani, key=lambda x: (x["Posizione"], x["Data"]))[:25]:
        log(f"  {r['Posizione']} · {r['Ginnasta']} · {r['Specialità']} · {r['Torneo']}")
    log(f"\nDA INTEGRARE (non scritte): {len(aperte)}")
    for a in aperte:
        log(f"  • {a}")
    log(f"\nRichieste al sito FIG: {richieste_fatte} · errori del sito: {len(errori_sito)}")
    for e in errori_sito[:20]:
        log(f"  ✗ {e}")
    log(f"Durata: {minuti():.1f} minuti" + (" (fermato per il limite di tempo)" if fermato else ""))


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):      # errore spiegato a parole: lo metto anche nel rapporto
            log(e.code)
            e.code = 1
        raise
    finally:
        (CARTELLA / "rapporto_gym.txt").write_text("\n".join(righe_rapporto) + "\n", encoding="utf-8")
    # lancio «rosso» su GitHub se c'è un errore da guardare nel rapporto
    if errori_sito or any("Errore Notion" in r for r in righe_rapporto):
        sys.exit(1)
