import pandas as pd
import sys
import subprocess

# python llk.py --grammatica grammar_esempio.txt --k 3 --out risultato.xlsx 

EPS_TOKENS = {'ε', 'eps', 'epsilon', 'EPS', 'EPSILON'}

def parse_gramm_txt(path: str)-> dict:
    """
    Legge un file di grammatica testuale e costruisce la sua rappresentazione interna.

    Formato atteso del file:
      - "%T:" seguito dall’elenco dei terminali, separati da spazi.
      - "%N:" seguito dall’elenco dei non terminali.
      - "%S:" seguito dal simbolo iniziale.
      - "%P:" seguito dalle produzioni, una per riga, nel formato:
          A -> α1 | α2 | ... | αn
        dove αi è una sequenza di simboli separati da spazi.
        È accettata anche la freccia "→".
        Il simbolo "ε" (o equivalenti in EPS_TOKENS) rappresenta la produzione vuota.

    Algoritmo:
      - Analizza il file riga per riga ignorando commenti (# o //) e righe vuote.
      - Popola gli insiemi di terminali (T), non terminali (N), il simbolo iniziale (s)
        e il dizionario delle produzioni (P).
      - Ogni produzione è rappresentata come lista di simboli ([], se ε).

    Parametri
    ----------
    path : str
        Percorso del file di grammatica da leggere.

    Ritorna
    -------
    dict
        Dizionario con struttura:
        {
            'T': set[str],                # insieme dei terminali
            'N': set[str],                # insieme dei non terminali
            's': str,                     # simbolo iniziale
            'P': dict[str, list[list[str]]] # produzioni
        }

    Solleva
    -------
    ValueError
        Se il file non contiene una sezione obbligatoria (%T, %N, %S, %P)
        oppure se una produzione ha sintassi non valida.
    """
    T = set(); N = set(); s = None; P = {}
    mod = None
    with open(path, 'r', encoding='utf-8') as f:
        for riga in f:
            linea = riga.strip()
            if not linea or linea.startswith('#') or linea.startswith('//'):
                continue
            if linea.startswith('%T:'):
                mod = 'T'
                T = set(linea.split(':',1)[1].strip().split())
                continue
            if linea.startswith('%N:'):
                mod = 'N'
                N = set(linea.split(':',1)[1].strip().split())
                continue
            if linea.startswith('%S:'):
                mod = 'S'
                s = linea.split(':',1)[1].strip()
                continue
            if linea.startswith('%P:'):
                mod = 'P'
                continue
            if mod == 'P':
                if '->' in linea:
                    testa, corpi = [p.strip() for p in linea.split('->', 1)]
                elif '→' in linea:
                    testa, corpi = [p.strip() for p in linea.split('→', 1)]
                else:
                    raise ValueError(f"Produzione non valida: {linea}")
                alts = [alt.strip() for alt in corpi.split('|')]
                prod = []
                for alt in alts:
                    if alt in EPS_TOKENS or alt == '':
                        prod.append([])
                    else:
                        prod.append(alt.split())
                P.setdefault(testa, []).extend(prod)

    if not T or not N or not s or not P:
        raise ValueError("File grammatica incompleto: servono %T, %N, %S e %P")
    return {'T': T, 'N': N, 's': s, 'P': P}


def controllo_preliminare(T: set, N: set, eps: str, P: dict) -> bool:
    """
    Esegue controlli preliminari di coerenza sulla grammatica.

    Verifiche effettuate:
      - Ogni testa di produzione appartiene all’insieme dei non terminali N.
      - Ogni simbolo usato in una produzione appartiene a:
          * l’insieme dei terminali T, oppure
          * l’insieme dei non terminali N, oppure
          * il simbolo epsilon (eps).

    In caso di errori:
      - Li stampa a video in forma leggibile.
      - Restituisce False.

    Se la grammatica è valida:
      - Stampa un messaggio di conferma.
      - Restituisce True.

    Parametri
    ----------
    T : set
        Insieme dei terminali.
    N : set
        Insieme dei non terminali.
    eps : str
        Simbolo utilizzato per rappresentare ε.
    P : dict
        Dizionario delle produzioni, nel formato { testa: [corpi] }.

    Ritorna
    -------
    bool
        True se la grammatica è valida, False se contiene errori.
    """
    simboliValidi = N | T | {eps}
    errori = []

    for testa, produzioni in P.items():
        if testa not in N:
            errori.append(f"La produzione con testa '{testa}' non è nell'insieme dei non terminali.")
        for produzione in produzioni:
            for simbolo in produzione:
                if simbolo not in simboliValidi:
                    errori.append(f"Il simbolo '{simbolo}' non è definito nella grammatica.")

    if errori:
        print("Errori trovati nella grammatica:")
        for err in errori:
            print("- ", err)
        return False
    else:
        print("Grammatica valida")
        return True


def oplus(L1: set, L2: set, k: int) -> set:
    """
    Esegue l’operazione ⊕_k (oplus_k) tra due insiemi di stringhe.

    Algoritmo:
      - Per ogni coppia (x ∈ L1, y ∈ L2), concatena x+y.
      - Se la concatenazione ha lunghezza ≤ k, viene mantenuta per intero.
      - Se eccede k, viene troncata ai primi k caratteri.
      - Restituisce l’insieme di tutte le concatenazioni generate.

    Controlli:
      - Se L1 o L2 sono vuoti, restituisce ∅ e stampa un messaggio.
      - Se k ≤ 0, restituisce ∅ e stampa un messaggio.

    Parametri
    ----------
    L1 : set
        Primo insieme di stringhe.
    L2 : set
        Secondo insieme di stringhe.
    k : int
        Lunghezza massima delle stringhe risultanti.

    Ritorna
    -------
    set
        Insieme delle concatenazioni troncate a lunghezza massima k.
    """
    if len(L1) == 0:
        print("Insieme L1 vuoto")
        return set()
    if len(L2) == 0:
        print("Insieme L2 vuoto")
        return set()
    if k <= 0:
        print("Valore di k non valido")
        return set()

    risultato = set()
    for simbolo1 in L1:
        for simbolo2 in L2:
            concat = simbolo1 + simbolo2
            if len(concat) <= k:
                risultato.add(concat)
            else:
                risultato.add(concat[:k])
    return risultato


def oplus_multi(lista_insiemi: list[set[tuple[str, ...]]], k: int) -> set[tuple[str, ...]]:
    """
    Esegue l'operazione ⊕_k (oplus_k) su una lista di insiemi di sequenze,
    concatenando gli elementi in ordine e troncatando a lunghezza massima k.

    Algoritmo:
      - Parte da risultato = { () } (solo la stringa vuota).
      - Per ogni insieme di sequenze nella lista:
        * Concatena ciascun prefisso già costruito con ciascuna sequenza dell’insieme.
        * Se la concatenazione eccede la lunghezza k, viene troncata ai primi k simboli.
        * Aggiorna il risultato con tutte le nuove concatenazioni.
      - Se in un passaggio l’insieme diventa vuoto, interrompe la costruzione.

    Scopo:
      - Usato nel calcolo di FIRST_k e FOLLOW_k per generare tutte le possibili
        stringhe di lookahead fino a lunghezza k.

    Parametri
    ----------
    lista_insiemi : list[set[tuple[str, ...]]]
        Lista di insiemi, ciascuno contenente tuple di simboli.
        Ogni insieme corrisponde a FIRST_k di un simbolo della produzione.
    k : int
        Lunghezza massima del lookahead (limite delle concatenazioni).

    Ritorna
    -------
    set[tuple[str, ...]]
        Insieme di tuple di simboli, ognuna lunga al massimo k.
    """
    risultato = {()}
    for insieme_sym in lista_insiemi:
        new_risultato = set()
        for prefisso in risultato:
            for seq in insieme_sym:
                combina = prefisso + seq
                if len(combina) > k:
                    combina = combina[:k]
                new_risultato.add(combina)
        risultato = new_risultato
        if not risultato:
            break
    return risultato


def insiemi_aus_builder(
    grammatica: dict[str, object],
    P: dict[str, list[list[str]]],
    k: int
) -> dict[str, set[str]]:
    """
    Calcola gli insiemi FIRST_k per tutti i simboli (terminali e non terminali)
    della grammatica, restituendo una mappa { simbolo -> FIRST_k(simbolo) } dove
    ogni elemento è una stringa ('' rappresenta ε).

    Logica:
      - Inizializzazione:
        * Per ogni terminale t: FIRST_k(t) = { t }.
        * Per ogni non terminale A:
            - se esiste A → ε, inserisce '' (epsilon) in FIRST_k(A).
            - se esiste A → α con soli terminali, aggiunge il prefisso di α
              lungo al più k (o l’intera α se più corta di k e la produzione è tutta terminale).
      - Iterazione a punto fisso:
        * Per ogni produzione A → X1 X2 ... Xn:
            - compone gli insiemi FIRST_k(X1), FIRST_k(X2), ..., FIRST_k(Xn)
              tramite `oplus_multi`, tronca a lunghezza k e aggiunge a FIRST_k(A).
        * Ripete finché non ci sono più cambiamenti.
      - Gestione di ε:
        * ε è rappresentato come stringa vuota '' nelle strutture di output.
        * Se ε compare insieme ad altri simboli nel corpo di una produzione,
          viene segnalato come errore (produzione non ammessa).

    Parametri
    ----------
    grammatica : dict
        Dizionario con chiavi:
          - 'T': insieme dei terminali
          - 'N': insieme dei non terminali
          - 's': simbolo iniziale (non usato direttamente qui)
          - 'P': dizionario delle produzioni
    P : dict[str, list[list[str]]]
        Le produzioni della grammatica nel formato { A: [[sym,...], ...] }.
        Generalmente è grammatica['P'] passato esplicitamente.
    k : int
        Valore del lookahead (lunghezza massima delle stringhe in FIRST_k).

    Ritorna
    -------
    dict[str, set[str]]
        Mappa dai simboli ai loro FIRST_k, dove ciascun insieme contiene stringhe
        di terminali lunghe al più k; la stringa vuota '' rappresenta ε.

    Note
    ----
    - La funzione stampa messaggi diagnostici (iterazioni, aggiornamenti, avvisi)
      utili per il debugging.
    - Se compaiono simboli non presenti in T ∪ N, vengono trattati come terminali
      "nuovi" e aggiunti dinamicamente.
    """

    EPSILON = ()
    EPS_SYMBOLS = {'ε', ''}

    if 'T' in grammatica and 'N' in grammatica:
        nonterminali = set(grammatica['N'])
        terminali = set(grammatica['T']) 

    F: dict[str, set[tuple[str, ...]]] = {}

    for t in terminali:
        F[t] = {(t,)}

    for A, produzioni in P.items():
        F[A] = set()
        for prod in produzioni:
            if not prod or (len(prod) == 1 and prod[0] in EPS_SYMBOLS):
                print(f"📦Aggiungo ε a FIRST_0({A}) per la produzione: {A} -> ε")
                F[A].add(EPSILON)
                continue

            prefisso: list[str] = []
            solo_terminali = True
            for sym in prod:
                if sym in nonterminali:
                    solo_terminali = False
                    break
                if sym in EPS_SYMBOLS:
                    continue
                prefisso.append(sym)
                if len(prefisso) == k:
                    break

            if solo_terminali:
                if len(prefisso) == k or (len(prefisso) < k and len(prod) == len(prefisso)):
                    print(f"📦Aggiungo {tuple(prefisso)} a FIRST_0({A}) per la produzione: {A} -> {' '.join(prod)}")
                    F[A].add(tuple(prefisso))

    changed = True
    it = 0
    while changed:
        it += 1
        print(f"\n--------- Iterazione {it} ---------")
        changed = False
        for A, produzioni in P.items():
            for prod in produzioni:
                print(f"\n🔎Analizzo: {A} -> {' '.join(prod) if prod else 'ε'}")
                if not prod or (len(prod) == 1 and prod[0] in EPS_SYMBOLS):
                    continue
                lista_insiemi = []
                skip_prod = False
                for sym in prod:
                    if sym in EPS_SYMBOLS:
                        print(f"⚠️Rilevato un errore nella grammatica, ε posizionato all'interno di una produzione con altri simboli, produzione: {prod}")
                        skip_prod = True
                        break
                    if sym not in F:
                        if sym not in nonterminali:
                            F[sym] = {(sym,)}
                            terminali.add(sym)
                        else:
                            F[sym] = set()
                    print(f"👁️FIRST_{k}({sym}) = {F[sym]}")
                    lista_insiemi.append(F[sym])
                if skip_prod:
                    continue
                first_seq = oplus_multi(lista_insiemi, k)
                print(f"➕Risultato di oplus_multi: {first_seq}")
                prev_size = len(F[A])
                F[A].update(first_seq)
                if len(F[A]) != prev_size:
                    print(f"❗FIRST_{k}({A}) aggiornato: {F[A]}")
                    changed = True

    firstk_result: dict[str, set[str]] = {}
    for X, tuples_set in F.items():
        string_set = set(''.join(seq) for seq in tuples_set)
        firstk_result[X] = string_set
    return firstk_result


def firstk_builder(
    grammatica: dict[str, object],
    F: dict[str, set[str]],
    k: int
) -> pd.DataFrame:
    """
    Costruisce una tabella che mostra FIRST_k per ciascuna produzione della grammatica.

    Algoritmo:
      - Per ogni produzione A → α della grammatica:
        * Se α è vuota o ε, FIRST_k(α) = { ε }.
        * Altrimenti converte ciascun simbolo di α nei corrispondenti insiemi FIRST_k
          (già calcolati e forniti in F).
        * Usa `oplus_multi` per concatenare gli insiemi parziali e tronca le stringhe
          risultanti a lunghezza k.
      - Raccoglie i risultati in una lista di dizionari.

    Output:
      - Un DataFrame pandas con colonne:
        * "Produzione" : la produzione in forma testuale (es. "A -> a B")
        * "FIRST_k"    : l’insieme calcolato, elementi ordinati e separati da virgola.

    Parametri
    ----------
    grammatica : dict
        Dizionario che rappresenta la grammatica, con chiavi 'P' per le produzioni.
    F : dict[str, set[str]]
        Dizionario degli insiemi FIRST_k già calcolati per simboli terminali e non terminali.
    k : int
        Lunghezza massima del lookahead (valore k).

    Ritorna
    -------
    pd.DataFrame
        Tabella FIRST_k delle produzioni, pronta per esportazione o visualizzazione.
    """

    righe = []
    for A, produzioni in grammatica['P'].items():
        for prod in produzioni:
            prod_str = ' '.join(prod) if prod else 'ε'
            full_str = f"{A} -> {prod_str}"

            if not prod or (len(prod) == 1 and prod[0] in {'ε', ''}):
                fk = {''}
            else:
                lista_insiemi: list[set[tuple[str, ...]]] = []
                for sym in prod:
                    ins_convertito: set[tuple[str, ...]] = set()
                    for string in F[sym]:
                        if string == '':
                            ins_convertito.add(())
                        else:
                            ins_convertito.add(tuple(string))
                    lista_insiemi.append(ins_convertito)
                fk_tuple = oplus_multi(lista_insiemi, k)
                fk = set(''.join(t) for t in fk_tuple)

            righe.append({
                "Produzione": full_str,
                f"FIRST_{k}": ', '.join('ε' if x == '' else x for x in sorted(fk))
            })
    return pd.DataFrame(righe)


def first_sequence(
    seq: list[str],
    F: dict[str, set[str]],
    k: int
) -> set[str]:
    """
    Calcola FIRST_k di una sequenza di simboli.

    Algoritmo:
      - Converte FIRST_k di ciascun simbolo della sequenza in insiemi di tuple.
      - Usa `oplus_multi` per concatenare gli insiemi parziali, troncando le stringhe
        risultanti a lunghezza k.
      - Converte le tuple ottenute in stringhe.

    Parametri
    ----------
    seq : list[str]
        Sequenza di simboli (terminali o non terminali).
    F : dict[str, set[str]]
        Dizionario con gli insiemi FIRST_k già calcolati per tutti i simboli.
    k : int
        Valore del lookahead (massima lunghezza delle stringhe).

    Ritorna
    -------
    set[str]
        L’insieme FIRST_k(seq), rappresentato come stringhe.
    """
    lista_insiemi: list[set[tuple[str, ...]]] = []
    for sym in seq:
        lista_insiemi.append(set(tuple(s) for s in F[sym]))
    tuples = oplus_multi(lista_insiemi, k)
    return set(''.join(t) for t in tuples)


def combine_prefix(
    prefisso: tuple[str, ...],
    insieme_follow: set[str],
    k: int
) -> set[str]:
    """
    Concatena un prefisso con ciascun elemento di un insieme FOLLOW,
    troncando le stringhe risultanti a lunghezza k.

    Utilizzato per calcolare le stringhe di lookahead in FOLLOW_k:
      se B è seguito da una sequenza β, e vogliamo combinare FIRST_k(β)
      con FOLLOW_k(A), questa funzione gestisce la concatenazione limitata.

    Parametri
    ----------
    prefisso : tuple[str, ...]
        Prefisso (tipicamente una stringa proveniente da FIRST_k).
    insieme_follow : set[str]
        Insieme di stringhe del FOLLOW di un non terminale.
    k : int
        Lunghezza massima da mantenere nella concatenazione.

    Ritorna
    -------
    set[str]
        Insieme di stringhe risultanti dalla concatenazione prefisso+follow,
        ciascuna troncata a k caratteri.
    """
    risultato = set()
    for suffisso in insieme_follow:
        combina = (tuple(prefisso) + tuple(suffisso))[:k]
        risultato.add(''.join(combina))
    return risultato


def followk_builder(
    grammatica: dict[str, object],
    F: dict[str, set[str]],
    k: int
) -> pd.DataFrame:
    
    """
    Calcola gli insiemi FOLLOW_k per tutti i non terminali della grammatica
    e li restituisce in un DataFrame pandas.

    Algoritmo:
      - Inizializza FOLLOW_k(A) = ∅ per tutti i non terminali,
        eccetto FOLLOW_k(S) che contiene il simbolo '$' (EOF).
      - Itera fino a convergenza:
        * Per ogni produzione A → α B β:
            - Se β non è vuoto:
                calcola FIRST_k(β) e concatena ogni stringa con FOLLOW_k(A),
                aggiungendo il risultato a FOLLOW_k(B).
            - Se β è vuoto:
                aggiunge FOLLOW_k(A) direttamente a FOLLOW_k(B).
        * Ripete finché non ci sono più aggiornamenti.
      - Stampa i dettagli del calcolo iterativo (utile per debugging).

    Output:
      - Restituisce un DataFrame con due colonne:
          * "Non Terminale"
          * "FOLLOW_k" (insieme dei simboli, con '$' mostrato come '\$' per leggibilità)

    Parametri
    ----------
    grammatica : dict
        Dizionario della grammatica con chiavi:
        - 'N': insieme dei non terminali
        - 'P': dizionario delle produzioni
        - 's': simbolo iniziale
    F : dict[str, set[str]]
        Insiemi FIRST_k già calcolati.
    k : int
        Valore del lookahead.

    Ritorna
    -------
    pd.DataFrame
        Tabella con una riga per ogni non terminale e il suo insieme FOLLOW_k.
    """

    nonterminali = grammatica['N']
    produzioni = grammatica['P']
    start = grammatica['s']

    follow: dict[str, set[str]] = {nt: set() for nt in nonterminali}
    follow[start].add('$')

    changed = True
    it = 0
    while changed:
        it += 1
        print(f"\n--------- Iterazione {it} ---------")
        changed = False
        for A, prods in produzioni.items():
            for prod in prods:
                print(f"🔎 Sto analizzando la produzione {A} -> {' '.join(prod) if prod else 'ε'}")
                for i, B in enumerate(prod):
                    if B not in nonterminali:
                        continue
                    beta = prod[i+1:]
                    if beta:
                        beta_first = first_sequence(beta, F, k)
                        for w1 in beta_first:
                            follow_w = combine_prefix(w1, follow[A], k)
                            before = len(follow[B])
                            follow[B].update(follow_w)
                            if len(follow[B]) > before:
                                print(f"❗follow[{B}] aggiornata: {follow[B]} (beta pieno)")
                                changed = True
                    else:
                        before = len(follow[B])
                        follow[B].update(follow[A])
                        if len(follow[B]) > before:
                            print(f"❗follow[{B}] aggiornata: {follow[B]} (beta vuoto)")
                            changed = True
                    print(f"👁️follow[{B}] attuale = {follow[B]}")

    righe = []
    for nt in nonterminali:
        righe.append({
            "Non Terminale": nt,
            f"FOLLOW_{k}": ', '.join(s.replace('$', '\\$') for s in sorted(follow[nt]))
        })
    return pd.DataFrame(righe)


def parsing_table_builder(
    grammatica: dict[str, object],
    firstk: dict[str, set[str]],
    followk: dict[str, set[str]],
    k: int,
    debug: bool = False
) -> dict[str, dict[str, list[str]]]:
    
    """
    Costruisce la tabella di parsing LL(k) a partire da una grammatica
    e dagli insiemi FIRST_k e FOLLOW_k.

    Algoritmo:
      - Per ogni produzione A → α:
        1. Calcola FIRST_k(α).
        2. Se ε ∈ FIRST_k(α), unisce a FIRST_k(α) anche FOLLOW_k(A)
           (tenendo conto del troncamento a lunghezza k).
        3. Gli insiemi risultanti definiscono i lookahead che selezionano
           quella produzione.
      - Inserisce la produzione corrispondente nella cella M[A, lookahead].
      - Se debug=True, stampa tutti i passaggi intermedi.

    Struttura della tabella:
      parsing_table[A][lookahead] = lista_di_produzioni_possibili

    Parametri
    ----------
    grammatica : dict
        Dizionario con chiavi:
        - 'N': insieme dei non terminali
        - 'P': dizionario delle produzioni
    firstk : dict[str, set[str]]
        Mappa FIRST_k calcolata per tutti i simboli.
    followk : dict[str, set[str]]
        Mappa FOLLOW_k calcolata per tutti i non terminali.
    k : int
        Valore di lookahead.
    debug : bool, opzionale
        Se True, stampa a video i dettagli di calcolo.

    Ritorna
    -------
    dict[str, dict[str, list[str]]]
        Tabella di parsing LL(k) nel formato:
        { nonterminale: { lookahead: [produzioni] } }
    """

    EPSILON = ''

    def strset_to_tupleset(S: set[str]) -> set[tuple[str, ...]]:
        out: set[tuple[str, ...]] = set()
        for s in S:
            out.add(tuple(s) if s != '' else ())
        return out

    def tupleset_to_strset(T: set[tuple[str, ...]]) -> set[str]:
        return set(''.join(t) for t in T)

    nonterminali = grammatica['N']
    parsing_table: dict[str, dict[str, list[str]]] = {A: {} for A in nonterminali}
    P = grammatica['P']

    follow_tuples = {A: strset_to_tupleset(followk[A]) for A in nonterminali}

    for A, produzioni in P.items():
        for prod in produzioni:
            prod_str = ' '.join(prod) if prod else 'ε'
            if debug:
                print(f"\n>> Elaboro produzione: {A} -> {prod_str}")

            if not prod or (len(prod) == 1 and prod[0] in {'ε', EPSILON}):
                first_alpha_strs: set[str] = {EPSILON}
            else:
                lista_insiemi: list[set[tuple[str, ...]]] = []
                for sym in prod:
                    lista_insiemi.append(strset_to_tupleset(firstk[sym]))
                fk_tuple = oplus_multi(lista_insiemi, k)
                first_alpha_strs = tupleset_to_strset(fk_tuple)

            if debug:
                print(f"First_k({prod_str}) = {first_alpha_strs}")

            lookEffettivi: set[str] = set()
            for beta in first_alpha_strs:
                if beta == EPSILON:
                    fusione = oplus_multi([{()}, follow_tuples[A]], k)
                    insDaAggiungere = tupleset_to_strset(fusione)
                    lookEffettivi |= insDaAggiungere
                    if debug:
                        print(f"  β = ε, completiamo con Follow_k({A}) -> {insDaAggiungere}")
                else:
                    if len(beta) == k:
                        lookEffettivi.add(beta)
                        if debug:
                            print(f"  β = {beta} (len=k), inserito diretto")
                    else:
                        fusione = oplus_multi([{tuple(beta)}, follow_tuples[A]], k)
                        insDaAggiungere = tupleset_to_strset(fusione)
                        lookEffettivi |= insDaAggiungere
                        if debug:
                            print(f"β = {beta} (len<{k}), completiamo con Follow_k({A}) -> {insDaAggiungere}")

            if debug:
                print(f"Lookahead effettivi per {A} -> {prod_str}: {lookEffettivi}")

            for lookahead in lookEffettivi:
                if lookahead not in parsing_table[A]:
                    parsing_table[A][lookahead] = []
                parsing_table[A][lookahead].append(f"{A} -> {prod_str}")
                if debug:
                    print(f"  Inserito in M[{A}, {lookahead}]")

    return parsing_table


def gen_look(terminali: set[str], k: int) -> list[str]:
    """
    Genera tutte le possibili stringhe di lookahead di lunghezza esattamente k,
    composte dai simboli terminali forniti.

    Algoritmo ricorsivo:
      - Caso base: se k = 0, restituisce [''] (stringa vuota).
      - Caso ricorsivo: genera tutte le stringhe di lunghezza k-1
        e concatena ciascun terminale a ognuna di esse.

    Parametri
    ----------
    terminali : set[str]
        Insieme dei simboli terminali della grammatica.
    k : int
        Lunghezza delle stringhe di lookahead da generare.

    Ritorna
    -------
    list[str]
        Lista di stringhe composte dai terminali, tutte di lunghezza k.
    """
    if k == 0:
        return ['']
    prec = gen_look(terminali, k - 1)
    risultato = []
    for p in prec:
        for t in terminali:
            risultato.append(p + t)
    return risultato


def column_generator(terminali: set[str], k: int) -> list[str]:
    """
    Genera l’elenco delle colonne (lookahead) per la tabella di parsing LL(k).

    Algoritmo:
      1. Genera tutte le possibili stringhe di terminali di lunghezza esattamente k.
      2. Genera tutte le possibili stringhe di lunghezza < k e aggiunge il simbolo
         di fine input '$' in coda.
      3. Aggiunge sempre la colonna '$' da sola.
      4. Rimuove i duplicati usando un set e restituisce l’elenco ordinato.

    Parametri
    ----------
    terminali : set[str]
        Insieme dei simboli terminali della grammatica.
    k : int
        Valore del lookahead (lunghezza massima delle stringhe considerate).

    Ritorna
    -------
    list[str]
        Lista ordinata delle stringhe di lookahead da usare come intestazioni
        della tabella di parsing.
    """
    colonne = set()

    for s in gen_look(terminali, k):
        colonne.add(s)
    for i in range(1, k):
        for s in gen_look(terminali, i):
            colonne.add(s + '$')
    colonne.add('$')

    print(f"🔎 Colonne lookahead generate: {sorted(colonne)}")
    return sorted(colonne)


def row_generator(parsing_table: dict[str, dict[str, str]], lookaheads: list[str]) -> list[dict]:
    """
    Costruisce le righe della tabella di parsing LL(k) in formato tabellare.

    Algoritmo:
      - Per ciascun non terminale A nella parsing_table:
        * Crea un dizionario che rappresenta la riga della tabella.
        * La chiave "Non Terminale" contiene A.
        * Per ogni lookahead generato, inserisce nella cella
          la lista delle produzioni corrispondenti, concatenata con ' | '.
        * Se non ci sono produzioni per un lookahead, la cella è vuota.

    Parametri
    ----------
    parsing_table : dict
        Tabella LL(k) nel formato { nonterminale: { lookahead: [produzioni] } }.
    lookaheads : list[str]
        Lista ordinata dei simboli di lookahead da usare come intestazioni di colonna.

    Ritorna
    -------
    list[dict]
        Lista di dizionari, ciascuno corrispondente a una riga della tabella,
        pronta per la conversione in DataFrame.
    """
    righe = []
    for A, regole in parsing_table.items():
        riga = {'Non Terminale': A}
        for look in lookaheads:
            produzione = regole.get(look, [])
            riga[look] = ' | '.join(produzione)
        righe.append(riga)
    return righe


def parsing_table_to_df_impl(
    parsing_table: dict[str, dict[str, str]],
    terminali: set[str],
    k: int
) -> pd.DataFrame:
    """
    Converte la tabella di parsing LL(k) in un DataFrame pandas (versione "completa").

    Algoritmo:
      1. Genera l’elenco di tutte le possibili stringhe di lookahead
         (di lunghezza ≤ k) a partire dall’insieme dei terminali,
         includendo anche il simbolo speciale '$'.
      2. Costruisce una riga per ciascun non terminale,
         con una colonna per ogni lookahead.
      3. Inserisce nella cella corrispondente la produzione associata,
         oppure una stringa vuota se non esiste.

    Parametri
    ----------
    parsing_table : dict
        Tabella LL(k) nel formato { nonterminale: { lookahead: [produzioni] } }.
    terminali : set[str]
        Insieme dei terminali della grammatica.
    k : int
        Valore del lookahead.

    Ritorna
    -------
    pd.DataFrame
        DataFrame con:
          - Colonna "Non Terminale"
          - Una colonna per ciascun lookahead generato
    """
    lookaheads = column_generator(terminali, k)
    print(f"\n🔎 Lookaheads finali usati per la tabella: {lookaheads}\n")
    righe = row_generator(parsing_table, lookaheads)
    return pd.DataFrame(righe)


def first_dict_to_df(first_map: dict) -> pd.DataFrame:
    """
    Converte una mappa FIRST_k in un DataFrame pandas.

    Scopo:
      - A partire da un dizionario { simbolo: insieme_di_stringhe },
        costruisce una tabella pronta per l’esportazione in Excel.

    Comportamento:
      - Ordina i simboli alfabeticamente.
      - Per ciascun simbolo crea una riga con:
          * "Simbolo"   : il simbolo terminale o non terminale
          * "FIRST_k"   : gli elementi dell’insieme FIRST_k, ordinati e separati da virgola.

    Parametri
    ----------
    first_map : dict
        Dizionario che associa a ciascun simbolo il proprio insieme FIRST_k.

    Ritorna
    -------
    pd.DataFrame
        DataFrame con due colonne: Simbolo e FIRST_k.
    """
    rows = []
    for sym, ss in sorted(first_map.items()):
        rows.append({'Simbolo': sym, 'FIRST_k': ', '.join(sorted(ss))})
    return pd.DataFrame(rows)


def follow_df_normalize(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalizza la rappresentazione degli insiemi FOLLOW_k in un DataFrame pandas.

    Scopo:
      - Alcune funzioni possono restituire direttamente un DataFrame,
        altre invece restituiscono un dizionario { nonterminale: insieme_di_stringhe }.
      - Questa funzione uniforma entrambe le situazioni in un unico formato tabellare.

    Comportamento:
      - Se `df` è già un DataFrame, lo ritorna invariato.
      - Se `df` è un dizionario, lo converte in DataFrame con colonne:
          * "Nonterminale"
          * "FOLLOW_k" (contenente gli elementi ordinati e separati da virgola).

    Parametri
    ----------
    df : pd.DataFrame | dict[str, set[str]]
        Rappresentazione degli insiemi FOLLOW_k, già in forma tabellare o come dizionario.

    Ritorna
    -------
    pd.DataFrame
        DataFrame con due colonne: Nonterminale e FOLLOW_k.
    """
    if isinstance(df, pd.DataFrame):
        return df
    rows = []
    for A, s in sorted(df.items()):
        rows.append({'Nonterminale': A, 'FOLLOW_k': ', '.join(sorted(s))})
    return pd.DataFrame(rows)


def parsing_table_to_df(parsing_table: dict, terminals: set, k: int) -> pd.DataFrame:
    """
    Converte la tabella di parsing LL(k) in un DataFrame pandas
    pronto per l'esportazione in Excel.

    Procedura:
      - Tenta di costruire una tabella "completa" con colonne fisse
        (una colonna per ogni lookahead possibile), richiamando
        `parsing_table_to_df_impl`.
      - Se questa operazione fallisce (ad esempio per problemi di formattazione),
        ricade su una rappresentazione più semplice, dove ogni riga contiene:
          * Nonterminale
          * Lookahead
          * Produzioni corrispondenti (concatenate con '|').

    Parametri
    ----------
    parsing_table : dict
        Tabella di parsing generata dall'algoritmo LL(k), nel formato:
        { nonterminale: { lookahead: [produzioni] } }
    terminals : set
        Insieme dei terminali della grammatica.
    k : int
        Valore del lookahead.

    Ritorna
    -------
    pd.DataFrame
        DataFrame contenente la tabella di parsing, in formato tabellare
        pronto per l'esportazione in Excel.
    """
    try:
        return parsing_table_to_df_impl(parsing_table, terminals, k)
    except Exception:
        records = []
        for A, cols in parsing_table.items():
            for la, prods in cols.items():
                records.append({'Nonterminale': A, 'Lookahead': la, 'Produzioni': ' | '.join(prods)})
        return pd.DataFrame(records)


def followk_map_builder(grammatica: dict[str, object], F: dict[str, set[str]], k: int) -> dict[str, set[str]]:
    """
    Calcola gli insiemi FOLLOW_k per tutti i non terminali della grammatica.

    Algoritmo:
      - Inizializza FOLLOW_k(A) = ∅ per tutti i non terminali A,
        tranne FOLLOW_k(S) che contiene il simbolo speciale '$'
        (fine dell’input).
      - Itera finché ci sono cambiamenti:
        * Per ogni produzione A → α B β:
            - Se β non è vuoto:
                aggiunge a FOLLOW_k(B) le stringhe ottenute concatenando
                FIRST_k(β) con FOLLOW_k(A), troncate a lunghezza k.
            - Se β è vuoto:
                aggiunge FOLLOW_k(A) a FOLLOW_k(B).
      - Continua finché non ci sono più aggiornamenti.

    Parametri
    ----------
    grammatica : dict
        La grammatica con chiavi:
        - 'N': insieme dei non terminali
        - 'P': dizionario delle produzioni
        - 's': simbolo iniziale
    F : dict[str, set[str]]
        Dizionario degli insiemi FIRST_k già calcolati.
    k : int
        Valore del lookahead (lunghezza massima delle stringhe in FIRST/FOLLOW).

    Ritorna
    -------
    dict[str, set[str]]
        Mappa { non_terminale: FOLLOW_k(non_terminale) } con stringhe
        (epsilon rappresentato da stringa vuota).
    """
    nonterminali = grammatica['N']
    produzioni = grammatica['P']
    start = grammatica['s']
    follow: dict[str, set[str]] = {nt: set() for nt in nonterminali}
    follow[start].add('$')

    changed = True
    while changed:
        changed = False
        for A, prods in produzioni.items():
            for prod in prods:
                for i, B in enumerate(prod):
                    if B not in nonterminali:
                        continue
                    beta = prod[i+1:]
                    if beta:
                        beta_first = first_sequence(beta, F, k)
                        for w1 in beta_first:
                            follow_w = combine_prefix(w1, follow[A], k)
                            before = len(follow[B])
                            follow[B].update(follow_w)
                            if len(follow[B]) > before:
                                changed = True
                    else:
                        before = len(follow[B])
                        follow[B].update(follow[A])
                        if len(follow[B]) > before:
                            changed = True

    clean: dict[str, set[str]] = {}
    for nt, s in follow.items():
        clean[nt] = set(''.join(t) if isinstance(t, tuple) else t for t in s)
    return clean

def nuovi_nonterminali(base: str, N: set[str], T: set[str]) -> str:
    """
    Genera un nuovo simbolo non terminale ausiliario.

    Criteri:
      - Il simbolo deve essere costituito da un singolo carattere maiuscolo (A..Z).
      - Non deve già comparire né nell’insieme dei non terminali N,
        né nell’insieme dei terminali T.
      - Il parametro 'base' non viene usato direttamente: la scelta avviene
        scandendo l’alfabeto in ordine fino a trovare la prima lettera libera.

    Se non sono disponibili lettere maiuscole non utilizzate, solleva
    un'eccezione (RuntimeError), poiché non è prevista la generazione di nomi
    più lunghi o con suffissi numerici.

    Parametri
    ----------
    base : str
        Non terminale di partenza (non influisce sul nome scelto).
    N : set[str]
        Insieme dei non terminali già definiti.
    T : set[str]
        Insieme dei terminali già definiti.

    Ritorna
    -------
    str
        Un nuovo non terminale (singolo carattere maiuscolo) non ancora usato.
    """
    usati = set(N) | set(T)
    for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
        if c not in usati:
            return c
    raise RuntimeError("Non ci sono lettere maiuscole libere per creare un nuovo non terminale a singolo carattere.")


def rileva_ricorsione_sx(P: dict[str, list[list[str]]], N: set[str]) -> dict:
    """
    Rileva i non terminali che presentano ricorsione sinistra
    immediata o indiretta in una grammatica.

    Definizioni
    -----------
    - Ricorsione sinistra immediata:
        Una produzione della forma A → A α.
    - Ricorsione sinistra indiretta:
        Esiste una catena A ⇒+ A γ che passa attraverso altri non terminali,
        ad esempio A → B ... , B ⇒+ A ...

    Algoritmo
    ---------
    1. Scansione diretta delle produzioni per trovare la ricorsione immediata.
    2. Costruzione di un grafo di dipendenze tra non terminali (archi A→B se
       esiste una produzione A → B ...).
    3. Per ciascun non terminale, ricerca in profondità sul grafo:
       se esiste un ciclo che riporta ad A stesso, e A non è già
       marcato con ricorsione immediata, allora A ha ricorsione indiretta.

    Parametri
    ----------
    P : dict[str, list[list[str]]]
        Produzioni della grammatica, nel formato:
        { non_terminale: [produzioni] }, con produzioni = liste di simboli.
    N : set[str]
        Insieme dei non terminali della grammatica.

    Ritorna
    -------
    dict
        Dizionario con due insiemi:
        - 'immediata': non terminali con ricorsione immediata
        - 'indiretta': non terminali con ricorsione indiretta
    """
    imm = set()
    for A, prods in P.items():
        for prod in prods:
            if len(prod) >= 1 and prod[0] == A:
                imm.add(A)
                break

    adj = {A: set() for A in N}
    for A, prods in P.items():
        for prod in prods:
            if prod and (prod[0] in N):
                adj[A].add(prod[0])

    ind = set()
    for start in N:
        stack = [start]
        visti = set()
        while stack:
            u = stack.pop()
            for v in adj.get(u, ()):
                if v not in visti:
                    visti.add(v)
                    stack.append(v)
        if start in visti and start not in imm:
            ind.add(start)

    return {'immediata': imm, 'indiretta': ind}


def elimina_ricorsione_imm(A: str, P: dict[str, list[list[str]]], N: set[str], T: set[str]):
    """
    Elimina la ricorsione sinistra immediata da un non terminale A.

    Una ricorsione immediata ha la forma:
        A → A α1 | A α2 | ... | A αn | β1 | β2 | ... | βm
    dove:
        - αi sono sequenze (anche vuote) di simboli,
        - βj sono sequenze che non iniziano con A.

    Algoritmo:
      1. Divide le produzioni di A in:
         - alphas: quelle che iniziano con A (ricorsioni immediate),
         - betas : tutte le altre produzioni.
      2. Se non ci sono alphas, la funzione termina.
      3. Altrimenti crea un nuovo non terminale A′ (scelto come una lettera maiuscola
         libera non presente né in N né in T).
      4. Riscrive le produzioni di A come:
            A → β1 A′ | β2 A′ | ... | βm A′
         (se betas è vuoto: A → A′)
      5. Definisce le produzioni di A′ come:
            A′ → α1 A′ | α2 A′ | ... | αn A′ | ε
      6. Aggiorna P e N con le nuove produzioni e il nuovo simbolo.

    Parametri
    ----------
    A : str
        Non terminale da trasformare.
    P : dict[str, list[list[str]]]
        Dizionario delle produzioni della grammatica.
    N : set[str]
        Insieme dei non terminali.
    T : set[str]
        Insieme dei terminali.

    Ritorna
    -------
    None
        Modifica in place le produzioni P e l’insieme N.
    """
    prods = P.get(A, [])
    alphas, betas = [], []

    for prod in prods:
        if len(prod) >= 1 and prod[0] == A:
            alphas.append(prod[1:])
        else:
            betas.append(prod)

    if not alphas:
        return

    A_unico = nuovi_nonterminali(A, N, T)
    N.add(A_unico)

    nuove_prod_A = []
    if betas:
        for beta in betas:
            nuove_prod_A.append(beta + [A_unico])
    else:
        nuove_prod_A.append([A_unico])
    P[A] = nuove_prod_A

    nuove_prod_Ap = []
    for alpha in alphas:
        nuove_prod_Ap.append(alpha + [A_unico])
    nuove_prod_Ap.append([])  # ε
    P[A_unico] = nuove_prod_Ap


def elimina_ricorsione_sx(grammatica: dict) -> tuple[dict, dict]:
    """
    Elimina la ricorsione sinistra (sia indiretta che immediata) da una grammatica,
    applicando l’algoritmo classico di trasformazione.

    Algoritmo:
      1. Si definisce un ordine dei non terminali (per default: simbolo iniziale seguito
         dagli altri in ordine alfabetico).
      2. Per ogni non terminale Ai, con i = 1..n:
         - Per ogni j < i, sostituisce nelle produzioni di Ai ogni occorrenza di Aj
           come primo simbolo con le produzioni equivalenti di Aj (ricorsione indiretta).
         - Elimina quindi l’eventuale ricorsione sinistra immediata presente in Ai
           usando la riscrittura standard con un nuovo non terminale ausiliario.
      3. Continua fino a trasformare tutte le produzioni.

    Parametri
    ----------
    grammatica : dict
        Dizionario che rappresenta la grammatica, con chiavi:
        - 'T': insieme dei terminali
        - 'N': insieme dei non terminali
        - 's': simbolo iniziale
        - 'P': produzioni nel formato { testa: [produzioni] }

    Ritorna
    -------
    tuple[dict, dict]
        - Una nuova grammatica equivalente, priva di ricorsione sinistra.
        - Un report con:
            'modificata': bool (True se la grammatica è stata modificata),
            'prima'     : insiemi di ricorsione immediata e indiretta prima della trasformazione,
            'dopo'      : insiemi di ricorsione immediata e indiretta dopo la trasformazione.
    """
    T, N = set(grammatica['T']), set(grammatica['N'])
    P = {A: [list(prod) for prod in prods] for A, prods in grammatica['P'].items()}
    ordine = [grammatica['s']] + sorted(N - {grammatica['s']})
    report_prima = rileva_ricorsione_sx(P, N)

    for i, Ai in enumerate(ordine):
        for j in range(i):
            Aj = ordine[j]
            nuove_produzioni = []
            for prod in P.get(Ai, []):
                if prod and prod[0] == Aj:
                    gamma = prod[1:]
                    for delta in P.get(Aj, []):
                        if delta:
                            nuove_produzioni.append(delta + gamma)
                        else:
                            nuove_produzioni.append(gamma)
                else:
                    nuove_produzioni.append(prod)
            P[Ai] = nuove_produzioni

        elimina_ricorsione_imm(Ai, P, N, T)

    report_dopo = rileva_ricorsione_sx(P, N)
    Gp = {'T': T, 'N': N, 's': grammatica['s'], 'P': P}
    modificata = bool(report_prima['immediata'] or report_prima['indiretta'])
    return Gp, {'modificata': modificata, 'prima': report_prima, 'dopo': report_dopo}


def controllo_e_risoluzione_ricorsione_sinistra(grammatica: dict) -> dict:
    """
    Rileva ed elimina la ricorsione sinistra da una grammatica.

    Questa è la funzione di alto livello che coordina i controlli:
      1. Analizza la grammatica per individuare non terminali con
         ricorsione sinistra immediata o indiretta.
      2. Se viene trovata ricorsione, invoca l’algoritmo di eliminazione
         (elimina_ricorsione_sx) che riscrive le produzioni seguendo
         la procedura standard.
      3. Stampa un breve report a video con:
         - quali non terminali avevano ricorsione sinistra,
         - se l’eliminazione è andata a buon fine,
         - eventuali nuovi non terminali introdotti.

    Parametri
    ----------
    grammatica : dict
        Dizionario con la rappresentazione della grammatica, contenente:
        - 'T': insieme dei terminali
        - 'N': insieme dei non terminali
        - 's': simbolo iniziale
        - 'P': dizionario delle produzioni { testa: [produzioni] }

    Ritorna
    -------
    dict
        Una grammatica equivalente ma priva di ricorsione sinistra
        (o la grammatica originale se non è stata trovata ricorsione).
    """
    report = rileva_ricorsione_sx(grammatica['P'], set(grammatica['N']))
    if report['immediata'] or report['indiretta']:
        print("Rilevata ricorsione sinistra.")
        if report['immediata']:
            print("   - Immediata su:", ", ".join(sorted(report['immediata'])))
        if report['indiretta']:
            print("   - Indiretta che coinvolge:", ", ".join(sorted(report['indiretta'])))
        Gp, rep2 = elimina_ricorsione_sx(grammatica)
        if rep2['dopo']['immediata'] or rep2['dopo']['indiretta']:
            print("Attenzione: non è stato possibile eliminare tutta la ricorsione sinistra.")
        else:
            print("Ricorsione sinistra eliminata.")
        nuovi = set(Gp['N']) - set(grammatica['N'])
        if nuovi:
            print("   Nuovi non terminali creati:", ", ".join(sorted(nuovi)))
        return Gp
    else:
        print("Nessuna ricorsione sinistra rilevata.")
        return grammatica

def lista_lcp(seq1: list[str], seq2: list[str]) -> list[str]:
    """
    Calcola il prefisso comune più lungo (Longest Common Prefix) tra due sequenze di simboli.

    Questa funzione di supporto prende in input due produzioni rappresentate come
    liste di simboli e determina il prefisso iniziale che esse hanno in comune.

    Parametri
    ----------
    seq1 : list[str]
        Prima produzione (sequenza di simboli).
    seq2 : list[str]
        Seconda produzione (sequenza di simboli).

    Ritorna
    -------
    list[str]
        Lista di simboli che costituiscono il prefisso comune più lungo.
        Se non c’è alcun simbolo in comune in posizione iniziale, ritorna una lista vuota.
    """
    m = min(len(seq1), len(seq2))
    out = []
    for i in range(m):
        if seq1[i] == seq2[i]:
            out.append(seq1[i])
        else:
            break
    return out

def lcp(produzioni: list[list[str]]) -> list[str]:
    """
    Trova il prefisso comune più lungo tra un insieme di produzioni.

    La funzione scorre tutte le produzioni e calcola progressivamente
    il prefisso comune più lungo. Viene utilizzata per identificare
    possibili fattorizzazioni sinistre.

    Parametri
    ----------
    produzioni : list[list[str]]
        Lista di produzioni, ciascuna rappresentata come lista di simboli.

    Ritorna
    -------
    list[str]
        Il prefisso comune più lungo (almeno tra due produzioni).
        Se non viene trovato alcun prefisso comune non vuoto, ritorna [].
    """
    if len(produzioni) < 2:
        return []
    pref = None
    for p in produzioni:
        if pref is None:
            pref = list(p)
        else:
            pref = lista_lcp(pref, p)
        if not pref:
            return []
    return pref if pref else []

def fattorizza_testa(A: str, P: dict[str, list[list[str]]], N: set[str], T: set[str], min_len: int) -> bool:
    """
    Prova ad applicare una singola fattorizzazione sinistra sul non terminale A.

    Passaggi:
      1. Analizza le produzioni di A per trovare il prefisso comune più lungo
         condiviso da almeno due produzioni.
      2. Se la lunghezza del prefisso è maggiore o uguale a min_len, crea
         un nuovo non terminale A' che rappresenta la parte variabile
         dopo il prefisso.
      3. Riscrive le produzioni di A nella forma:
            A -> prefisso A' | (altre produzioni non fattorizzate)
            A' -> β1 | β2 | ... | ε (se necessario)
      4. Aggiorna insiemi N e P di conseguenza.

    Parametri
    ----------
    A : str
        Non terminale da esaminare.
    P : dict[str, list[list[str]]]
        Dizionario delle produzioni { testa: [produzioni] }.
    N : set[str]
        Insieme dei non terminali.
    T : set[str]
        Insieme dei terminali.
    min_len : int
        Lunghezza minima del prefisso da considerare per la fattorizzazione
        (tipicamente k).

    Ritorna
    -------
    bool
        True se la fattorizzazione è stata applicata (modifica effettuata),
        False se nessun prefisso idoneo è stato trovato.
    """
    prods = P.get(A, [])
    if len(prods) < 2:
        return False

    primo_sim: dict[str, list[list[str]]] = {}  #raggruppo le prods in base al primo simbolo, cosi poi confronto solo nelle prods con primo sim uguale
    for p in prods:
        primo = p[0] if p else 'ε'
        primo_sim.setdefault(primo, []).append(p)

    miglior_pref: list[str] = []
    for gruppo in primo_sim.values():
        if len(gruppo) < 2:
            continue
        pref = lcp(gruppo)
        if len(pref) > len(miglior_pref):
            miglior_pref = pref

    if len(miglior_pref) < min_len:   #non accettiamo pref più corti di k che già gestisce per definizione il parser
        return False  

    A_nuovo = nuovi_nonterminali(A, N, T)
    N.add(A_nuovo)

    beta_list = []
    restanti = []
    for p in prods:
        if len(p) >= len(miglior_pref) and p[:len(miglior_pref)] == miglior_pref:
            beta = p[len(miglior_pref):]
            beta_list.append(beta)
        else:
            restanti.append(p)

    P[A] = [miglior_pref + [A_nuovo]] + restanti

    nuove_Ap = []
    almeno_un_vuoto = False
    for beta in beta_list:
        if len(beta) == 0:
            almeno_un_vuoto = True
        else:
            nuove_Ap.append(beta)
    if almeno_un_vuoto:
        nuove_Ap.append([])  
    P[A_nuovo] = nuove_Ap

    return True

def fattorizzazione_sinistra(grammatica: dict, k: int) -> tuple[dict, dict]:
    """
    Applica la fattorizzazione sinistra a tutta la grammatica.

    Passaggi:
      1. Copia la grammatica iniziale.
      2. Iterativamente, per ogni non terminale, tenta di applicare
         la fattorizzazione sinistra con soglia di lunghezza >= k.
      3. Continua finché non vengono più rilevate modifiche.
      4. Restituisce la grammatica trasformata e un report.

    Parametri
    ----------
    grammatica : dict
        Dizionario che rappresenta la grammatica originale:
        - 'T': insieme dei terminali
        - 'N': insieme dei non terminali
        - 's': simbolo iniziale
        - 'P': produzioni
    k : int
        Valore k del parser LL(k). Solo i prefissi di lunghezza >= k
        vengono fattorizzati.

    Ritorna
    -------
    tuple[dict, dict]
        - La grammatica fattorizzata.
        - Un report con i campi:
          * 'modificata': bool (True se almeno un non terminale è stato fattorizzato)
          * 'soglia': int (valore minimo di lunghezza del prefisso considerato)
          * 'fattorizzate': lista di non terminali su cui è stata applicata la fattorizzazione
    """
    T, N = set(grammatica['T']), set(grammatica['N'])
    P = {A: [list(prod) for prod in prods] for A, prods in grammatica['P'].items()}
    min_len = max(1, int(k))  # se k<=0, comunque almeno 1

    modifiche = []
    progress = True
    while progress:  #ciclo su tutti i non terminali finche qualcosa non cambia
        progress = False
        for A in sorted(list(N)):  
            cambiato = fattorizza_testa(A, P, N, T, min_len)
            if cambiato:
                modifiche.append(A)
                progress = True

    Gp = {'T': T, 'N': N, 's': grammatica['s'], 'P': P}
    report = {'modificata': bool(modifiche), 'soglia': min_len, 'fattorizzate': modifiche}
    return Gp, report

def controllo_e_fattorizzazione_sinistra(grammatica: dict, k: int) -> dict:
    """
    Rileva ed elimina la fattorizzazione sinistra da una grammatica.

    Questa funzione di alto livello:
      1. Analizza la grammatica per individuare non terminali con
         produzioni che condividono prefissi comuni.
      2. Se esistono prefissi di lunghezza >= k, invoca l’algoritmo di
         fattorizzazione (fattorizzazione_sinistra) che riscrive le
         produzioni seguendo la procedura standard.
      3. Stampa un breve report a video con:
         - se la fattorizzazione è stata applicata,
         - quali non terminali sono stati modificati,
         - la soglia di lunghezza k usata.
      4. Se non è necessaria fattorizzazione, ritorna la grammatica originale.

    Parametri
    ----------
    grammatica : dict
        Dizionario con la rappresentazione della grammatica, contenente:
        - 'T': insieme dei terminali
        - 'N': insieme dei non terminali
        - 's': simbolo iniziale
        - 'P': dizionario delle produzioni { testa: [produzioni] }
    k : int
        Valore k per LL(k). Solo i prefissi di lunghezza >= k vengono fattorizzati.

    Ritorna
    -------
    dict
        Una grammatica equivalente ma priva di conflitti dovuti a
        prefissi comuni (o la grammatica originale se non è stata
        necessaria fattorizzazione).
    """
    Gp, rep = fattorizzazione_sinistra(grammatica, k)
    if rep['modificata']:
        print(f"Fattorizzazione sinistra applicata (soglia={rep['soglia']}). Teste toccate: {', '.join(rep['fattorizzate'])}")
        return Gp
    else:
        print(f"Nessuna fattorizzazione necessaria con soglia k={rep['soglia']}.")
        return grammatica

def main():
    cmd = ["python", "llk_parser_stringhe.py"] + sys.argv[1:]
    subprocess.run(cmd)

if __name__ == "__main__":
    main()