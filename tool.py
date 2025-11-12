# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import numpy as np
import io
import datetime
import xlsxwriter

# ======================================
# Costanti disciplinare
# ======================================

RI_DICT = {
    1: 0.0,  2: 0.0,  3: 0.489, 4: 0.805, 5: 1.059,
    6: 1.18, 7: 1.252, 8: 1.317, 9: 1.373, 10: 1.406,
    11: 1.419, 12: 1.445, 13: 1.46, 14: 1.471, 15: 1.485
}
CR_THRESHOLD = 0.10

LIVELLI_GIUDIZIO = [
    ("Ottimo", 1.0),
    ("Più che adeguato", 0.8),
    ("Adeguato", 0.6),
    ("Parzialmente adeguato", 0.4),
    ("Scarsamente adeguato", 0.2),
    ("Inadeguato", 0.0),
]

# Scale disciplinari (valori ammessi > 1). La parità (=1) si gestisce a parte.
SCALE_DEF = {
    "Versione 1 (1–9, Saaty)": {
        "valori": [1.0, 2, 3, 4, 5, 6, 7, 8, 9],   # ammessi principali (inclusi pari)
        "etichette": {
            1.0: "Parità",
            2: "Preferenza minima / molto piccola",
            3: "Preferenza media",
            4: "Preferenza tra media ed elevata",
            5: "Preferenza elevata",
            6: "Tra elevata e molto elevata",
            7: "Preferenza molto elevata",
            8: "Tra molto elevata e massima",
            9: "Preferenza massima"
        }
    },
    "Versione 2 (1–5 mod.)": {
        "valori": [1.0, 1.25, 1.5, 2, 3, 4, 5],
        "etichette": {
            1.0: "Parità",
            1.25: "Preferenza minima",
            1.5: "Preferenza piccola",
            2: "Preferenza media",
            3: "Preferenza elevata",
            4: "Preferenza molto elevata",
            5: "Preferenza massima"
        }
    },
    "Versione 3 (1–5 mod. fine)": {
        "valori": [1.0, 1.1, 1.25, 1.5, 2, 3, 5],
        "etichette": {
            1.0: "Parità",
            1.1: "Preferenza minima",
            1.25: "Preferenza piccola",
            1.5: "Preferenza media",
            2: "Preferenza elevata",
            3: "Preferenza molto elevata",
            5: "Preferenza massima"
        }
    },
}

# ======================================
# Utility AHP
# ======================================

def compute_ahp_weights(matrix: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
    """
    Calcola i pesi AHP (metodo media geometrica per riga).
    Restituisce (geometric_means, weights_normalized_to_sum_1).
    """
    # Evita prodotti numerici su zeri
    m = np.array(matrix, dtype=float)
    geom_means = np.exp(np.mean(np.log(m), axis=1))
    weights = geom_means / np.sum(geom_means)
    return geom_means, weights

def lambda_ci_cr(matrix: np.ndarray, weights: np.ndarray) -> tuple[float, float, float]:
    """
    Calcola λ_max, CI e CR per la matrice e il vettore pesi (definizione classica: λ_max = average(Aw_i / w_i)).
    """
    n = matrix.shape[0]
    if n <= 1:
        return (float(n), 0.0, 0.0)
    A = np.array(matrix, dtype=float)
    w = np.array(weights, dtype=float)
    Aw = A.dot(w)
    lambda_i = Aw / w
    lam = float(np.mean(lambda_i))
    ci = (lam - n) / (n - 1) if n > 1 else 0.0
    ri = RI_DICT.get(n, 1.537)  # estensione standard oltre 15
    cr = ci / ri if ri != 0 else 0.0
    return lam, ci, cr

def make_pairwise_matrix_from_choices(k: int, choices: dict[tuple[int, int], tuple[int, float]]) -> np.ndarray:
    """
    Crea la matrice kxk a partire da scelte (i, j) -> (winner_index, factor>0)
    winner_index è 0 se preferito i, 1 se preferito j, -1 per parità.
    factor è il valore scala (>1) se winner != -1, oppure 1.0 in caso di parità.
    """
    M = np.ones((k, k), dtype=float)
    for i in range(k):
        for j in range(i + 1, k):
            winner, f = choices[(i, j)]
            if winner == -1:
                val = 1.0
            elif winner == 0:
                val = float(f)
            else:
                val = 1.0 / float(f)
            M[i, j] = val
            M[j, i] = 1.0 / val
    return M

def normalize_definitivi(weights: np.ndarray) -> np.ndarray:
    """
    Riparametrizza i pesi locali assegnando 1 al massimo (coeff. definitivi).
    """
    w = np.array(weights, dtype=float)
    m = w.max() if w.size else 1.0
    return w / m if m > 0 else w

def now_str():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

# ======================================
# App Streamlit
# ======================================

def main():
    st.set_page_config(page_title="AHP Confronto a Coppie - Disciplinare", layout="wide")
    st.title("AHP - Confronto a Coppie (Disciplinare)")

    # -----------------------------
    # Sidebar: Impostazioni di gara
    # -----------------------------
    st.sidebar.header("Parametri generali")
    num_lots = st.sidebar.number_input("Numero di lotti", min_value=1, value=1, step=1)
    num_criteria = st.sidebar.number_input("Numero di criteri", min_value=1, value=3, step=1)
    num_competitors = st.sidebar.number_input("Numero di concorrenti", min_value=1, value=3, step=1)
    num_commissari = st.sidebar.number_input("Numero di commissari", min_value=1, value=3, step=1)

    st.sidebar.markdown("---")
    scala_version = st.sidebar.selectbox(
        "Versione scala disciplinare",
        list(SCALE_DEF.keys()),
        index=0
    )
    schema_punteggio = st.sidebar.selectbox(
        "Schema di punteggio",
        ["Interdipendente (riparametrizzazioni previste)", "Assoluto (senza riparametrizzazione finale)"],
        index=0
    )
    applica_rip_aggregati = st.sidebar.checkbox(
        "Interdipendente: applica riparametrizzazione finale su aggregati (max=1)",
        value=True,
        help="Se ‘Interdipendente’, alcuni disciplinari prevedono un'ulteriore riparametrizzazione a 1 anche dopo l'aggregazione tra commissari."
    )

    st.sidebar.markdown("---")
    lot_names = [st.sidebar.text_input(f"Nome Lotto {i+1}", value=f"Lotto{i+1}") for i in range(num_lots)]
    criterion_names = [st.sidebar.text_input(f"Criterio {j+1}", value=f"Criterio{j+1}") for j in range(num_criteria)]
    competitor_names = [st.sidebar.text_input(f"Concorrente {k+1}", value=f"Conc{k+1}") for k in range(num_competitors)]
    commissari_names = [st.sidebar.text_input(f"Commissario {c+1}", value=f"Comm{c+1}") for c in range(num_commissari)]

    st.sidebar.markdown("---")
    st.sidebar.subheader("Assegna PTmax ai criteri")
    ptmax_values = []
    for j, crit in enumerate(criterion_names):
        v = st.sidebar.number_input(f"PTmax per '{crit}'", min_value=0.0, value=1.0, step=0.5, key=f"ptmax_{j}")
        ptmax_values.append(v)

    # Mostra la scala selezionata
    st.sidebar.markdown("**Valori scala ammessi:**")
    ammessi = SCALE_DEF[scala_version]["valori"]
    st.sidebar.write(", ".join(str(v) for v in ammessi))

    st.markdown("___")
    st.subheader("Informazioni di contesto")
    st.write(f"**Scala:** {scala_version}  |  **Schema:** {schema_punteggio}"
             + (", **Rip. finale su aggregati: Sì**" if (schema_punteggio.startswith("Interdipendente") and applica_rip_aggregati) else ", **Rip. finale su aggregati: No**"))
    df_crit_weights = pd.DataFrame({"Criterio": criterion_names, "PTmax": ptmax_values}).set_index("Criterio")
    st.dataframe(df_crit_weights.style.format({"PTmax": "{:.4f}"}))
    st.markdown("___")

    # ======================================
    # Dati di lavoro strutturati per export
    # ======================================
    report_data = {
        "meta": {
            "timestamp": now_str(),
            "scala_version": scala_version,
            "schema_punteggio": schema_punteggio,
            "riparametrizza_aggregati": bool(applica_rip_aggregati),
            "lots": lot_names,
            "criteria": criterion_names,
            "competitors": competitor_names,
            "commissari": commissari_names,
            "ptmax": ptmax_values
        },
        "lotti": {}
    }

    # ======================================
    # Corpo: un pannello per lotto
    # ======================================
    for idx_lot, lot in enumerate(lot_names):
        st.header(f"Valutazione Lotto: **{lot}**")

        # Per ogni criterio, gestiamo: esclusioni concorrenti, raccolta valutazioni, calcolo per commissario, aggregazione
        criterio_results = {}  # per export e riepilogo

        for idx_crit, crit in enumerate(criterion_names):
            st.markdown(f"### Criterio {idx_crit+1}: **{crit}**")
            st.caption("Se un concorrente **non valorizza** il criterio: spunta la casella. Sarà escluso dalla matrice e otterrà **0** su questo criterio.")

            # Flag "non valorizzato" per concorrente
            non_valorizzato = {}
            cols = st.columns(min(4, max(1, len(competitor_names))))
            for i, c_name in enumerate(competitor_names):
                with cols[i % len(cols)]:
                    non_valorizzato[c_name] = st.checkbox(f"{c_name} non valorizza '{crit}'", key=f"skip_{idx_lot}_{idx_crit}_{c_name}")

            # Attivi su questo criterio (da usare nelle matrici e nei giudizi)
            active_competitors = [c for c in competitor_names if not non_valorizzato[c]]
            k_active = len(active_competitors)

            # Dati per commissari su questo criterio
            commissario_data = []  # list per ogni commissario: dict con pesi, definitivi, CR, matrici o giudizi, modalità

            # Caso speciale: meno di 3 concorrenti attivi -> giudizi discreti per ciascun commissario
            if k_active < 3:
                st.info("Concorrenti attivi < 3 → applico **giudizi discreti** per ciascun commissario (come da disciplinare).")

                # Per ogni commissario raccogli i giudizi su ciascun concorrente attivo
                giudizi_per_commissario = []
                for idx_comm, comm_name in enumerate(commissari_names):
                    st.markdown(f"**{comm_name} — Giudizi discreti per {crit}**")
                    vals = []
                    for c_name in active_competitors:
                        label = st.selectbox(
                            f"Giudizio {c_name}",
                            [l for (l, _) in LIVELLI_GIUDIZIO],
                            key=f"gdisc_{idx_lot}_{idx_crit}_{idx_comm}_{c_name}"
                        )
                        val = dict(LIVELLI_GIUDIZIO)[label]
                        vals.append(val)
                    provv = np.array(vals, dtype=float)  # coeff. provvisori
                    # definitivi = riparametrizzazione a 1 per commissario
                    definitivi = normalize_definitivi(provv)
                    giudizi_per_commissario.append({
                        "commissario": comm_name,
                        "mode": "discreti",
                        "active_competitors": active_competitors,
                        "provvisori": provv,
                        "definitivi": definitivi,
                        "CR": None,  # non applicabile
                        "matrix": None
                    })

                # Aggregazione (media dei definitivi tra commissari)
                arr_def = np.vstack([g["definitivi"] for g in giudizi_per_commissario]) if giudizi_per_commissario else np.zeros((0, k_active))
                def_aggregati = arr_def.mean(axis=0) if arr_def.size else np.zeros((k_active,))
                if schema_punteggio.startswith("Interdipendente") and applica_rip_aggregati and def_aggregati.size:
                    def_aggregati = normalize_definitivi(def_aggregati)

                # Punteggi per criterio (inclusi gli esclusi = 0)
                punti_criterio = {c: 0.0 for c in competitor_names}
                for i, c in enumerate(active_competitors):
                    punti_criterio[c] = def_aggregati[i] * ptmax_values[idx_crit]

                # Salva risultati
                criterio_results[crit] = {
                    "mode": "discreti",
                    "active_competitors": active_competitors,
                    "non_valorizzato": non_valorizzato,
                    "commissari": giudizi_per_commissario,
                    "def_aggregati": def_aggregati,
                    "punti_criterio": punti_criterio,
                }

                # Mostra tabella
                df_def = pd.Series(def_aggregati, index=active_competitors, name="Definitivi aggregati")
                st.write("**Definitivi aggregati (giudizi discreti)**")
                st.dataframe(df_def.to_frame().style.format("{:.6f}"))
                st.write(f"**Punti {crit} (× PTmax={ptmax_values[idx_crit]:.4f})**")
                st.dataframe(pd.Series(punti_criterio, name="Punti").to_frame().style.format("{:.6f}"))

            else:
                # Caso classico AHP con matrici di confronto a coppie per ciascun commissario
                st.info("Concorrenti attivi ≥ 3 → **Confronto a coppie AHP** per ciascun commissario.")
                valori_ammessi = SCALE_DEF[scala_version]["valori"]
                etichette = SCALE_DEF[scala_version]["etichette"]

                for idx_comm, comm_name in enumerate(commissari_names):
                    st.markdown(f"**{comm_name} — Matrice di confronto a coppie per {crit}**")

                    # Costruisci UI di raccolta per tutte le coppie i<j
                    scelte = {}
                    for i in range(k_active):
                        for j in range(i + 1, k_active):
                            a = active_competitors[i]
                            b = active_competitors[j]

                            # Opzioni: Parità oppure A ≻ B con fattori >1, oppure B ≻ A con fattori >1
                            opts = []
                            # Parità
                            opts.append(("Parità (1.0)", (-1, 1.0)))
                            # A ≻ B
                            for f in valori_ammessi:
                                if f == 1.0:
                                    continue
                                opts.append((f"{a} ≻ {b} — {f}× ({etichette.get(f, 'Preferenza')})", (0, float(f))))
                            # B ≻ A
                            for f in valori_ammessi:
                                if f == 1.0:
                                    continue
                                opts.append((f"{b} ≻ {a} — {f}× ({etichette.get(f, 'Preferenza')})", (1, float(f))))

                            label, choice = st.selectbox(
                                f"Confronto: {a} vs {b}",
                                options=opts,
                                format_func=lambda t: t[0],
                                key=f"pw_{idx_lot}_{idx_crit}_{idx_comm}_{i}_{j}"
                            )
                            scelte[(i, j)] = choice

                    # Matrice e pesi
                    M = make_pairwise_matrix_from_choices(k_active, scelte)
                    gm, w = compute_ahp_weights(M)
                    lam, ci, cr = lambda_ci_cr(M, w)
                    definitivi = normalize_definitivi(w)

                    # Visualizzazioni
                    st.write(f"**CR = {cr:.4f}**  "
                             + ("✅ Coerente" if cr <= CR_THRESHOLD else "⚠️ **CR > 0,10** — attenzione alla coerenza"))
                    dfM = pd.DataFrame(M, index=active_competitors, columns=active_competitors)
                    st.dataframe(dfM.style.format("{:.6f}"))

                    dfw = pd.DataFrame({
                        "Provvisori (w)": w,
                        "Definitivi (÷ max)": definitivi
                    }, index=active_competitors)
                    st.dataframe(dfw.style.format("{:.6f}"))

                    commissario_data.append({
                        "commissario": comm_name,
                        "mode": "pairwise",
                        "active_competitors": active_competitors,
                        "matrix": dfM,
                        "provvisori": w,
                        "definitivi": definitivi,
                        "CR": cr,
                        "lambda_max": lam,
                        "CI": ci
                    })

                # Aggregazione tra commissari: media dei definitivi
                arr_def = np.vstack([c["definitivi"] for c in commissario_data]) if commissario_data else np.zeros((0, k_active))
                def_aggregati = arr_def.mean(axis=0) if arr_def.size else np.zeros((k_active,))
                if schema_punteggio.startswith("Interdipendente") and applica_rip_aggregati and def_aggregati.size:
                    def_aggregati = normalize_definitivi(def_aggregati)

                # Punteggi per criterio (esclusi -> 0)
                punti_criterio = {c: 0.0 for c in competitor_names}
                for i, c in enumerate(active_competitors):
                    punti_criterio[c] = def_aggregati[i] * ptmax_values[idx_crit]

                criterio_results[crit] = {
                    "mode": "pairwise",
                    "active_competitors": active_competitors,
                    "non_valorizzato": non_valorizzato,
                    "commissari": commissario_data,
                    "def_aggregati": def_aggregati,
                    "punti_criterio": punti_criterio
                }

                # Mostra aggregati e punti
                df_def = pd.Series(def_aggregati, index=active_competitors, name="Definitivi aggregati")
                st.write("**Definitivi aggregati (media su commissari)**")
                st.dataframe(df_def.to_frame().style.format("{:.6f}"))
                st.write(f"**Punti {crit} (× PTmax={ptmax_values[idx_crit]:.4f})**")
                st.dataframe(pd.Series(punti_criterio, name="Punti").to_frame().style.format("{:.6f}"))

            st.markdown("---")

        # Riepilogo punteggi del Lotto
        # Somma su criteri dei punti (definitivi aggregati × PTmax)
        punteggi_totali = {c: 0.0 for c in competitor_names}
        punti_per_criterio_df = pd.DataFrame(index=competitor_names)

        for crit in criterion_names:
            punti_c = criterio_results[crit]["punti_criterio"]
            punti_per_criterio_df[crit] = pd.Series(punti_c)
            for c in competitor_names:
                punteggi_totali[c] += punti_c.get(c, 0.0)

        serie_totale = pd.Series(punteggi_totali, name="Punteggio tecnico").sort_values(ascending=False)

        st.subheader(f"Riepilogo Lotto **{lot}**")
        st.write("**Punti per criterio (definitivi aggregati × PTmax)**")
        st.dataframe(punti_per_criterio_df.fillna(0.0).style.format("{:.6f}"))
        st.write("**Graduatoria tecnica (somma sui criteri)**")
        st.dataframe(serie_totale.to_frame().style.format("{:.6f}"))

        # Registra nel report
        report_data["lotti"][lot] = {
            "criterio_results": criterio_results,
            "punti_per_criterio": punti_per_criterio_df,
            "graduatoria": serie_totale
        }

    # ======================================
    # Export Excel
    # ======================================
    if report_data and st.button("🔽 Esporta Excel completo (disciplinare)"):
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            workbook = writer.book

            # ----- Formati
            fmt_h1 = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#FFFFFF", "bg_color": "#2F75B5", "align": "left", "valign": "vcenter"})
            fmt_header = workbook.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#4BACC6", "align": "center", "valign": "vcenter", "border": 1})
            fmt_label = workbook.add_format({"bold": True, "font_color": "#444444", "bg_color": "#E7E6E6", "align": "left", "valign": "vcenter", "border": 1})
            fmt_input = workbook.add_format({"bg_color": "#FFF2CC", "border": 1, "align": "center", "valign": "vcenter", "locked": False})
            fmt_locked = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "locked": True})
            fmt_bordo = workbook.add_format({"border": 1})
            fmt_num = workbook.add_format({"num_format": "0.000000", "border": 1})
            fmt_green = workbook.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
            fmt_red   = workbook.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})

            # ----- RI Lookup (nascosto)
            ws_ri = workbook.add_worksheet("RI_Lookup")
            ws_ri.hide()
            ws_ri.write(0, 0, "n")
            ws_ri.write(0, 1, "RI")
            r = 1
            for n_val, ri_val in RI_DICT.items():
                ws_ri.write(r, 0, n_val)
                ws_ri.write(r, 1, ri_val)
                r += 1

            # ----- VALIDAZIONI (valori scala) (nascosto)
            ws_val = workbook.add_worksheet("VALIDAZIONI")
            ws_val.hide()
            vals = SCALE_DEF[report_data["meta"]["scala_version"]]["valori"]
            # Solo i valori >1 per le scelte di preferenza; la parità (1) si gestisce separata in UI, ma per Excel lasciamo l'intera lista utile.
            ws_val.write(0, 0, "ValoriScala")
            for i, v in enumerate(vals, start=1):
                ws_val.write_number(i, 0, float(v))
            # Range che useremo nella data validation
            first = xlsxwriter.utility.xl_rowcol_to_cell(1, 0)
            last  = xlsxwriter.utility.xl_rowcol_to_cell(len(vals), 0)
            scala_range = f"=VALIDAZIONI!${first}:${last}"

            # ----- IMPOSTAZIONI
            ws_set = workbook.add_worksheet("Impostazioni")
            ws_set.set_column("A:A", 28); ws_set.set_column("B:B", 70)
            ws_set.write("A1", "Report generato", fmt_label); ws_set.write("B1", report_data["meta"]["timestamp"], fmt_locked)
            ws_set.write("A2", "Versione scala", fmt_label); ws_set.write("B2", report_data["meta"]["scala_version"], fmt_locked)
            ws_set.write("A3", "Schema punteggio", fmt_label); ws_set.write("B3", report_data["meta"]["schema_punteggio"], fmt_locked)
            ws_set.write("A4", "Rip. finale su aggregati", fmt_label); ws_set.write("B4", "Sì" if report_data["meta"]["riparametrizza_aggregati"] else "No", fmt_locked)

            ws_set.write("A6", "Criteri e PTmax", fmt_h1)
            ws_set.write("A7", "Criterio", fmt_header); ws_set.write("B7", "PTmax", fmt_header)
            for i, (c, p) in enumerate(zip(report_data["meta"]["criteria"], report_data["meta"]["ptmax"]), start=8):
                ws_set.write(i, 0, c, fmt_bordo); ws_set.write_number(i, 1, float(p), fmt_num)

            ws_set.write("D1", "Lotti", fmt_h1)
            ws_set.write("D2", "Elenco lotti", fmt_header)
            for i, l in enumerate(report_data["meta"]["lots"], start=3):
                ws_set.write(i, 3, l, fmt_bordo)

            ws_set.write("F1", "Concorrenti", fmt_h1)
            ws_set.write("F2", "Elenco concorrenti", fmt_header)
            for i, c in enumerate(report_data["meta"]["competitors"], start=3):
                ws_set.write(i, 5, c, fmt_bordo)

            ws_set.write("H1", "Commissari", fmt_h1)
            ws_set.write("H2", "Elenco commissari", fmt_header)
            for i, c in enumerate(report_data["meta"]["commissari"], start=3):
                ws_set.write(i, 7, c, fmt_bordo)

            # ----- Fogli per lotto
            for lot, lot_data in report_data["lotti"].items():
                ws = workbook.add_worksheet(lot[:31])  # Excel sheet name limit
                ws.set_column("A:A", 22); ws.set_column("B:B", 16); ws.set_column("C:Z", 13)

                ws.merge_range("A1:D1", f"Titolo Iniziativa / Lotto: {lot}", fmt_h1)
                ws.write("A2", "Scala:", fmt_label); ws.write("B2", report_data["meta"]["scala_version"], fmt_locked)
                ws.write("A3", "Schema:", fmt_label); ws.write("B3", report_data["meta"]["schema_punteggio"], fmt_locked)
                ws.write("A4", "Rip. finale:", fmt_label); ws.write("B4", "Sì" if report_data["meta"]["riparametrizza_aggregati"] else "No", fmt_locked)

                r_base = 6
                ws.write(r_base, 0, "Criterio", fmt_header)
                ws.write(r_base, 1, "PTmax", fmt_header)
                ws.write(r_base, 2, "Modalità", fmt_header)
                ws.write(r_base, 3, "Definitivi aggregati (max=1 se applicato)", fmt_header)
                ws.write(r_base, 4, "Punti (× PTmax)", fmt_header)

                r = r_base + 1

                # Blocco per criterio
                for crit in report_data["meta"]["criteria"]:
                    cres = lot_data["criterio_results"][crit]
                    ptmax = dict(zip(report_data["meta"]["criteria"], report_data["meta"]["ptmax"]))[crit]

                    # Riga riepilogo criterio
                    ws.write(r, 0, crit, fmt_bordo)
                    ws.write_number(r, 1, float(ptmax), fmt_num)
                    ws.write(r, 2, "Discreti" if cres["mode"] == "discreti" else "Pairwise", fmt_bordo)

                    # Scrivi definitivi aggregati
                    active = cres["active_competitors"]
                    def_agg = cres["def_aggregati"]
                    punti_map = cres["punti_criterio"]

                    col_start = 3
                    for i, c in enumerate(active):
                        ws.write(r, col_start + i, float(def_agg[i]), fmt_num)
                    # Punti
                    # Allinea all'ordine globale dei concorrenti
                    col_p = col_start + max(1, len(active)) + 1
                    ws.write(r, 4, "", fmt_bordo)
                    r += 1

                    # Tabelle di dettaglio per ciascun commissario
                    for cdata in cres["commissari"]:
                        ws.write(r, 0, f"{crit} — {cdata['commissario']}", fmt_label)
                        r += 1

                        if cdata["mode"] == "discreti":
                            # Tabella giudizi e definitivi
                            ws.write(r, 0, "Concorrente", fmt_header)
                            ws.write(r, 1, "Giudizio (provvisorio)", fmt_header)
                            ws.write(r, 2, "Definitivo (÷ max)", fmt_header)
                            for i, c in enumerate(cdata["active_competitors"]):
                                ws.write(r + 1 + i, 0, c, fmt_bordo)
                                ws.write_number(r + 1 + i, 1, float(cdata["provvisori"][i]), fmt_num)
                                ws.write_number(r + 1 + i, 2, float(cdata["definitivi"][i]), fmt_num)
                            r = r + 1 + len(cdata["active_competitors"]) + 1

                        else:
                            # Pairwise: scrivi matrice, w, definitivi, Aw, lambda_i, λ_max, CI, CR
                            act = cdata["active_competitors"]
                            k = len(act)
                            dfM = cdata["matrix"].values
                            # Intestazioni
                            ws.write(r, 0, "Concorrente", fmt_header)
                            for j, name in enumerate(act):
                                ws.write(r, 1 + j, name, fmt_header)
                            for i, name in enumerate(act):
                                ws.write(r + 1 + i, 0, name, fmt_header)
                                for j in range(k):
                                    # celle input: superiori alla diagonale
                                    fmt = fmt_input if j > i else fmt_locked
                                    ws.write_number(r + 1 + i, 1 + j, float(dfM[i, j]), fmt)

                            # Provvisori/Definitivi
                            gm_col = 1 + k + 0
                            w_col  = 1 + k + 1
                            aw_col = 1 + k + 2
                            li_col = 1 + k + 3

                            ws.write(r, gm_col, "GeomMean", fmt_header)
                            ws.write(r, w_col, "w (provvisorio)", fmt_header)
                            ws.write(r, aw_col, "Aw", fmt_header)
                            ws.write(r, li_col, "λ_i", fmt_header)

                            # Range A e w per MMULT
                            A_tl = xlsxwriter.utility.xl_rowcol_to_cell(r + 1, 1)
                            A_br = xlsxwriter.utility.xl_rowcol_to_cell(r + k, 1 + k - 1)
                            A_range = f"{A_tl}:{A_br}"

                            w_top = xlsxwriter.utility.xl_rowcol_to_cell(r + 1, w_col)
                            w_bot = xlsxwriter.utility.xl_rowcol_to_cell(r + k, w_col)
                            w_range = f"{w_top}:{w_bot}"

                            # Geomean e w = gm / SUM(gm)
                            gm_cells = []
                            for i in range(k):
                                row = r + 1 + i
                                row_A = f"{xlsxwriter.utility.xl_rowcol_to_cell(row, 1)}:{xlsxwriter.utility.xl_rowcol_to_cell(row, 1 + k - 1)}"
                                ws.write_formula(row, gm_col, f"=GEOMEAN({row_A})", fmt_locked)
                                gm_cells.append(xlsxwriter.utility.xl_rowcol_to_cell(row, gm_col))
                            gm_start = gm_cells[0]; gm_end = gm_cells[-1]
                            for i in range(k):
                                row = r + 1 + i
                                ws.write_formula(row, w_col, f"=IFERROR({gm_cells[i]}/SUM({gm_start}:{gm_end}),0)", fmt_locked)

                            # Aw = MMULT(A, w)
                            for i in range(k):
                                row = r + 1 + i
                                row_A = f"{xlsxwriter.utility.xl_rowcol_to_cell(row, 1)}:{xlsxwriter.utility.xl_rowcol_to_cell(row, 1 + k - 1)}"
                                ws.write_formula(row, aw_col, f"=MMULT({row_A},{w_range})", fmt_locked)
                                ws.write_formula(row, li_col, f"={xlsxwriter.utility.xl_rowcol_to_cell(row, aw_col)}/{xlsxwriter.utility.xl_rowcol_to_cell(row, w_col)}", fmt_locked)

                            # λ_max, CI, CR sotto la tabella
                            lm_r = r + 1 + k + 1
                            ci_r = lm_r + 1
                            cr_r = lm_r + 2
                            ws.write(lm_r, 0, "λ_max", fmt_label)
                            ws.write_formula(lm_r, 1, f"=AVERAGE({xlsxwriter.utility.xl_rowcol_to_cell(r+1, li_col)}:{xlsxwriter.utility.xl_rowcol_to_cell(r+k, li_col)})", fmt_locked)
                            ws.write(ci_r, 0, "CI", fmt_label)
                            ws.write_formula(ci_r, 1, f"=({xlsxwriter.utility.xl_rowcol_to_cell(lm_r,1)}-{k})/({k}-1)", fmt_locked)
                            ws.write(cr_r, 0, "CR", fmt_label)
                            ws.write_formula(cr_r, 1, f"=IFERROR({xlsxwriter.utility.xl_rowcol_to_cell(ci_r,1)}/VLOOKUP({k},RI_Lookup!$A:$B,2,FALSE),0)", fmt_locked)

                            # Formattazione condizionale CR
                            cell_cr = xlsxwriter.utility.xl_rowcol_to_cell(cr_r, 1)
                            ws.conditional_format(cell_cr, {"type": "cell", "criteria": "<=", "value": CR_THRESHOLD, "format": fmt_green})
                            ws.conditional_format(cell_cr, {"type": "cell", "criteria": ">", "value": CR_THRESHOLD, "format": fmt_red})

                            # Data validation sulla parte input (sopra diagonale)
                            for i in range(k):
                                for j in range(k):
                                    if j > i:
                                        ws.data_validation(r + 1 + i, 1 + j, r + 1 + i, 1 + j, {
                                            "validate": "list",
                                            "source": scala_range
                                        })

                            # Definitivi (÷ max) in colonna successiva
                            def_col = li_col + 1
                            ws.write(r, def_col, "Definitivi (÷ max)", fmt_header)
                            # max w:
                            w_max_cell = f"=MAX({w_top}:{w_bot})"
                            # Scrivi definitivi
                            for i in range(k):
                                ws.write_formula(r + 1 + i, def_col, f"=IFERROR({xlsxwriter.utility.xl_rowcol_to_cell(r+1+i, w_col)}/({w_max_cell}),0)", fmt_locked)

                            r = cr_r + 2  # spazio dopo i KPI

                    # Riga: punti per criterio (tutti i concorrenti, esclusi compresi con 0)
                    ws.write(r, 0, f"Punti {crit} (× PTmax)", fmt_label)
                    # Stampa mappa completa concorrenti
                    colc = 1
                    for c in report_data["meta"]["competitors"]:
                        ws.write(r, colc, c, fmt_header)
                        ws.write_number(r + 1, colc, float(punti_map.get(c, 0.0)), fmt_num)
                        colc += 1
                    r = r + 1 + 2  # spazio

                # ---- Riepilogo e graduatoria Lotto
                ws.write(r, 0, "Riepilogo Punti per criterio", fmt_h1); r += 1
                # Intestazione
                ws.write(r, 0, "Concorrente", fmt_header)
                for j, crit in enumerate(report_data["meta"]["criteria"]):
                    ws.write(r, 1 + j, crit, fmt_header)
                ws.write(r, 1 + len(report_data["meta"]["criteria"]), "Totale", fmt_header)
                r += 1
                # Righe concorrenti
                for i, c in enumerate(report_data["meta"]["competitors"]):
                    ws.write(r + i, 0, c, fmt_bordo)
                    tot = 0.0
                    for j, crit in enumerate(report_data["meta"]["criteria"]):
                        val = float(lot_data["criterio_results"][crit]["punti_criterio"].get(c, 0.0))
                        ws.write_number(r + i, 1 + j, val, fmt_num)
                        tot += val
                    ws.write_number(r + i, 1 + len(report_data["meta"]["criteria"]), tot, fmt_num)
                r = r + len(report_data["meta"]["competitors"]) + 2

                ws.write(r, 0, "Graduatoria Tecnica", fmt_h1); r += 1
                grad = lot_data["graduatoria"]
                ws.write(r, 0, "Concorrente", fmt_header); ws.write(r, 1, "Punteggio tecnico", fmt_header)
                for i, (c, v) in enumerate(grad.items(), start=1):
                    ws.write(r + i, 0, c, fmt_bordo)
                    ws.write_number(r + i, 1, float(v), fmt_num)

            writer.close()
            buf.seek(0)

        st.download_button(
            label="Scarica Excel",
            data=buf,
            file_name="AHP_Disciplinare_ConfrontoACoppie.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

if __name__ == "__main__":
    main()
