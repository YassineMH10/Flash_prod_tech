# ============================================================
# ✅ PIPELINE UNIQUE : 6 CODES FUSIONNÉS (VERSION STREAMLIT)
# ✅ Adaptation technique Colab -> Streamlit sans changer la logique métier
# ✅ Fix KeyError "Training - Temps total" + masques TL + warnings pandas
# ============================================================

# ============================================================
# 📦 IMPORTS
# ============================================================
import io
import re
import tempfile
from datetime import datetime, time, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo

# ============================================================
# 🔧 HELPERS (robustes)
# ============================================================
def to_td(val):
    if val is None:
        return timedelta(0)
    if isinstance(val, str):
        v = val.strip()
        if v in ("-", "", "0", "00:00:00"):
            return timedelta(0)
    try:
        return pd.to_timedelta(val)
    except Exception:
        return timedelta(0)


def fmt_hms(td):
    total = int(td.total_seconds())
    sign = "-" if total < 0 else ""
    total = abs(total)
    h = total // 3600
    m = (total % 3600) // 60
    s = total % 60
    return f"{sign}{h:02d}:{m:02d}:{s:02d}"


def safe_int(x):
    try:
        return int(str(x).strip())
    except Exception:
        return 0


def to_seconds(val):
    if val in ("-", None, ""):
        return None
    if isinstance(val, time):
        return val.hour * 3600 + val.minute * 60 + val.second
    if isinstance(val, timedelta):
        return int(val.total_seconds())
    if isinstance(val, (int, float)):
        return int(val)
    if isinstance(val, str) and ":" in val:
        parts = val.split(":")
        if len(parts) == 3:
            h, m, s = parts
            return int(h) * 3600 + int(m) * 60 + int(s)
    return None


def time_to_seconds(val):
    if pd.isna(val):
        return None
    if isinstance(val, timedelta):
        return val.total_seconds()
    if isinstance(val, time):
        return val.hour * 3600 + val.minute * 60 + val.second
    if isinstance(val, str) and ":" in val:
        h, m, s = val.split(":")
        return int(h) * 3600 + int(m) * 60 + int(s)
    return None


def sec_to_hms(sec):
    if sec is None or (isinstance(sec, float) and np.isnan(sec)):
        return "-"
    return str(timedelta(seconds=int(sec)))


def to_sec_series(s):
    s2 = s.replace("-", np.nan) if s.dtype == object else s
    return pd.to_timedelta(s2, errors="coerce").dt.total_seconds()


def copier_html_block(obj, corps):
    return f"""
    <textarea id='obj' rows='2' cols='120'>{obj}</textarea><br>
    <button onclick="navigator.clipboard.writeText(document.getElementById('obj').value)"
    style='margin:8px;padding:6px 14px;background:#28A745;color:white;border:none;border-radius:5px;'>
    Copier l'objet
    </button>
    <hr>
    <div id='corpsHTML' style='display:none;'>{corps}</div>
    <button onclick="navigator.clipboard.write([
      new ClipboardItem({{'text/html':new Blob([document.getElementById('corpsHTML').innerHTML],{{type:'text/html'}})}})
    ])"
    style='margin:8px;padding:6px 14px;background:#0078D7;color:white;border:none;border-radius:5px;'>
    Copier le corps HTML
    </button>
    """


# ============================================================
# 🚀 PIPELINE
# ============================================================
def run_pipeline(raw_file_bytes, raw_file_name, compo_file_bytes, compo_file_name, projet, signature_email, date_input, workdir):
    projet = projet.strip()
    projet_upper = projet.strip().upper()
    signature_email = (signature_email or projet).strip()

    date_obj = datetime.strptime(date_input, "%d/%m/%Y")
    date_txt = date_obj.strftime("%d/%m/%Y")
    date_flash = date_obj.strftime("%d_%m_%Y")

    raw_path = Path(workdir) / raw_file_name
    compo_path = Path(workdir) / compo_file_name
    raw_path.write_bytes(raw_file_bytes)
    compo_path.write_bytes(compo_file_bytes)

    # ============================================================
    # ✅ CODE 1 : Nettoyage brut -> rapport_nettoye.xlsx
    # ============================================================
    df = pd.read_excel(raw_path, engine='xlrd')

    df = df.dropna(how='all')
    df = df.dropna(axis=1, how='all')

    if 'Unnamed: 0' in df.columns:
        df['Unnamed: 0'] = df['Unnamed: 0'].ffill()

    df = df.rename(columns={
        'Unnamed: 0': 'Nom Agent',
        'Unnamed: 1': 'Etat',
        'Unnamed: 4': 'Occurances',
        'Unnamed: 6': 'Temps total'
    })

    for col in ['Unnamed: 3', 'Unnamed: 5']:
        if col in df.columns:
            df = df.drop(columns=[col])

    cols_to_drop = []
    for col in df.columns:
        if isinstance(col, str) and col.startswith('Unnamed:'):
            try:
                idx = int(col.split(':')[1])
                if idx >= 7:
                    cols_to_drop.append(col)
            except Exception:
                pass
    if cols_to_drop:
        df = df.drop(columns=cols_to_drop)

    if 'Etat' in df.columns:
        df = df[df['Etat'].notna()]

    if 'Nom Agent' in df.columns:
        df.insert(0, 'Log Téléphonie1', df['Nom Agent'].astype(str).str.extract(r'Agent\s+(\d{4})')[0])
    else:
        df.insert(0, 'Log Téléphonie1', None)

    def rename_second_pause(group):
        pauses = group[group['Etat'] == 'Pause'].index
        if len(pauses) > 1:
            group.loc[pauses[1:], 'Etat'] = 'Pause générique'
        return group

    if 'Etat' in df.columns and 'Log Téléphonie1' in df.columns:
        df = df.groupby('Log Téléphonie1', group_keys=False).apply(rename_second_pause)

    def to_hms(val):
        if isinstance(val, str):
            match = re.match(r"(\d+)h(\d+)'(\d+)", val)
            if match:
                h, m, s = match.groups()
                return f"{int(h):02}:{int(m):02}:{int(s):02}"
        return val

    if 'Temps total' in df.columns:
        df['Temps total'] = df['Temps total'].apply(to_hms)

    if 'Etat' in df.columns:
        df['Etat'] = df['Etat'].replace({
            'Attente': 'Attente global',
            'Pause': 'Pause global',
            'Preview': 'Histo Mailing'
        })
        df = df[df['Etat'].astype(str).str.lower() != 'en attente']

    output_1 = Path(workdir) / "rapport_nettoye.xlsx"
    df.to_excel(output_1, index=False)

    # ============================================================
    # ✅ CODE 2 : Pivot + KPI Agent -> rapport_final_formaté.xlsx
    # ============================================================
    df2 = pd.read_excel(output_1)

    if 'Log Téléphonie1' in df2.columns:
        df2.drop(columns=['Log Téléphonie1'], inplace=True)

    df2.insert(
        0,
        'Log Téléphonie1',
        df2['Nom Agent'].apply(lambda x: re.search(r'Agent\s+(\d{4})', str(x)).group(1)
                               if re.search(r'Agent\s+(\d{4})', str(x)) else None)
    )

    unique_etats = df2['Etat'].dropna().unique()
    agent_base = df2[['Log Téléphonie1']].drop_duplicates().reset_index(drop=True)

    for etat in unique_etats:
        agent_base[f"{etat} - Occurence"] = "-"
        agent_base[f"{etat} - Temps total"] = "-"

    if "Training - Occurence" not in agent_base.columns:
        agent_base["Training - Occurence"] = "-"
    if "Training - Temps total" not in agent_base.columns:
        agent_base["Training - Temps total"] = "-"

    for i, row in agent_base.iterrows():
        log = row['Log Téléphonie1']
        sub_df = df2[df2['Log Téléphonie1'] == log]
        if sub_df.empty:
            continue
        for etat in unique_etats:
            bloc = sub_df[sub_df['Etat'] == etat]
            if bloc.empty:
                continue
            occ_col = 'Occurances' if 'Occurances' in bloc.columns else ('Occurrences' if 'Occurrences' in bloc.columns else None)
            occ_sum = safe_int(bloc[occ_col].fillna(0).sum()) if occ_col else 0
            tm_sum = bloc['Temps total'].apply(to_td).sum()
            agent_base.at[i, f"{etat} - Occurence"] = occ_sum if occ_sum != 0 else "-"
            agent_base.at[i, f"{etat} - Temps total"] = fmt_hms(tm_sum) if tm_sum != timedelta(0) else "-"

    etat_presence = ['Attente global', 'Traitement', 'Post-travail', 'Pause global']

    def total_presence_row(r):
        total = timedelta(0)
        for etat in etat_presence:
            col = f"{etat} - Temps total"
            if col in agent_base.columns:
                total += to_td(r.get(col, "-"))
        return fmt_hms(total)

    agent_base["Temps Total présence"] = agent_base.apply(total_presence_row, axis=1)

    def total_travail_row(r):
        return fmt_hms(to_td(r.get('Traitement - Temps total', "-")) + to_td(r.get('Post-travail - Temps total', "-")))

    agent_base.insert(
        agent_base.columns.get_loc("Temps Total présence") + 1,
        "Temps total Travail",
        agent_base.apply(total_travail_row, axis=1)
    )

    def taux_occupation_row(r):
        travail = to_td(r.get('Temps total Travail', "00:00:00")).total_seconds()
        presence = to_td(r.get('Temps Total présence', "00:00:00")).total_seconds()
        training = to_td(r.get('Training - Temps total', "00:00:00")).total_seconds()
        denom = presence - training
        if denom <= 0:
            return "0.00%"
        return f"{(travail / denom) * 100:.2f}%"

    agent_base.insert(
        agent_base.columns.get_loc("Temps total Travail") + 1,
        "Taux d'occupation",
        agent_base.apply(taux_occupation_row, axis=1)
    )

    def productivite_row(r):
        occ = safe_int(r.get('Traitement - Occurence', 0))
        presence_h = to_td(r.get('Temps Total présence', "00:00:00")).total_seconds() / 3600
        training_h = to_td(r.get('Training - Temps total', "00:00:00")).total_seconds() / 3600
        denom = presence_h - training_h
        if denom <= 0:
            return 0
        return round(occ / denom, 2)

    agent_base['Productivité'] = agent_base.apply(productivite_row, axis=1)

    def calc_dmc(r):
        occ = safe_int(r.get('Traitement - Occurence', 0))
        if occ <= 0:
            return "00:00:00"
        total = to_td(r.get('Traitement - Temps total', "00:00:00")) / occ
        return fmt_hms(total)

    agent_base['DMC'] = agent_base.apply(calc_dmc, axis=1)

    def calc_dmt(r):
        occ = safe_int(r.get('Traitement - Occurence', 0))
        if occ <= 0:
            return "00:00:00"
        total = (to_td(r.get('Traitement - Temps total', "00:00:00")) +
                 to_td(r.get('Post-travail - Temps total', "00:00:00"))) / occ
        return fmt_hms(total)

    agent_base['DMT'] = agent_base.apply(calc_dmt, axis=1)

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "Résultat Final"

    for r_idx, row in enumerate(dataframe_to_rows(agent_base, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=value)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if r_idx == 1:
                cell.font = Font(bold=True)

    for col in ws2.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws2.column_dimensions[col_letter].width = max_length + 2

    output_2 = Path(workdir) / "rapport_final_formaté.xlsx"
    wb2.save(output_2)

    # ============================================================
    # ✅ CODE 3 : Merge COMPO + Rapport -> fichier_final_formaté.xlsx
    # ============================================================
    df_compo = pd.read_excel(compo_path)
    df_rapport = pd.read_excel(output_2)

    df_merged = pd.merge(df_compo, df_rapport, on="Log Téléphonie1", how="left")
    df_merged = df_merged[df_merged["Nom Agent"].notna() & (df_merged["Nom Agent"] != "")]

    if "Matricule" in df_merged.columns:
        df_merged = df_merged.drop(columns=["Matricule"])

    colonnes_apres_ops = [
        "Temps Total présence", "Temps total Travail", "Taux d'occupation",
        "Productivité", "DMC", "DMT"
    ]

    ops_index = df_merged.columns.get_loc("OPS") + 1 if "OPS" in df_merged.columns else 0
    colonnes_sans = [col for col in df_merged.columns if col not in colonnes_apres_ops]

    nouvel_ordre = (
        colonnes_sans[:ops_index] +
        [c for c in colonnes_apres_ops if c in df_merged.columns] +
        colonnes_sans[ops_index:]
    )

    df_final3 = df_merged[nouvel_ordre]

    output_3 = Path(workdir) / "fichier_final_formaté.xlsx"
    df_final3.to_excel(output_3, index=False)

    wb3 = load_workbook(output_3)
    ws3 = wb3.active

    bold_font = Font(bold=True)
    center_align = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for row in ws3.iter_rows():
        for cell in row:
            cell.alignment = center_align
            cell.border = thin_border
            if cell.row == 1:
                cell.font = bold_font

    table_range = f"A1:{get_column_letter(ws3.max_column)}{ws3.max_row}"
    table = Table(displayName="TableFinale", ref=table_range)
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    table.tableStyleInfo = style
    ws3.add_table(table)

    for col in ws3.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws3.column_dimensions[col_letter].width = max_length + 2

    wb3.save(output_3)

    # ============================================================
    # ✅ CODE 4 : Flash Prod Agent final + Taux Post + Moy Post + règle <10min
    # ============================================================
    df4 = pd.read_excel(output_3)

    columns_to_keep = [
        "Matricule RH", "Log Téléphonie1", "Nom Agent", "File", "Tls", "OPS",
        "Temps Total présence", "Temps total Travail", "Taux d'occupation",
        "Productivité", "DMC", "DMT", "Attente global - Temps total",
        "Appel entrant - Occurence", "Appel entrant - Temps total",
        "Post-travail - Temps total", "Break - Temps total",
        "BUG IT - Temps total", "Meeting - Temps total",
        "Pause générique - Temps total", "Training - Temps total",
        "Back Office - Temps total", "Détachement - Temps total",
        "Call Back - Temps total", "Mailing - Temps total", "OJT - Temps total"
    ]
    df4 = df4[[c for c in columns_to_keep if c in df4.columns]]

    df4 = df4.fillna("-")
    df4 = df4.rename(columns={"Appel entrant - Occurence": "Appels entrants"})

    temp_file = Path(workdir) / "TEMP_FLASH_PROD.xlsx"
    df4.to_excel(temp_file, index=False)

    wb4 = load_workbook(temp_file)
    ws4 = wb4.active
    ws4.title = "Flash Prod Agent"
    headers4 = {cell.value: cell.column for cell in ws4[1]}

    text_cols = ["Matricule RH", "Log Téléphonie1", "Nom Agent", "File", "Tls", "OPS"]
    time_cols = [
        "Temps Total présence", "Temps total Travail", "DMC", "DMT",
        "Attente global - Temps total", "Appel entrant - Temps total",
        "Post-travail - Temps total", "Break - Temps total",
        "BUG IT - Temps total", "Meeting - Temps total",
        "Pause générique - Temps total", "Training - Temps total",
        "Back Office - Temps total", "Détachement - Temps total",
        "Call Back - Temps total", "Mailing - Temps total", "OJT - Temps total"
    ]

    for name in text_cols:
        if name in headers4:
            for r in range(2, ws4.max_row + 1):
                ws4.cell(r, headers4[name]).number_format = "@"

    for name in time_cols:
        if name in headers4:
            for r in range(2, ws4.max_row + 1):
                ws4.cell(r, headers4[name]).number_format = "hh:mm:ss"

    if "Post-travail - Temps total" in headers4 and "Temps total Travail" in headers4:
        col_post = headers4["Post-travail - Temps total"]
        ws4.insert_cols(col_post + 1)
        ws4.cell(1, col_post + 1).value = "Taux Post-travail"

    headers4 = {cell.value: cell.column for cell in ws4[1]}

    for r in range(2, ws4.max_row + 1):
        post = to_seconds(ws4.cell(r, headers4.get("Post-travail - Temps total")).value) if "Post-travail - Temps total" in headers4 else None
        work = to_seconds(ws4.cell(r, headers4.get("Temps total Travail")).value) if "Temps total Travail" in headers4 else None
        cell = ws4.cell(r, headers4["Taux Post-travail"])
        if post is None or work in (None, 0):
            cell.value = "-"
        else:
            cell.value = round(post / work, 4)
            cell.number_format = "0.00%"

    if "Taux Post-travail" in headers4:
        col_taux_post = headers4["Taux Post-travail"]
        ws4.insert_cols(col_taux_post + 1)
        ws4.cell(1, col_taux_post + 1).value = "Moy Post-travail"

    headers4 = {cell.value: cell.column for cell in ws4[1]}

    for r in range(2, ws4.max_row + 1):
        post_sec = to_seconds(ws4.cell(r, headers4.get("Post-travail - Temps total")).value) if "Post-travail - Temps total" in headers4 else None

        appels_val = ws4.cell(r, headers4.get("Appels entrants")).value if "Appels entrants" in headers4 else None
        try:
            appels = float(appels_val) if appels_val not in ("-", None, "") else None
        except Exception:
            appels = None

        cell = ws4.cell(r, headers4["Moy Post-travail"])
        if post_sec is None or appels in (None, 0):
            cell.value = "-"
        else:
            avg_sec = int(round(post_sec / appels))
            cell.value = timedelta(seconds=avg_sec)
            cell.number_format = "hh:mm:ss"

    if "Temps Total présence" in headers4:
        col_presence = headers4["Temps Total présence"]
        for r in range(2, ws4.max_row + 1):
            sec = to_seconds(ws4.cell(r, col_presence).value)
            if sec is not None and sec < 600:
                for c in range(col_presence, ws4.max_column + 1):
                    ws4.cell(r, c).value = "-"

    header_fill = PatternFill("solid", "D9E1F2")
    alt_fill = PatternFill("solid", "F7F7F7")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c in ws4[1]:
        c.fill = header_fill
        c.font = Font(bold=True)

    for r in range(2, ws4.max_row + 1):
        if r % 2 == 0:
            for c in range(1, ws4.max_column + 1):
                ws4.cell(r, c).fill = alt_fill

    for row in ws4.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws4.freeze_panes = "A2"

    for col in ws4.columns:
        vals = [str(cell.value) for cell in col if cell.value not in (None, "")]
        max_len = max([len(v) for v in vals], default=10)
        ws4.column_dimensions[get_column_letter(col[0].column)].width = max_len + 2

    output_4 = Path(workdir) / "FLASH_PROD_AGENT_FINAL.xlsx"
    wb4.save(output_4)

    # ============================================================
    # ✅ CODE 5 : Synthèse TL (pondéré sur sommes) + Coaching + Counts + Excel final
    # ============================================================
    df5 = pd.read_excel(output_4, sheet_name="Flash Prod Agent")

    for c in ["Temps Total présence", "Temps total Travail", "Post-travail - Temps total", "DMC", "DMT",
              "Meeting - Temps total", "Training - Temps total", "OJT - Temps total"]:
        if c in df5.columns:
            df5[c] = to_sec_series(df5[c])

    if "Productivité" in df5.columns:
        df5["Productivité"] = pd.to_numeric(df5["Productivité"], errors="coerce")

    for c in ["Meeting - Temps total", "Training - Temps total", "OJT - Temps total"]:
        if c not in df5.columns:
            df5[c] = 0.0

    df5["Temps Coaching (Mtg+Tr+OJT)"] = (
        df5["Meeting - Temps total"].fillna(0) +
        df5["Training - Temps total"].fillna(0) +
        df5["OJT - Temps total"].fillna(0)
    )

    df5 = df5[df5["Temps Total présence"].fillna(0) > 0].copy()
    present_mask = df5["Temps Total présence"].fillna(0) >= 600

    g = df5.groupby("Tls", dropna=False)

    sum_presence = g["Temps Total présence"].sum()
    sum_work = g["Temps total Travail"].sum()
    sum_post = g["Post-travail - Temps total"].sum()

    sum_meeting = g["Meeting - Temps total"].sum()
    sum_training = g["Training - Temps total"].sum()
    sum_ojt = g["OJT - Temps total"].sum()
    sum_coaching = g["Temps Coaching (Mtg+Tr+OJT)"].sum()

    agents_presents = df5[present_mask].groupby("Tls")["Log Téléphonie1"].nunique()
    prod_mask = present_mask & df5["Productivité"].notna() & (df5["Productivité"] > 0)
    agents_lt13 = df5[prod_mask & (df5["Productivité"] < 13)].groupby("Tls")["Log Téléphonie1"].nunique()

    df_tl = pd.DataFrame({
        "Tls": sum_presence.index,
        "Agents présents": agents_presents.reindex(sum_presence.index).fillna(0).astype(int),
        "Productivité": g["Productivité"].mean(),
        "Agents < 13": agents_lt13.reindex(sum_presence.index).fillna(0).astype(int),
        "Taux Post-travail": (sum_post / sum_work).replace([np.inf, -np.inf], np.nan),
        "Taux d'occupation": (sum_work / (sum_presence - sum_training)).replace([np.inf, -np.inf], np.nan),
        "DMC": g["DMC"].mean(),
        "DMT": g["DMT"].mean(),
        "Heures Meeting": sum_meeting,
        "Heures Training": sum_training,
        "Heures OJT": sum_ojt,
        "Heures Coaching Total": sum_coaching,
        "% Coaching vs Connecté": (sum_coaching / sum_presence).replace([np.inf, -np.inf], np.nan),
    }).reset_index(drop=True)

    df_tl = df_tl[df_tl["Productivité"].fillna(0) > 0].copy()

    total_row = {
        "Tls": "TOTAL",
        "Agents présents": int(agents_presents.sum()),
        "Productivité": df_tl["Productivité"].mean(),
        "Agents < 13": int(agents_lt13.sum()),
        "Taux Post-travail": (sum_post.sum() / sum_work.sum()) if sum_work.sum() else np.nan,
        "Taux d'occupation": (sum_work.sum() / (sum_presence.sum() - sum_training.sum())) if (sum_presence.sum() - sum_training.sum()) else np.nan,
        "DMC": df_tl["DMC"].mean(),
        "DMT": df_tl["DMT"].mean(),
        "Heures Meeting": sum_meeting.sum(),
        "Heures Training": sum_training.sum(),
        "Heures OJT": sum_ojt.sum(),
        "Heures Coaching Total": sum_coaching.sum(),
        "% Coaching vs Connecté": (sum_coaching.sum() / sum_presence.sum()) if sum_presence.sum() else np.nan,
    }
    df_tl = pd.concat([df_tl, pd.DataFrame([total_row])], ignore_index=True)

    for c in ["DMC", "DMT", "Heures Meeting", "Heures Training", "Heures OJT", "Heures Coaching Total"]:
        df_tl[c] = pd.to_timedelta(df_tl[c], unit="s", errors="coerce")

    wb5 = load_workbook(output_4)
    if "Flash Prod TL" in wb5.sheetnames:
        del wb5["Flash Prod TL"]

    ws5 = wb5.create_sheet("Flash Prod TL")
    ws5.append(df_tl.columns.tolist())
    for _, row in df_tl.iterrows():
        ws5.append(row.tolist())

    green = PatternFill("solid", "C6EFCE")
    red = PatternFill("solid", "F4CCCC")
    header = PatternFill("solid", "D9E1F2")
    total_fill = PatternFill("solid", "FFF2CC")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers5 = {c.value: c.column for c in ws5[1]}

    formats = {
        "Agents présents": "0",
        "Productivité": "0.0",
        "Agents < 13": "0",
        "Taux Post-travail": "0.00%",
        "Taux d'occupation": "0.00%",
        "% Coaching vs Connecté": "0.00%",
        "DMC": "hh:mm:ss",
        "DMT": "hh:mm:ss",
        "Heures Meeting": "hh:mm:ss",
        "Heures Training": "hh:mm:ss",
        "Heures OJT": "hh:mm:ss",
        "Heures Coaching Total": "hh:mm:ss",
    }

    for k, fmt in formats.items():
        if k in headers5:
            col = headers5[k]
            for r in range(2, ws5.max_row + 1):
                ws5.cell(r, col).number_format = fmt

    for c in ws5[1]:
        c.fill = header
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")

    for r in range(2, ws5.max_row + 1):
        for c in range(1, ws5.max_column + 1):
            ws5.cell(r, c).border = border
            ws5.cell(r, c).alignment = Alignment(horizontal="center")

    last_row = ws5.max_row

    if "Productivité" in headers5:
        colL = get_column_letter(headers5["Productivité"])
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2>13"], fill=green))
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2<=13"], fill=red))

    if "Taux Post-travail" in headers5:
        colL = get_column_letter(headers5["Taux Post-travail"])
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2<=0.08"], fill=green))
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2>0.08"], fill=red))

    for col_name in ["DMC", "DMT"]:
        if col_name in headers5:
            col_letter = get_column_letter(headers5[col_name])
            ws5.conditional_formatting.add(f"{col_letter}2:{col_letter}{last_row-1}", FormulaRule(formula=[f"{col_letter}2<=TIME(0,3,0)"], fill=green))
            ws5.conditional_formatting.add(f"{col_letter}2:{col_letter}{last_row-1}", FormulaRule(formula=[f"{col_letter}2>TIME(0,3,0)"], fill=red))

    if "Taux d'occupation" in headers5:
        colL = get_column_letter(headers5["Taux d'occupation"])
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2>=0.7"], fill=green))
        ws5.conditional_formatting.add(f"{colL}2:{colL}{last_row-1}", FormulaRule(formula=[f"{colL}2<0.7"], fill=red))

    for c in range(1, ws5.max_column + 1):
        ws5.cell(ws5.max_row, c).fill = total_fill
        ws5.cell(ws5.max_row, c).font = Font(bold=True)

    for col in ws5.columns:
        ws5.column_dimensions[get_column_letter(col[0].column)].width = 18

    ws5.freeze_panes = "A2"

    excel_final = Path(workdir) / f"Flash_Prod_{projet_upper}_{date_flash}.xlsx"
    wb5.save(excel_final)

    # ============================================================
    # ✅ CODE 6 : Email (objet + HTML) + colonnes Agents + Coaching
    # ============================================================
    df_tl_email = pd.read_excel(excel_final, sheet_name="Flash Prod TL")
    df_total = df_tl_email[df_tl_email["Tls"] == "TOTAL"].iloc[0]
    df_tl_email = df_tl_email[df_tl_email["Tls"] != "TOTAL"].copy()

    kpi_prod = round(float(df_total["Productivité"]), 1)
    kpi_occ = round(float(df_total["Taux d'occupation"]) * 100, 1) if pd.notna(df_total["Taux d'occupation"]) else 0.0
    kpi_post = round(float(df_total["Taux Post-travail"]) * 100, 1) if pd.notna(df_total["Taux Post-travail"]) else 0.0
    kpi_coach = round(float(df_total["% Coaching vs Connecté"]) * 100, 1) if pd.notna(df_total["% Coaching vs Connecté"]) else 0.0

    kpi_dmc_sec = time_to_seconds(df_total["DMC"])
    kpi_dmt_sec = time_to_seconds(df_total["DMT"])
    kpi_dmc_txt = sec_to_hms(kpi_dmc_sec)
    kpi_dmt_txt = sec_to_hms(kpi_dmt_sec)

    email_subject = f"{projet_upper} ==> Flash Prod AE de la journée du {date_txt} - Taux d'occupation {kpi_occ} %"

    def color_prod(v):
        if v > 13:
            return "#E8F5E9", "#1E8449"
        if v >= 12:
            return "#FEF9E7", "#7D6608"
        return "#FDEDEC", "#922B21"

    def color_post(v):
        if v <= 0.06:
            return "#E8F5E9", "#1E8449"
        if v <= 0.08:
            return "#FEF9E7", "#7D6608"
        return "#FDEDEC", "#922B21"

    def color_time(sec):
        if sec is None:
            return "#FFFFFF", "#111111"
        if sec <= 180:
            return "#E8F5E9", "#1E8449"
        if sec <= 210:
            return "#FEF9E7", "#7D6608"
        return "#FDEDEC", "#922B21"

    def color_occ(v):
        if v >= 0.7:
            return "#E8F5E9", "#1E8449"
        if v >= 0.65:
            return "#FEF9E7", "#7D6608"
        return "#FDEDEC", "#922B21"

    band_html = f"""
    <table style="width:100%;margin-bottom:25px;border-radius:10px;
    background:#F9FAFB;text-align:center;font-size:13px;">
    <tr style="font-weight:bold;color:#203864;">
    <td>📈 Productivité<br><span style="font-size:18px;">{kpi_prod}</span></td>
    <td>⏱️ DMC<br><span style="font-size:18px;">{kpi_dmc_txt}</span></td>
    <td>⏱️ DMT<br><span style="font-size:18px;">{kpi_dmt_txt}</span></td>
    <td>🧩 Taux Post-travail<br><span style="font-size:18px;">{kpi_post}%</span></td>
    <td>🎓 Coaching vs Connecté<br><span style="font-size:18px;">{kpi_coach}%</span></td>
    <td style="background:#E8F5E9;border-radius:8px;color:#1E8449;">
    🎯 Taux d’occupation<br>
    <span style="font-size:20px;font-weight:bold;">{kpi_occ}%</span>
    </td>
    </tr>
    </table>
    """

    table_html = """
    <table style="border-collapse:collapse;width:100%;font-size:13px;text-align:center;">
    <thead>
    <tr style="background:#203864;color:white;">
    <th>TL</th>
    <th>Agents présents</th>
    <th>Productivité</th>
    <th>Agents &lt; 13</th>
    <th>Taux Post-travail</th>
    <th>% Coaching</th>
    <th>DMC</th>
    <th>DMT</th>
    <th>Taux d’occupation</th>
    </tr>
    </thead><tbody>
    """

    for i, r in df_tl_email.iterrows():
        bg = "#F9FAFB" if i % 2 == 0 else "#FFFFFF"

        p_bg, p_cl = color_prod(float(r["Productivité"])) if pd.notna(r["Productivité"]) else ("#FFFFFF", "#111")
        pt_bg, pt_cl = color_post(float(r["Taux Post-travail"])) if pd.notna(r["Taux Post-travail"]) else ("#FFFFFF", "#111")

        dmc_sec = time_to_seconds(r["DMC"])
        dmt_sec = time_to_seconds(r["DMT"])
        dmc_bg, dmc_cl = color_time(dmc_sec)
        dmt_bg, dmt_cl = color_time(dmt_sec)

        occ_bg, occ_cl = color_occ(float(r["Taux d'occupation"])) if pd.notna(r["Taux d'occupation"]) else ("#FFFFFF", "#111")

        coach_pct = round(float(r["% Coaching vs Connecté"]) * 100, 1) if pd.notna(r["% Coaching vs Connecté"]) else 0.0

        table_html += f"""
        <tr style="background:{bg};">
          <td>{r['Tls']}</td>
          <td><b>{int(r['Agents présents']) if pd.notna(r['Agents présents']) else 0}</b></td>
          <td style="background:{p_bg};color:{p_cl};font-weight:bold;">{round(float(r['Productivité']),1) if pd.notna(r['Productivité']) else '-'}</td>
          <td><b>{int(r['Agents < 13']) if pd.notna(r['Agents < 13']) else 0}</b></td>
          <td style="background:{pt_bg};color:{pt_cl};font-weight:bold;">{round(float(r['Taux Post-travail'])*100,1) if pd.notna(r['Taux Post-travail']) else '-'}%</td>
          <td style="font-weight:bold;">{coach_pct}%</td>
          <td style="background:{dmc_bg};color:{dmc_cl};font-weight:bold;">{sec_to_hms(dmc_sec)}</td>
          <td style="background:{dmt_bg};color:{dmt_cl};font-weight:bold;">{sec_to_hms(dmt_sec)}</td>
          <td style="background:{occ_bg};color:{occ_cl};font-weight:bold;">{round(float(r['Taux d\'occupation'])*100,1) if pd.notna(r['Taux d\'occupation']) else '-'}%</td>
        </tr>
        """

    table_html += "</tbody></table>"

    email_html = f"""
    <div style="background:#F3F6FB;padding:30px;font-family:Calibri,Arial;">
    <div style="max-width:950px;margin:auto;background:#FFFFFF;border-radius:14px;padding:26px;border:1px solid #E0E6ED;">

    <div style="border-left:5px solid #203864;padding-left:14px;margin-bottom:20px;">
    <div style="font-size:20px;font-weight:bold;color:#203864;">📊 Flash Production AE – {projet_upper}</div>
    <div style="font-size:13px;color:#6B7280;">Données du {date_txt}</div>
    </div>

    {band_html}

    <p>Bonjour,</p>
    <p>
    Vous trouverez ci-après les <b>réalisations KPI / Productivité par équipe AE</b>
    du <b>{date_txt}</b>, ainsi que le <b>détail par agent</b> en pièce jointe.
    </p>

    <p><b>➡️ Synthèse Productivité / équipe AE :</b></p>
    {table_html}

    <p style="margin-top:20px;">
    📎 <b>Pièce jointe :</b> Flash Prod AE – Détail Agents & Synthèse TL
    </p>

    <p style="margin-top:20px;">
    Cordialement,<br><br>
    <b style="color:#1F4E78;">{signature_email}</b>
    </p>

    </div></div>
    """

    return {
        "excel_final_path": excel_final,
        "excel_final_name": excel_final.name,
        "email_subject": email_subject,
        "email_html": email_html,
        "copier_html": copier_html_block(email_subject, email_html),
        "preview_tl": df_tl_email,
    }


# ============================================================
# 🎨 UI STREAMLIT
# ============================================================
st.set_page_config(page_title="Flash Prod Pipeline", page_icon="📊", layout="wide")

st.markdown("""
<style>
    .stApp {
        background: radial-gradient(circle at top left, #0f172a 0%, #111827 38%, #020617 100%);
        color: #e5e7eb;
    }
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    h1, h2, h3 {
        color: #f8fafc !important;
        letter-spacing: 0.2px;
    }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(15,23,42,0.98), rgba(17,24,39,0.96));
        border-right: 1px solid rgba(148,163,184,0.18);
    }
    .glass-card {
        background: rgba(255,255,255,0.07);
        border: 1px solid rgba(255,255,255,0.12);
        border-radius: 20px;
        padding: 1.2rem 1.3rem;
        box-shadow: 0 10px 35px rgba(0,0,0,0.28);
        backdrop-filter: blur(10px);
        margin-bottom: 1rem;
    }
    .hero-title {
        font-size: 2.35rem;
        font-weight: 800;
        margin-bottom: 0.2rem;
        background: linear-gradient(90deg, #38bdf8, #22c55e, #eab308);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .hero-sub {
        color: #cbd5e1;
        font-size: 1rem;
        margin-bottom: 0.25rem;
    }
    .dev-badge {
        display: inline-block;
        padding: 0.45rem 0.8rem;
        border-radius: 999px;
        background: rgba(56,189,248,0.14);
        color: #7dd3fc;
        border: 1px solid rgba(56,189,248,0.22);
        font-size: 0.9rem;
        font-weight: 600;
        margin-top: 0.45rem;
    }
    div[data-testid="stTextInput"] input,
    div[data-testid="stFileUploader"] section,
    div[data-testid="stDateInput"] input {
        background: rgba(255,255,255,0.05) !important;
        color: #f8fafc !important;
        border-radius: 12px !important;
    }
    div.stButton > button, .stDownloadButton > button {
        border-radius: 14px !important;
        font-weight: 700 !important;
        border: 1px solid rgba(255,255,255,0.08) !important;
        background: linear-gradient(90deg, #0ea5e9, #22c55e) !important;
        color: white !important;
        box-shadow: 0 8px 25px rgba(14,165,233,0.25);
    }
    .metric-row {
        display: grid;
        grid-template-columns: repeat(3, minmax(0,1fr));
        gap: 14px;
        margin: 1rem 0 1.25rem 0;
    }
    .metric-box {
        background: rgba(255,255,255,0.06);
        border: 1px solid rgba(255,255,255,0.10);
        border-radius: 18px;
        padding: 1rem;
    }
    .metric-label {
        color: #94a3b8;
        font-size: 0.88rem;
        margin-bottom: 0.25rem;
    }
    .metric-value {
        color: #f8fafc;
        font-size: 1.2rem;
        font-weight: 800;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="glass-card">
    <div class="hero-title">Flash Prod Pipeline</div>
    <div class="hero-sub">Version Streamlit premium du pipeline Colab, avec logique métier conservée.</div>
    <div class="dev-badge">Developed by Yassine Mahamid</div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### Paramètres")
    projet = st.text_input("Nom du projet (ex: CNSS)")
    signature_email = st.text_input("Signature email", value=projet if projet else "")
    date_input = st.text_input("Date Flash Prod (JJ/MM/AAAA)")
    raw_upload = st.file_uploader("📁 Upload du fichier BRUT (source du code 1)", type=["xls", "xlsx"])
    compo_upload = st.file_uploader("📁 Upload du fichier COMPO (source du code 3)", type=["xls", "xlsx"])
    run_btn = st.button("🚀 Démarrer le pipeline", use_container_width=True)
    st.markdown("---")
    st.caption("Developed by Yassine Mahamid")

st.markdown("""
<div class="metric-row">
    <div class="metric-box">
        <div class="metric-label">Pipeline</div>
        <div class="metric-value">6 étapes fusionnées</div>
    </div>
    <div class="metric-box">
        <div class="metric-label">Sortie</div>
        <div class="metric-value">Excel + Email HTML</div>
    </div>
    <div class="metric-box">
        <div class="metric-label">Mode</div>
        <div class="metric-value">GitHub / Streamlit Ready</div>
    </div>
</div>
""", unsafe_allow_html=True)

st.markdown("---")

if run_btn:
    if not raw_upload or not compo_upload or not projet.strip() or not date_input.strip():
        st.error("Merci de renseigner le projet, la date, et d’uploader les 2 fichiers.")
    else:
        try:
            with st.spinner("Traitement en cours..."):
                with tempfile.TemporaryDirectory() as workdir:
                    result = run_pipeline(
                        raw_upload.getvalue(),
                        raw_upload.name,
                        compo_upload.getvalue(),
                        compo_upload.name,
                        projet,
                        signature_email,
                        date_input,
                        workdir,
                    )

                    excel_bytes = Path(result["excel_final_path"]).read_bytes()

            st.success("Pipeline exécuté avec succès.")

            col1, col2 = st.columns([1, 1])
            with col1:
                st.markdown('<div class="glass-card">', unsafe_allow_html=True)
                st.subheader("Objet Email")
                st.code(result["email_subject"])
                st.markdown('</div>', unsafe_allow_html=True)
            with col2:
                st.markdown('<div class="glass-card">', unsafe_allow_html=True)
                st.subheader("Fichier généré")
                st.download_button(
                    label=f"📥 Télécharger {result['excel_final_name']}",
                    data=excel_bytes,
                    file_name=result["excel_final_name"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                st.markdown('</div>', unsafe_allow_html=True)

            st.markdown('<div class="glass-card">', unsafe_allow_html=True)
            st.subheader("Aperçu Synthèse TL")
            st.dataframe(result["preview_tl"], use_container_width=True)
            st.markdown('</div>', unsafe_allow_html=True)

            st.markdown('<div class="glass-card">', unsafe_allow_html=True)
            st.subheader("Prévisualisation HTML de l'email")
            components.html(result["email_html"], height=900, scrolling=True)
            st.markdown('</div>', unsafe_allow_html=True)

            st.markdown('<div class="glass-card">', unsafe_allow_html=True)
            st.subheader("Copie rapide")
            components.html(result["copier_html"], height=180, scrolling=False)
            st.markdown('</div>', unsafe_allow_html=True)

        except Exception as e:
            st.exception(e)
else:
    st.info("Charge les 2 fichiers, renseigne le projet, la signature email et la date, puis lance le pipeline.")
