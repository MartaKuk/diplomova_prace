import sqlite3
from datetime import datetime
import pandas as pd
import os
import sys
import numpy as np
import requests
from bs4 import BeautifulSoup
from contextlib import redirect_stdout, redirect_stderr
from sqlalchemy import create_engine, text, bindparam
import win32com.client as win32


# Získání aktuálního roku a měsíce
current_year = datetime.now().year
current_month = datetime.now().month

# Výpočet předchozího měsíce
if current_month == 1:
    previous_month = 12
    previous_year = current_year - 1
else:
    previous_month = current_month - 1
    previous_year = current_year

# Posun o 11 měsíců zpět
start_year = previous_year
start_month = previous_month - 11
# Ošetření přechodu přes rok
while start_month <= 0:
    start_month += 12
    start_year -= 1
# Zjištění předcházejících plovoucích 12 m
start_period = start_year * 100 + start_month
end_period   = previous_year * 100 + previous_month

folder_name = f"VZP_{current_year}_{current_month}"
path = f"c:\\Users\\mkukackova\\PycharmProjects\\Dopocty\\{folder_name}\\"
path2 = f"p:\\CEEData\\CR\\COM\gov\\"
path3 = f"p:\\CEEData\\CR\\COM\gov\\{previous_year}{previous_month:02d}\\"

log_file = os.path.join(path3, "Python_run_log.txt")

def vytvor_db():
    # Vytvoř 'db' directory pokud neexistuje
    print("\n========================= Část 1: vytvor_db =========================")
    if not os.path.exists('db'):
        os.makedirs('db')

    # Connect do databáze 'Dopocty.db' v 'db' directory
    conn = sqlite3.connect('db/Dopocty.db')
    cursor = conn.cursor()

    cursor.execute("DROP TABLE IF EXISTS diagnozy")
    cursor.execute("DROP TABLE IF EXISTS centra")
    cursor.execute("DROP TABLE IF EXISTS sukl_reg_est")
    cursor.execute("DROP TABLE IF EXISTS sukl_reg_est_new_same_prd")
    cursor.execute("DROP TABLE IF EXISTS sukl_reg_est_new_same_who")
    cursor.execute("DROP TABLE IF EXISTS sukl_reg_est_new_new_prd")

    # Vytvoření tab 'diagnozy'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS diagnozy (
        DG_skupina TEXT,
        Nazev_DG_skupiny TEXT,
        ATC TEXT,
        Nazev_leciveho_pripravku TEXT,
        Diagnoza TEXT,
        Nazev_diagnozy TEXT
    )
    """)

    # Vytvoření tab 'centra'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS centra (
        ICZ TEXT,
        Nazev_ICZ TEXT,
        Kod_diagnosticke_skupiny TEXT,
        Nazev_diagnosticke_skupiny TEXT,
        Skupina_dle_uhradove_vyhlasky_MZ_CR TEXT,
        ATC TEXT,
        od_data TEXT,
        data_do TEXT
    )
    """)

    # Vytvoření tab 'sukl_reg_est'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sukl_reg_est (
        INACTIVE TEXT,
        GK_MSTR TEXT,
        CLI_SEG TEXT,
        ICZ TEXT,
        ICZ_NAME TEXT,
        SUKL TEXT,
        SUKL_NAME TEXT,
        WHO_ATC TEXT,
        PERIOD_FROM TEXT,
        PERIOD_TO TEXT,
        WEIGHT TEXT,
        NOTE TEXT,
        REASON TEXT,
        ATC4 TEXT,
        LAUNCH TEXT,
        TYPE TEXT,
        MNF TEXT,
        CORP TEXT
    )
    """)

    # Vytvoření tab 'sukl_reg_est_new_same_prd'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sukl_reg_est_new_same_prd (
        IMSCODE TEXT,
        SUKL_CODES TEXT,
        LAUNCH TEXT,
        ACTIVE_GOV_PANEL_FROM TEXT,
        ACTIVE_GOV_PANEL_TO TEXT,
        BRAND TEXT,
        PACK TEXT,
        MNF TEXT,
        CORP TEXT,
        WHO_ATC5 TEXT,
        IMSCODE_SAME_PRD TEXT,
        SUKL_SAME_PRD TEXT,
        BRAND_SAME_PRD TEXT,
        PACK_SAME_PRD TEXT,
        MNF_SAME_PRD TEXT,
        WHO_ATC5_SAME_PRD TEXT
    )
    """)

    # Vytvoření tab 'sukl_reg_est_new_same_who'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sukl_reg_est_new_same_who (
        IMSCODE TEXT,
        SUKL_CODES TEXT,
        LAUNCH TEXT,
        ACTIVE_GOV_PANEL_FROM TEXT,
        ACTIVE_GOV_PANEL_TO TEXT,
        BRAND TEXT,
        PACK TEXT,
        MNF TEXT,
        WHO_ATC5 TEXT,
        IMSCODE_SAME_WHO TEXT,
        SUKL_SAME_WHO TEXT,
        BRAND_SAME_WHO TEXT,
        PACK_SAME_WHO TEXT,
        MNF_SAME_WHO TEXT,
        WHO_ATC5_SAME_WHO TEXT
    )
    """)

    # Vytvoření tab 'sukl_reg_est_new_new_prd'
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS sukl_reg_est_new_new_prd (
        IMSCODE TEXT,
        LAUNCH TEXT,
        ACTIVE_GOV_PANEL_FROM TEXT,
        ACTIVE_GOV_PANEL_TO TEXT,
        BRAND TEXT,
        PACK TEXT,
        MNF TEXT,
        CORP TEXT,
        RXFLAG TEXT,
        ATC1 TEXT,
        ATC2 TEXT,
        ATC3 TEXT,
        ATC4 TEXT,
        WHO_ATC1 TEXT,
        WHO_ATC2 TEXT,
        WHO_ATC3 TEXT,
        WHO_ATC4 TEXT,
        WHO_ATC5 TEXT,
        UNIT_SUKL TEXT,
        VALUE_SUKL TEXT,
        UNIT_WHS TEXT,
        UNIT_ADD TEXT,
        TYPE TEXT,
        SUKL_CODES TEXT,
        PRICE_SUKL
    )
    """)

    # Potvrzení a uzavření connection
    conn.commit()
    conn.close()

    print("Část programu vytvor_db skončila úspěšně, databáze byla vytvořena.")

def stazeni_open_zdroju():
    print("\n========================= Část 2: stazeni_open_zdroju =========================")
    # URL of the page containing the link to the .xlsx file
    url = "https://www.vzp.cz/poskytovatele/informace-pro-praxi/seznamy-center-a-szz/seznam-specializovanych-pracovist-center-se-zvlastni-smlouvou"

    try:
        # Načtení stránky VZP
        response = requests.get(url, timeout=30)
        response.raise_for_status()

        soup = BeautifulSoup(response.content, 'html.parser')

    except requests.exceptions.RequestException as e:
        raise Exception(f"Chyba při načítání stránky VZP: {e}")

    # Funkce pro stažení souboru
    def download_file(link_text, filename):

        # Vyhledání odkazu
        link_tag = soup.find(
            'a',
            string=lambda text: text and link_text in text
        )

        if not link_tag:
            raise Exception(
                f"Na stránce nebyl nalezen odkaz obsahující text '{link_text}'. "
                "Pravděpodobně došlo ke změně názvu souboru nebo struktury webu."
            )

        file_url = link_tag.get('href')

        if not file_url:
            raise Exception(
                f"Odkaz '{link_text}' neobsahuje atribut href."
            )

        try:
            # Stažení souboru
            file_response = requests.get(file_url, timeout=60)
            file_response.raise_for_status()

        except requests.exceptions.RequestException as e:
            raise Exception(
                f"Chyba při stahování souboru '{filename}': {e}"
            )


        # Uložení
        file_path = os.path.join(path, filename)
        try:
            with open(file_path, 'wb') as file:
                file.write(file_response.content)

            print(f"Soubor '{filename}' byl úspěšně uložen.")

        except OSError as e:
            raise Exception(
                f"Chyba při ukládání souboru '{file_path}': {e}"
            )

    # Stažení a uložení "Seznam specializovaných pracovišť – center se Zvláštní smlouvou"
    download_file("Seznam specializovaných pracovišť – center se Zvláštní smlouvou",
                  "Seznam_specializovanych_pracovist.xlsx")

    # Stažení a uložení "KATDIAGNOP"
    download_file("KATDIAGNOP", "KATDIAGNOP.xlsx")


    print("Část programu stazeni_open_zdroju byla úspěšně dokončena, Open zdroje byly staženy.")

def nacti_xls_do_db():
    print("\n========================= Část 3: nacti_xls_do_db =========================")
    # Otevření Excel files
    xls_diag = pd.ExcelFile(path + "KATDIAGNOP.xlsx", engine="openpyxl")
    xls_centra = pd.ExcelFile(path + "Seznam_specializovanych_pracovist.xlsx", engine="openpyxl")
    xls_sukl_reg_est = pd.ExcelFile(path2 + "cz_sukl_reg_est.xlsx", engine="openpyxl")
    xls_sukl_reg_est_new = pd.ExcelFile(path3 + "cz_sukl_reg_est_new.xlsx", engine="openpyxl")

    # Load files
    df_diag = pd.read_excel(xls_diag, sheet_name="DG ATC Hlavní diagnóza", skiprows=1, dtype=str)
    df_centra = pd.read_excel(xls_centra, dtype=str)
    df_sukl_reg_est = pd.read_excel(xls_sukl_reg_est, sheet_name="REGIONAL_SPLITS", dtype=str)
    df_sukl_reg_est_new_same_prd = pd.read_excel(xls_sukl_reg_est_new, sheet_name="IMSCODE_SAME_PRD", dtype=str)
    df_sukl_reg_est_new_same_who = pd.read_excel(xls_sukl_reg_est_new, sheet_name="IMSCODE_SAME_WHO", dtype=str)
    df_sukl_reg_est_new_new_prd = pd.read_excel(xls_sukl_reg_est_new, sheet_name="NEW", dtype=str)

    # Remove columns with 'Unnamed' in their name
    df_centra = df_centra.loc[:, ~df_centra.columns.str.contains('^Unnamed')]
    df_sukl_reg_est_new_same_prd = df_sukl_reg_est_new_same_prd.dropna(subset=['SUKL_CODES'])
    df_sukl_reg_est_new_same_who = df_sukl_reg_est_new_same_who.dropna(subset=['SUKL_CODES'])

    # Connect do databáze Dopočty.db
    conn = sqlite3.connect('db/Dopocty.db')
    cursor = conn.cursor()

    # Smaž obsah tabulek
    cursor.execute("DELETE FROM diagnozy")
    conn.commit()
    cursor.execute("DELETE FROM centra")
    conn.commit()
    cursor.execute("DELETE FROM sukl_reg_est")
    conn.commit()
    cursor.execute("DELETE FROM sukl_reg_est_new_same_prd")
    conn.commit()
    cursor.execute("DELETE FROM sukl_reg_est_new_same_who")
    conn.commit()
    cursor.execute("DELETE FROM sukl_reg_est_new_new_prd")
    conn.commit()

    df_diag = df_diag.rename(columns={"DG skupina": "DG_skupina", "Název DG skupiny": "Nazev_DG_skupiny", "ATC": "ATC",
                                      "Název léčivého přípravku": "Nazev_leciveho_pripravku", "Diagnóza": "Diagnoza",
                                      "Název diagnózy": "Nazev_diagnozy"})
    df_centra = df_centra.rename(
        columns={"IČZ": "ICZ", "Název IČZ": "Nazev_ICZ", "Kód diagnostické skupiny": "Kod_diagnosticke_skupiny",
                 "Název diagnostické skupiny": "Nazev_diagnosticke_skupiny",
                 "Skupina dle úhradové vyhlášky MZ ČR": "Skupina_dle_uhradove_vyhlasky_MZ_CR",
                 "ATC": "ATC", " od data": "od_data", " data do": "data_do"})

    # Vložte data do existující tabulky
    df_diag.to_sql(name='diagnozy', con=conn, if_exists='append', index=False)
    df_centra.to_sql(name='centra', con=conn, if_exists='append', index=False)
    df_sukl_reg_est.to_sql(name='sukl_reg_est', con=conn, if_exists='append', index=False)
    df_sukl_reg_est_new_same_prd.to_sql(name='sukl_reg_est_new_same_prd', con=conn, if_exists='append', index=False)
    df_sukl_reg_est_new_same_who.to_sql(name='sukl_reg_est_new_same_who', con=conn, if_exists='append', index=False)
    df_sukl_reg_est_new_new_prd.to_sql(name='sukl_reg_est_new_new_prd', con=conn, if_exists='append', index=False)

    # Zavření připojení
    conn.commit()
    conn.close()

    print("Část programu nacti_xls_do_db byla úspěšně dokončena, Xls soubory diagnozy, centra, sukl_reg_ext , sukl_reg_est_new byly načteny do Dopocty.db.")

def update_sukl_reg_est_by_same_prd():
    print("\n========================= Část 4: update_sukl_reg_est_by_same_prd =========================")

    # Připojení k SQLite databázi
    conn = sqlite3.connect("db/Dopocty.db")

    # Načtení Sukl_reg_est platných záznamů
    sukl_reg_est_df = pd.read_sql_query("SELECT * FROM sukl_reg_est WHERE PERIOD_TO IS NULL", conn)

    # Načtení Sukl_reg_est_new / same_prd záznamů, které namají WHO_ATC5 B05B
    sukl_reg_est_new_same_prd_df = pd.read_sql_query(
        "SELECT SUKL_CODES as SUKL,LAUNCH,PACK,MNF,CORP,WHO_ATC5,SUKL_SAME_PRD FROM sukl_reg_est_new_same_prd WHERE WHO_ATC5 NOT LIKE 'B05B%' GROUP BY SUKL_CODES,LAUNCH,PACK,MNF,CORP,WHO_ATC5,SUKL_SAME_PRD",
        conn)

    # Odstraníme mezery kolem SUKL kódů v obou DataFrame
    sukl_reg_est_df['SUKL'] = sukl_reg_est_df['SUKL'].str.strip()
    sukl_reg_est_new_same_prd_df['SUKL'] = sukl_reg_est_new_same_prd_df['SUKL'].str.strip()

    # Vytvoříme pomocný sloupec, který říká, zda se některý SUKL z druhého df nachází v prvním df
    def match_any_sukl(sukl_list_str, sukl_set):
        sukl_list = [s.strip() for s in sukl_list_str.split('|')]
        return any(s in sukl_set for s in sukl_list)

    # Vytvoříme množinu SUKL kódů z prvního df
    sukl_set = set(sukl_reg_est_df['SUKL'])

    # Aplikujeme propojení do druhého df
    sukl_reg_est_new_same_prd_df['exists_in_reg_df'] = sukl_reg_est_new_same_prd_df['SUKL'].apply(
        lambda x: match_any_sukl(x, sukl_set))

    # Odstraníme řádky, kde existuje shoda s některým SUKL kódem (produkt je již v produktovém koši zadán)
    sukl_reg_est_new_same_prd_df = sukl_reg_est_new_same_prd_df[
        sukl_reg_est_new_same_prd_df['exists_in_reg_df'] == False].copy()

    # Vytvoříme tabulku chyb (řádky, kde SUKL_SAME_PRD není v sukl_set)
    sukl_reg_est_new_same_prd_err = sukl_reg_est_new_same_prd_df[
        sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD'] == False].copy()

    # Vytvoříme název souboru pro err záznamy
    file_name = "sukl_reg_est_new_same_prd_err.xlsx"
    full_path = os.path.join(path3, file_name)

    # Uložení pouze pokud sukl_reg_est_new_same_prd_err.xlsx obsahuje záznamy
    if not sukl_reg_est_new_same_prd_err.empty:
        sukl_reg_est_new_same_prd_err.to_excel(full_path, index=False)
        print(f"Tabulka chyb byla uložena do: {full_path}")
    else:
        print("Tabulka se záznamy, kdy sukl_same_prd v produktovém koši neexistuje je prázdná, soubor nebude vytvořen.")

    # Odstraníme řádky, kde neexistuje shoda mezi NEW/Sukl_same_prd a reg_est/Sukl (same prd v produktovém koši neexistuje)
    sukl_reg_est_new_same_prd_df = sukl_reg_est_new_same_prd_df[
        sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD'].isin(sukl_set)
    ].copy()

    # Vytvoření množiny SUKL_SAME_PRD kódů
    sukl_same_prd_set = set(sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD'])

    # Filtrování záznamů ze sukl_reg_est_df, které odpovídají SUKL_SAME_PRD
    sukl_reg_est_temp_df = sukl_reg_est_df[sukl_reg_est_df['SUKL'].isin(sukl_same_prd_set)].copy()

    # Odstranění mezer
    sukl_reg_est_temp_df['SUKL'] = sukl_reg_est_temp_df['SUKL'].str.strip()
    sukl_reg_est_new_same_prd_df['SUKL'] = sukl_reg_est_new_same_prd_df['SUKL'].str.strip()
    sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD'] = sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD'].str.strip()

    # Vytvoření pomocného sloupce s prvním SUKL kódem ze SUKL_SAME_PRD, zde je to ok
    sukl_reg_est_new_same_prd_df['SUKL_SAME_PRD_FIRST_SUKL'] = sukl_reg_est_new_same_prd_df['SUKL'].apply(
        lambda x: x.split('|')[0].strip())

    # Sloučení dat podle SUKL z temp_df a SUKL_SAME_PRD_FIRST_SUKL z new_same_prd_df
    merged_df = pd.merge(
        sukl_reg_est_temp_df,
        sukl_reg_est_new_same_prd_df[['SUKL_SAME_PRD', 'PACK', 'LAUNCH', 'SUKL_SAME_PRD_FIRST_SUKL']],
        left_on='SUKL',
        right_on='SUKL_SAME_PRD',
        how='left'
    )

    # Přepsání hodnot ve sloupcích SUKL, SUKL_NAME, LAUNCH
    merged_df['SUKL'] = merged_df['SUKL_SAME_PRD_FIRST_SUKL']
    merged_df['SUKL_NAME'] = merged_df['PACK']
    merged_df['LAUNCH'] = merged_df['LAUNCH_y']

    # Odstranění pomocných sloupců
    sukl_reg_est_temp_df = merged_df.drop(
        columns=['PACK', 'LAUNCH_y', 'LAUNCH_x', 'SUKL_SAME_PRD_FIRST_SUKL', 'SUKL_SAME_PRD'])

    sukl_reg_est_temp_df['PERIOD_FROM'] = 'None'

    # Set pandas display options to show all columns
    pd.set_option('display.max_columns', None)

    sukl_reg_est_new_df = pd.concat([sukl_reg_est_df, sukl_reg_est_temp_df], ignore_index=True)

    print(f"Produktový koš byl aktualizován produkty ze sukl_reg_est_by_same_prd,\n"
          f"Počet záznamů v sukl_reg_est_df {len(sukl_reg_est_df)},\n"
          f"Počet záznamů v sukl_reg_est_temp_df {len(sukl_reg_est_temp_df)},\n"
          f"Výčet záznamů v sukl_reg_est_temp_df:\n"
          f"{sukl_reg_est_temp_df[['GK_MSTR', 'CLI_SEG', 'ICZ','SUKL', 'SUKL_NAME', 'WHO_ATC','WEIGHT', 'TYPE']].sort_values(['SUKL', 'ICZ']).to_string(index=False)}"
    )
    print(f"Počet záznamů v sukl_reg_est_new_df {len(sukl_reg_est_new_df)}")


    TABLE = 'sukl_reg_est'
    NULL_COL = 'PERIOD_TO'

    conn = sqlite3.connect("db/Dopocty.db")
    try:
        # Pro kontrolní výpisy
        cur = conn.cursor()
        cur.execute(f"SELECT COUNT(*) FROM {TABLE}")
        before_total = cur.fetchone()[0]
        cur.execute(f"SELECT COUNT(*) FROM {TABLE} WHERE {NULL_COL} IS NULL")
        before_nulls = cur.fetchone()[0]

        print(f"Před mazáním: celkem {before_total}, z toho {before_nulls} s {NULL_COL} IS NULL")

        # === Transakce ===
        with conn:
            # 1) Smazat záznamy s Period_to IS NULL
            conn.execute(f"DELETE FROM {TABLE} WHERE {NULL_COL} IS NULL")

            # 2) Přidat nový obsah z DataFrame
            #    method='multi' je rychlejší; uprav chunksize dle velikosti
            sukl_reg_est_new_df.to_sql(TABLE, conn, if_exists='append', index=False, method='multi', chunksize=1000)

        # Kontroly po operacích
        cur.execute(f"SELECT COUNT(*) FROM {TABLE}")
        after_total = cur.fetchone()[0]
        cur.execute(f"SELECT COUNT(*) FROM {TABLE} WHERE {NULL_COL} IS NULL")
        after_nulls = cur.fetchone()[0]

        print(f"Po operaci: celkem {after_total}, z toho {after_nulls} s {NULL_COL} IS NULL")
        print(f"Část programu update_sukl_reg_est_by_same_prd byla úspěšně dokončena, změna v počtu řádků: {after_total - before_total:+d}")

    finally:
        conn.close()

def update_sukl_reg_est_by_same_who():
    print("\n========================= Část 5: update_sukl_reg_est_by_same_who =========================")

    # Připojení k SQLite databázi
    conn = sqlite3.connect("db/Dopocty.db")

    # Načtení Sukl_reg_est platných záznamů
    sukl_reg_est_df = pd.read_sql_query("SELECT * FROM sukl_reg_est WHERE PERIOD_TO IS NULL", conn)

    # Načtení Sukl_reg_est_new / same_who záznamů, JEN PRODUKTY S WHO_ATC5 NEZAČÍNAJÍCÍ B05B
    sukl_reg_est_new_same_who_df = pd.read_sql_query(
        "SELECT SUKL_CODES as SUKL,LAUNCH,PACK,MNF,WHO_ATC5,SUKL_SAME_WHO FROM sukl_reg_est_new_same_who WHERE WHO_ATC5 NOT LIKE 'B05B%' GROUP BY SUKL_CODES,LAUNCH,PACK,MNF,WHO_ATC5,SUKL_SAME_WHO",
        conn)

    # Odstraníme mezery kolem SUKL kódů v obou DataFrame
    sukl_reg_est_df['SUKL'] = sukl_reg_est_df['SUKL'].str.strip()
    sukl_reg_est_new_same_who_df['SUKL'] = sukl_reg_est_new_same_who_df['SUKL'].str.strip()

    # Vytvoříme pomocný sloupec, ve kterem budu detekovat, zda se některý SUKL z druhého df nachází v prvním df
    def match_any_sukl(sukl_list_str, sukl_set):
        sukl_list = [s.strip() for s in sukl_list_str.split('|')]
        return any(s in sukl_set for s in sukl_list)

    # Vytvoříme množinu SUKL kódů z prvního df
    sukl_set = set(sukl_reg_est_df['SUKL'])

    # Aplikujeme propojení do druhého df
    sukl_reg_est_new_same_who_df['exists_in_reg_df'] = sukl_reg_est_new_same_who_df['SUKL'].apply(
        lambda x: match_any_sukl(x, sukl_set))

    # Odstraníme řádky, kde existuje shoda s některým SUKL kódem (produkt je již v produktovém koši zadán)
    sukl_reg_est_new_same_who_df = sukl_reg_est_new_same_who_df[
        sukl_reg_est_new_same_who_df['exists_in_reg_df'] == False].copy()

    # Vytvoříme tabulku chyb (řádky, kde SUKL_SAME_who není v sukl_set)
    sukl_reg_est_new_same_who_err = sukl_reg_est_new_same_who_df[
        sukl_reg_est_new_same_who_df['SUKL_SAME_WHO'] == False].copy()

    # Vytvoříme název souboru pro err záznamy
    file_name = "sukl_reg_est_new_same_who_err.xlsx"
    full_path = os.path.join(path3, file_name)

    # Uložení pouze pokud sukl_reg_est_new_same_who_err.xlsx obsahuje záznamy
    if not sukl_reg_est_new_same_who_err.empty:
        sukl_reg_est_new_same_who_err.to_excel(full_path, index=False)
        print("****************************************")
        print(f"Tabulka chyb byla uložena do: {full_path}")
    else:
        print("Tabulka se záznamy, kdy sukl_same_who v produktovém koši neexistuje je prázdná, soubor nebude vytvořen.")

    # Odstraníme řádky, kde neexistuje shoda mezi NEW/Sukl_same_who a reg_est/Sukl (same prd v produktovém koši neexistuje)
    sukl_reg_est_new_same_who_df = sukl_reg_est_new_same_who_df[
        sukl_reg_est_new_same_who_df['SUKL_SAME_WHO'].isin(sukl_set)
    ].copy()

    # Vytvoření množiny SUKL_SAME_WHO kódů
    sukl_same_who_set = set(sukl_reg_est_new_same_who_df['SUKL_SAME_WHO'])

    # Filtrování záznamů ze sukl_reg_est_df, které odpovídají SUKL_SAME_PRD
    sukl_reg_est_who_temp_df = sukl_reg_est_df[sukl_reg_est_df['SUKL'].isin(sukl_same_who_set)].copy()

    # Odstranění mezer
    sukl_reg_est_who_temp_df['SUKL'] = sukl_reg_est_who_temp_df['SUKL'].str.strip()
    sukl_reg_est_new_same_who_df['SUKL'] = sukl_reg_est_new_same_who_df['SUKL'].str.strip()
    sukl_reg_est_new_same_who_df['SUKL_SAME_WHO'] = sukl_reg_est_new_same_who_df['SUKL_SAME_WHO'].str.strip()

    # Vytvoření pomocného sloupce s prvním SUKL kódem ze SUKL_SAME_WHO, zde je to ok
    sukl_reg_est_new_same_who_df['SUKL_SAME_WHO_FIRST_SUKL'] = sukl_reg_est_new_same_who_df['SUKL'].apply(
        lambda x: x.split('|')[0].strip())

    # Sloučení dat podle SUKL z temp_df a SUKL_SAME_WHO_FIRST_SUKL z new_same_who_df
    merged_df = pd.merge(
        sukl_reg_est_who_temp_df,
        sukl_reg_est_new_same_who_df[['SUKL_SAME_WHO', 'PACK', 'LAUNCH', 'SUKL_SAME_WHO_FIRST_SUKL']],
        left_on='SUKL',
        right_on='SUKL_SAME_WHO',
        how='left'
    )

    # Přepsání hodnot ve sloupcích SUKL, SUKL_NAME, LAUNCH
    merged_df['SUKL'] = merged_df['SUKL_SAME_WHO_FIRST_SUKL']
    merged_df['SUKL_NAME'] = merged_df['PACK']
    merged_df['LAUNCH'] = merged_df['LAUNCH_y']

    # Odstranění pomocných sloupců
    sukl_reg_est_who_temp_df = merged_df.drop(
        columns=['PACK', 'LAUNCH_y', 'LAUNCH_x', 'SUKL_SAME_WHO_FIRST_SUKL', 'SUKL_SAME_WHO'])

    sukl_reg_est_who_temp_df['PERIOD_FROM'] = 'None'

    # Set pandas pro zobrazení všech sloupců
    pd.set_option('display.max_columns', None)

    sukl_reg_est_who_new_df = pd.concat([sukl_reg_est_df, sukl_reg_est_who_temp_df], ignore_index=True)


    print(f"Produktový koš byl aktualizován produkty ze sukl_reg_est_by_same_who,\n"
          f"Počet záznamů v sukl_reg_est_df {len(sukl_reg_est_df)},\n"
          f"Počet záznamů v sukl_reg_est_who_temp_df {len(sukl_reg_est_who_temp_df)},\n"
          f"Výčet záznamů v sukl_reg_est_who_temp_df:\n"
          f"{sukl_reg_est_who_temp_df[['GK_MSTR', 'CLI_SEG', 'ICZ', 'SUKL', 'SUKL_NAME', 'WHO_ATC','WEIGHT', 'TYPE']].sort_values(['SUKL', 'ICZ']).to_string(index=False)}"
    )
    print(f"Počet záznamů v sukl_reg_est_who_new_df {len(sukl_reg_est_who_new_df)}")

    TABLE = 'sukl_reg_est'
    NULL_COL = 'PERIOD_TO'

    conn = sqlite3.connect("db/Dopocty.db")
    try:
        # Pro kontrolní výpisy
        cur = conn.cursor()
        cur.execute(f"SELECT COUNT(*) FROM {TABLE}")
        before_total = cur.fetchone()[0]
        cur.execute(f"SELECT COUNT(*) FROM {TABLE} WHERE {NULL_COL} IS NULL")
        before_nulls = cur.fetchone()[0]

        print(f"Před mazáním: celkem {before_total}, z toho {before_nulls} s {NULL_COL} IS NULL")

        # === Transakce ===
        with conn:
            # 1) Smazat záznamy s Period_to IS NULL
            conn.execute(f"DELETE FROM {TABLE} WHERE {NULL_COL} IS NULL")

            # 2) Přidat nový obsah z DataFrame
            #    method='multi' je rychlejší; uprav chunksize dle velikosti
            sukl_reg_est_who_new_df.to_sql(TABLE, conn, if_exists='append', index=False, method='multi', chunksize=1000)

        # Kontroly po operacích
        cur.execute(f"SELECT COUNT(*) FROM {TABLE}")
        after_total = cur.fetchone()[0]
        cur.execute(f"SELECT COUNT(*) FROM {TABLE} WHERE {NULL_COL} IS NULL")
        after_nulls = cur.fetchone()[0]

        print(f"Po operaci: celkem {after_total}, z toho {after_nulls} s {NULL_COL} IS NULL")
        print(f"Část programu update_sukl_reg_est_by_same_who byla úspěšně dokončena, změna v počtu řádků: {after_total - before_total:+d}")

    finally:
        conn.close()

def update_sukl_reg_est_by_new_prd():
    print("\n========================= Část 6: update_sukl_reg_est_by_new_prd =========================")

    # Připojení k SQLite databázi
    conn = sqlite3.connect("db/Dopocty.db")

    # Načtení Sukl_reg_est platných záznamů
    sukl_reg_est_df = pd.read_sql_query("SELECT * FROM sukl_reg_est WHERE PERIOD_TO IS NULL", conn)

    # Načtení Sukl_reg_est_new / new_prd záznamů
    sukl_reg_est_new_new_prd_df = pd.read_sql_query(
        "SELECT SUKL_CODES as SUKL,LAUNCH,BRAND,PACK,MNF,ATC4,WHO_ATC3,WHO_ATC5 FROM sukl_reg_est_new_new_prd WHERE LAUNCH = (SELECT MAX(LAUNCH) FROM sukl_reg_est_new_new_prd) and WHO_ATC5 NOT LIKE 'B05B%' GROUP BY SUKL_CODES,LAUNCH,BRAND,PACK,MNF,ATC4,WHO_ATC3,WHO_ATC5",
        conn)

    # Přidání později plněných sloupců na konec (výchozí hodnoty NaN/None)
    for col in ['diagnozy', 'coverage_whs_retail', 'coverage_whs_hosp', 'coverage_whs_phys', 'coverage_whs_all', 'whs_icz', 'dis13', 'whs_icz/dis13']:
        sukl_reg_est_new_new_prd_df[col] = pd.NA

    # Odstraníme mezery kolem SUKL kódů v obou DataFrame
    sukl_reg_est_df['SUKL'] = sukl_reg_est_df['SUKL'].str.strip()
    sukl_reg_est_new_new_prd_df['SUKL'] = sukl_reg_est_new_new_prd_df['SUKL'].str.strip()

    # Vytvoříme pomocný sloupec, který říká, zda se některý SUKL ze sukl_reg_est_new_new_prd_df nachází v sukl_reg_est_df
    def match_any_sukl(sukl_list_str, sukl_set):
        sukl_list = [s.strip() for s in sukl_list_str.split('|')]
        return any(s in sukl_set for s in sukl_list)

    # Vytvoříme množinu SUKL kódů z prvního df
    sukl_set = set(sukl_reg_est_df['SUKL'])

    # Aplikujeme propojení do druhého df
    sukl_reg_est_new_new_prd_df['exists_in_reg_df'] = sukl_reg_est_new_new_prd_df['SUKL'].apply(
        lambda x: match_any_sukl(x, sukl_set))

    # Odstraníme řádky, kde existuje shoda s některým SUKL kódem (produkt je již v produktovém koši zadán)
    sukl_reg_est_new_new_prd_df = sukl_reg_est_new_new_prd_df[
        sukl_reg_est_new_new_prd_df['exists_in_reg_df'] == False].copy()

    # Vytvoříme množinu WHO_ATC3 kódů ze sukl_reg_est_df
    whoatc3_set = set(sukl_reg_est_df['WHO_ATC'])

    # Odstraníme řádky, kde neexistuje shoda mezi new_new_prd/WhoAtc3 a reg_est/WhoAtc3 (WhoAtc3 v produktovém koši neexistuje)
    sukl_reg_est_new_new_prd_df = sukl_reg_est_new_new_prd_df[
        sukl_reg_est_new_new_prd_df['WHO_ATC3'].isin(whoatc3_set)
    ].copy()

    # Pokud je sukl_reg_est_new_new_prd_df prázdný, program ukončím, dopočty jsou ukončené
    if sukl_reg_est_new_new_prd_df.empty:
        print("DataFrame sukl_reg_est_new_new_prd_df je prázdný. Dopočtový proces byl úspěšně dokončen.")
        raise SystemExit(0)

    # Vytvoření množiny SUKL_SAME_WHO kódů
    Whoatc5_new_prd_set = set(sukl_reg_est_new_new_prd_df['WHO_ATC5'])
    Brand_new_prd_set = set(sukl_reg_est_new_new_prd_df['BRAND'])

    print("WhoAtc5 skupiny, které je třeba přidat do cz_sukl_reg_est")
    print(f"Whoatc5_new_prd_set: {Whoatc5_new_prd_set}")
    print(f"Brand_new_prd_set: {Brand_new_prd_set}")

    ######## Načtení diagnozy_df pro zjištění, zda  je Brand_new_prd_set obsažen v diagnory_df, a tudíž jaký typ reg_est bude použit
    #nachází-li se v diagnozy_df, bude použit reg_est1 nebo reg_est3, nenachází-li se v diagnozy_df, pak bude použit reg_est2
    diagnozy_df = pd.read_sql_query(
        "SELECT ATC as Whoatc5,Nazev_leciveho_pripravku as BRAND FROM diagnozy GROUP BY ATC,Nazev_leciveho_pripravku",
        conn)

    # Odstraníme mezery kolem BRANDŮ v obou DataFrame
    sukl_reg_est_new_new_prd_df['BRAND'] = sukl_reg_est_new_new_prd_df['BRAND'].str.strip()
    diagnozy_df['BRAND'] = diagnozy_df['BRAND'].str.strip()

    # Vytvoříme množinu brandů z diagnozy_df JEŠTĚ PŘED tím, než se s ním dál pracuje
    diagnozy_brand_set = set()

    for value in diagnozy_df["BRAND"].dropna():
        diagnozy_brand_set.update(
            brand.strip()
            for brand in str(value).split(",")
        )

    # Funkce: vrátí True, pokud se aspoň jedna varianta brandu (oddělená ',') nachází v diagnozy_brand_set
    def is_brand_in_diagnozy(brand_value: str, brand_ref_set: set) -> bool:
        if pd.isna(brand_value):
            return False
        # Některé záznamy mohou mít více brandů oddělených ','
        parts = [p.strip() for p in str(brand_value).split(',')]
        return any(p in brand_ref_set for p in parts if p)

    # Naplníme sloupec 'diagnozy' v sukl_reg_est_new_new_prd_df hodnotami 'YES' / 'NO'
    sukl_reg_est_new_new_prd_df['diagnozy'] = np.where(
        sukl_reg_est_new_new_prd_df['BRAND'].apply(lambda x: is_brand_in_diagnozy(x, diagnozy_brand_set)),
        'YES',
        'NO'
    )

    print(f"Produkty obsažné v sukl_reg_est_new_new_prd_df:\n"
          f"{sukl_reg_est_new_new_prd_df[['SUKL', 'LAUNCH', 'PACK', 'WHO_ATC3', 'diagnozy', 'exists_in_reg_df']].sort_values('WHO_ATC3').to_string(index=False)}"
    )

    # Spočítáme sum(unit) z crm_file pro dopočítávané Who_atc3 skupiny

    WHO_ATC3 = (
        sukl_reg_est_new_new_prd_df["WHO_ATC3"]
        .dropna()
        .unique()
        .tolist()
    )

    # Připojení k Oracle
    oracle_connection_string = (
        "oracle+oracledb://read:cteni@WOKSORA5065P:1521/?service_name=ceedata.production.imsglobal.com"
    )

    engine = create_engine(oracle_connection_string)

    # Selekt z Crm_file na Oracle
    sql = text("""
            SELECT
                n.who_atc3,
                c.typecli_ch,
                SUM(m.unit) AS units
            FROM DBO.CRM_FILE m
            INNER JOIN DBO.CRM_PRDBRG p
                ON m.period = p.period
               AND m.gk_prod = p.gk_prod
            INNER JOIN DBO.CRA_NDF_DTM_PACKS n
                ON p.imscode = n.imscode
            INNER JOIN DBO.CRM_CLIBRG c
                ON m.period = c.period
               AND m.gk_cli = c.gk_cli
            WHERE m.gk_src NOT LIKE 'Z%'
              AND c.typecli_ch in ('P','S','V','H','N','L','M')
              AND m.period BETWEEN :start_period AND :end_period
              AND n.who_atc3 IN :WHO_ATC3
            GROUP BY
                n.who_atc3,
                c.typecli_ch
        """).bindparams(bindparam("WHO_ATC3", expanding=True))


    with engine.connect() as conn:
        conn.exec_driver_sql("ALTER SESSION SET CURRENT_SCHEMA = DBO")
        cli_df_select = pd.read_sql(
            sql, conn,
            params={"start_period": start_period, "end_period": end_period, "WHO_ATC3": WHO_ATC3}
        )
    if cli_df_select.empty:
        print("Oracle vrátil 0 řádků – nelze pokračovat.")
        return

    sqlite_conn = sqlite3.connect("db/Dopocty.db")

    print(f"Selekt sum units za plovoucích 12M z CRM_FILE pro hledanou WHOATC3 skupinu a type_cli (cli_df_select):\n"
          f"{cli_df_select[['who_atc3', 'typecli_ch', 'units']].sort_values('who_atc3').to_string(index=False)}"
          )

    # Doplnění součtů unit z Crm_file za jednotlivé trhy do sukl_reg_est_new_new_prd_df
    # Retail = P,S,V
    retail = (
        cli_df_select.loc[
            cli_df_select["typecli_ch"].isin(["P", "S", "V"])
        ]
        .groupby("who_atc3")["units"]
        .sum()
    )

    # Hospital = H,N
    hosp = (
        cli_df_select.loc[
            cli_df_select["typecli_ch"].isin(["H", "N"])
        ]
        .groupby("who_atc3")["units"]
        .sum()
    )

    # Physicians = M
    phys = (
        cli_df_select.loc[
            cli_df_select["typecli_ch"] == "M"
            ]
        .groupby("who_atc3")["units"]
        .sum()
    )

    # All = P,S,V,H,N,M
    all_cov = (
        cli_df_select.loc[
            cli_df_select["typecli_ch"].isin(["P", "S", "V", "H", "N", "M"])
        ]
        .groupby("who_atc3")["units"]
        .sum()
    )

    # Doplnění do produktového sukl_reg_est_new_new_prd_df
    sukl_reg_est_new_new_prd_df["coverage_whs_retail"] = (
        sukl_reg_est_new_new_prd_df["WHO_ATC3"]
        .map(retail)
        .fillna(0)
    )

    sukl_reg_est_new_new_prd_df["coverage_whs_hosp"] = (
        sukl_reg_est_new_new_prd_df["WHO_ATC3"]
        .map(hosp)
        .fillna(0)
    )

    sukl_reg_est_new_new_prd_df["coverage_whs_phys"] = (
        sukl_reg_est_new_new_prd_df["WHO_ATC3"]
        .map(phys)
        .fillna(0)
    )

    sukl_reg_est_new_new_prd_df["coverage_whs_all"] = (
        sukl_reg_est_new_new_prd_df["WHO_ATC3"]
        .map(all_cov)
        .fillna(0)
    )

    def get_cli_seg(row):
        all_cov = row["coverage_whs_all"]

        if pd.isna(all_cov) or all_cov == 0:
            print("coverage_whs_all = 0 pro klienty PSVHNM")
            return None


        retail_ratio = row["coverage_whs_retail"] / all_cov
        hosp_ratio = row["coverage_whs_hosp"] / all_cov
        phys_ratio = row["coverage_whs_phys"] / all_cov

        if retail_ratio >= 0.9:
            return "P, S, V"

        if hosp_ratio >= 0.9:
            return "H, N"

        if phys_ratio >= 0.9:
            return "M"

        if retail_ratio >= 0.1 and hosp_ratio >= 0.1:
            if phys_ratio >= 0.1:
                return "P, S, V, H, N, M"

        if retail_ratio >= 0.1 and phys_ratio >= 0.1:
            return "P, S, V, M"

        if phys_ratio >= 0.1 and hosp_ratio >= 0.1:
            return "H, N, M"

        else:
            return "P, S, V, H, N"

    conn = sqlite3.connect("db/Dopocty.db")

    def table_exists(conn, table_name: str) -> bool:
        cur = conn.cursor()
        cur.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
            (table_name,)
        )
        return cur.fetchone() is not None

    table_name = 'Sukl_reg_est_new_new_prd_upd'

    # Pokud Sukl_reg_est_new_new_prd_df existuje, vložím obsah Sukl_reg_est_new_new_prd_df
    if table_exists(conn, table_name):
        with conn:
            conn.execute(f"DELETE FROM {table_name}")
        sukl_reg_est_new_new_prd_df.to_sql(
            name=table_name,
            con=conn,
            if_exists='append',
            index=False
            )
    else:
        # Tabulka neexistuje → vytvoř a naplň
        sukl_reg_est_new_new_prd_df.to_sql(
            name=table_name,
            con=conn,
            if_exists='replace',
            index=False
        )

    # pouze záznamy, které nejsou obsaženy v seznamu centrových diagnoz
    diagnozy_no = sukl_reg_est_new_new_prd_df[
        sukl_reg_est_new_new_prd_df["diagnozy"] == "NO"
        ].copy()

    sukl_reg_est_new_new_prd_add_df = pd.DataFrame({
            "INACTIVE": np.nan,
            "GK_MSTR": np.nan,
            "CLI_SEG": diagnozy_no.apply(get_cli_seg, axis=1),
            "ICZ": np.nan,
            "ICZ_NAME": np.nan,
            "SUKL": diagnozy_no["SUKL"],
            "SUKL_NAME": diagnozy_no["PACK"],
            "WHO_ATC": diagnozy_no["WHO_ATC3"],
            "PERIOD_FROM": np.nan,
            "PERIOD_TO": np.nan,
            "WEIGHT": np.nan,
            "NOTE": "AUTOVýčet SUKL - produkty dopočítat dle WHOATC3 do CLI_SEG odvozeného z potenciálu trhu",
            "REASON": np.nan,
            "ATC4": diagnozy_no["ATC4"],
            "LAUNCH": diagnozy_no["LAUNCH"],
            "TYPE": "REG_EST_TYPE2",
            "MNF": diagnozy_no["MNF"],
            "CORP": np.nan
        })

    print(f"Záznamy jejichž skupiny se nevyskytují v diagnózy (sukl_reg_est_new_new_prd_add_df):\n"
          f"{sukl_reg_est_new_new_prd_add_df[['GK_MSTR', 'CLI_SEG', 'ICZ', 'SUKL', 'SUKL_NAME', 'WHO_ATC', 'WEIGHT', 'TYPE']].sort_values(['SUKL', 'ICZ']).to_string(index=False)}"
    )

    # Připojení k SQLite databázi
    conn = sqlite3.connect("db/Dopocty.db")
    sukl_reg_est = pd.read_sql(
        "SELECT * FROM sukl_reg_est",
        sqlite_conn
    )

    # přidání nových záznamů
    sukl_reg_est = pd.concat(
        [sukl_reg_est, sukl_reg_est_new_new_prd_add_df],
        ignore_index=True
    )

    sukl_reg_est_new_new_prd_add_df.to_sql(
        "sukl_reg_est",
        sqlite_conn,
        if_exists="append",
        index=False
    )

    if not (sukl_reg_est_new_new_prd_df["diagnozy"] == "YES").any():
        print(f"Výčet záznamů v sukl_reg_est_new_new_prd_df:\n"
              f"{sukl_reg_est_new_new_prd_df[['SUKL', 'LAUNCH', 'BRAND', 'PACK', 'WHO_ATC5', 'diagnozy', 'coverage_whs_all', 'whs_icz/dis13']].sort_values('SUKL').to_string(index=False)}"
        )
        print(
            f"Změna v počtu řádků je rovna {len(sukl_reg_est_new_new_prd_add_df)},\n"
            f"Část programu update_sukl_reg_est_by_new_prd byla úspěšně dokončena,\n"
            f"Dopočtový koš byl úspěšně aktualizován.")

    else:

        ######## Načtení centra db
        centra_df = pd.read_sql_query(
            "SELECT ATC as Whoatc5,ICZ,Nazev_ICZ FROM centra GROUP BY ATC,ICZ,Nazev_ICZ",
            conn)

        #Vytvořím množinu WHO_ATC5 skupin pouze tam, kde diagnozy = 'YES'
        Whoatc5_set = set(
            sukl_reg_est_new_new_prd_df.loc[
                sukl_reg_est_new_new_prd_df['diagnozy'] == 'YES',
                'WHO_ATC5'
            ]
        )

        print(f"Who_atc5 skupiny, které se nacházejí v New_new_prd a zároveň v Diagnózy: \n {Whoatc5_set}")

        # Filtrace centra_df jen na řádky, kde Whoatc5 je v množině diagnozy -> Whoatc5_set
        centra_df_filtered = centra_df[
            centra_df['Whoatc5'].isin(Whoatc5_set)
        ].copy()

        print(
            f"Výčet Centra_df_filtered, která jsou definovaná pro Whoatc5 v Diagnózy a zároveň jsou v new_new_prd:\n {centra_df_filtered}")

        # Funkce pro zjištění, zda existuje centra_filtered v Dopocty.db
        def table_exists(conn, table_name: str) -> bool:
            cur = conn.cursor()
            cur.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
                (table_name,)
            )
            return cur.fetchone() is not None

        table_name = 'centra_filtered'

        # Pokud centra_filtered exisutuje, smažu obsah
        if table_exists(conn, table_name):
            with conn:
                conn.execute(f"DELETE FROM {table_name}")

            # A nahraji data z centra_df_filetered
            centra_df_filtered.to_sql(
                name=table_name,
                con=conn,
                if_exists='append',
                index=False
            )
        else:
            # Pokud centra_filetered v Dopocty.db neexistuje, vytvořím jí a naplním
            centra_df_filtered.to_sql(
                name=table_name,
                con=conn,
                if_exists='replace',
                index=False
            )

        # Připojení k Oracle
        oracle_connection_string = (
            "oracle+oracledb://read:cteni@WOKSORA5065P:1521/?service_name=ceedata.production.imsglobal.com"
        )

        engine = create_engine(oracle_connection_string)

        # ičz_list ze centra_df_filtered
        icz_list = centra_df_filtered["ICZ"].dropna().unique().tolist()

        # Selekt z Cra_univers_dtm_cliets gk_Mstr + gk_mstr_supp
        sql = text("""
                    SELECT
                        id_nat,
                        gk_mstr,
                        gk_mstr_sup,
                        name || ' ' || city AS name
                    FROM DBO.CRA_UNIVERS_DTM_CLIENTS
                    WHERE type_cli in ('H','N','M')
                      AND id_nat IN :icz_list
                """).bindparams(bindparam("icz_list", expanding=True))

        Gkmstr_df_select = pd.DataFrame()

        with engine.connect() as conn:
            conn.exec_driver_sql("ALTER SESSION SET CURRENT_SCHEMA = DBO")
            Gkmstr_df_select = pd.read_sql(
                sql, conn,
                params={"icz_list": icz_list}
            )

        # Gk_Mstr_list (gk_Mstr + gk_mstr_sup) z Gkmstr_df_select
        Gk_mstr_list = pd.concat([
            Gkmstr_df_select['gk_mstr'],
            Gkmstr_df_select['gk_mstr_sup']
        ]).dropna().unique().tolist()

        print(f"Výčet gk_Mstr + gk_Mstr_supp (Gk_mstr_list):\n {Gk_mstr_list}")
        print(f"Počet gk_Mstr + gk_Mstr_supp (Gk_mstr_list):\n {len(Gk_mstr_list)}")

        # Selekt z Crm_file na Oracle
        sql = text("""
            SELECT
                n.WHO_ATC3,
                u.id_nat,
                u.gk_mstr,
                u.name,
                SUM(m.unit) AS UNITS
            FROM DBO.CRM_FILE m
            INNER JOIN DBO.CRM_PRDBRG p
                ON m.period = p.period
               AND m.gk_prod = p.gk_prod
            INNER JOIN DBO.CRA_NDF_DTM_PACKS n
                ON p.imscode = n.imscode
            INNER JOIN DBO.CRM_CLIBRG c
                ON m.period = c.period
               AND m.gk_cli = c.gk_cli
            INNER JOIN DBO.CRA_UNIVERS_DTM_CLIENTS u
                ON c.gk_mstr = u.gk_mstr
            WHERE m.gk_src NOT LIKE 'Z%'
              AND c.typecli_ch in ('H','N','M')
              AND m.period BETWEEN :start_period AND :end_period
              AND n.WHO_ATC3 IN :WHO_ATC3
              AND u.gk_mstr IN :Gk_mstr_list
            GROUP BY
                n.WHO_ATC3,
                u.id_nat,
                u.gk_mstr,
                u.name
        """).bindparams(bindparam("WHO_ATC3", expanding=True),bindparam("Gk_mstr_list", expanding=True))

        Whs_df_select = pd.DataFrame()

        with engine.connect() as conn:
            conn.exec_driver_sql("ALTER SESSION SET CURRENT_SCHEMA = DBO")
            Whs_df_select = pd.read_sql(
                sql, conn,
                params={"start_period": start_period, "end_period": end_period, "WHO_ATC3": WHO_ATC3, "Gk_mstr_list": Gk_mstr_list}
            )

        if Whs_df_select.empty:
            print("Crm_file vrátil 0 řádků pro ICZ definované v seznamu center, je třeba spočítat pevné váhy.")

            outlook = win32.Dispatch('Outlook.Application')
            mail = outlook.CreateItem(0)

            mail.To = 'martina.kukackova@iqvia.com'
            mail.Subject = "ALERT: Podklad z Crm_file pro dopočet nebyl nenalezen"
            mail.Body = (
                f"Crm_file vrátil 0 řádků pro ICZ definované v seznamu center pro nový produkt v Cz_sukl_reg_est_new, list new.\n"
                "Je třeba spočítat pevné váhy.\n"
                f"icz_list: {icz_list}\n"
                f"Who_ATC3: {WHO_ATC3}"
            )
            mail.Send()

            return

        sqlite_conn = sqlite3.connect("db/Dopocty.db")

        # Funkce pro zjištění, zda existuje Whs_select v Dopocty.db
        def sqlite_table_exists(sqlite_conn, table_name: str) -> bool:
            row = sqlite_conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                (table_name,)
            ).fetchone()
            return row is not None

        # table_name = 'Whs_df_select'
        table_name = 'Whs_select'

        # Pokud Whs_select existuje, vložím obsah Whs_df_select
        if sqlite_table_exists(sqlite_conn, table_name):
            with sqlite_conn:
                sqlite_conn.execute(f"DELETE FROM {table_name}")
            Whs_df_select.to_sql(
                name=table_name,
                con=sqlite_conn,
                if_exists='append',
                index=False
            )
        else:
            # Tabulka neexistuje → vytvoř a naplň
            Whs_df_select.to_sql(
                name=table_name,
                con=sqlite_conn,
                if_exists='replace',
                index=False
            )

        # součet units za všechny gk_mstr + gk_mstr_sup per WHO_ATC3
        units_map = (
            Whs_df_select
            .groupby("who_atc3")["units"]
            .sum()
        )

        # v Sukl_reg_est_new_new_prd_upd naplním sumu unit pro hledaná ICZ a WHOATC3 pouze pro záznamy s diagnozy = YES, zánamy s diagnozy = NO už jsou zpracované
        Sukl_reg_est_new_new_prd_upd = pd.read_sql(
            "SELECT * FROM sukl_reg_est_new_new_prd_upd",
            sqlite_conn
        )
        mask = Sukl_reg_est_new_new_prd_upd["diagnozy"] == "YES"

        Sukl_reg_est_new_new_prd_upd.loc[mask, "whs_icz"] = (
            Sukl_reg_est_new_new_prd_upd.loc[mask, "WHO_ATC3"]
            .map(units_map)
            .fillna(0)
        )

        Sukl_reg_est_new_new_prd_upd.to_sql(
            "Sukl_reg_est_new_new_prd_upd",
            sqlite_conn,
            if_exists="replace",
            index=False
        )

        # kontrola
        print(f"Počet řádků z Crm_file/Prdbrg/Univers pro Gk_mstr_list se sumou unit pro hledanou WHOATC3 (Whs_df_select): {len(Whs_df_select)}")
        print(f"Whs_df_select:\n {Whs_df_select}")

        # Selekt z Crm_sukl_dis na Oracle
        sql = text("""
            SELECT
                n.WHO_ATC3,
                SUM(m.UNIT) AS UNITS
            FROM DBO.CRM_SUKL_DIS m
            INNER JOIN DBO.CRA_NDF_DTM_PACKS n
                ON m.imscode = n.imscode
            WHERE m.type_cli_src in ('LEKARNA','LEKAR','OSOBA_POSKYTUJICI_ZDRAVOTNI_PECI','TRANSFUZNI_SLUZBA')
              AND m.period BETWEEN :start_period AND :end_period
              AND n.WHO_ATC3 IN :WHO_ATC3
            GROUP BY
                n.WHO_ATC3
        """).bindparams(bindparam("WHO_ATC3", expanding=True))

        # with oracle_engine.connect() as conn:
        with engine.connect() as conn:
            conn.exec_driver_sql("ALTER SESSION SET CURRENT_SCHEMA = DBO")
            Sukl_dis_df_select = pd.read_sql(
                sql, conn,
                params={"start_period": start_period, "end_period": end_period, "WHO_ATC3": WHO_ATC3}
            )

        sqlite_conn = sqlite3.connect("db/Dopocty.db")

        # Funkce pro zjištění, zda existuje Sukl_dis_select v Dopocty.db
        def sqlite_table_exists(sqlite_conn, table_name: str) -> bool:
            row = sqlite_conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                (table_name,)
            ).fetchone()
            return row is not None

        table_name = 'Sukl_dis_select'

        # Pokud Sukl_dis_select existuje, vložím obsha Sukl_dis_df_select
        if sqlite_table_exists(sqlite_conn, table_name):
            with sqlite_conn:
                sqlite_conn.execute(f"DELETE FROM {table_name}")
            Sukl_dis_df_select.to_sql(
                name=table_name,
                con=sqlite_conn,
                if_exists='append',
                index=False
            )
        else:
            # Tabulka neexistuje → vytvoř a naplň
            Sukl_dis_df_select.to_sql(
                name=table_name,
                con=sqlite_conn,
                if_exists='replace',
                index=False
            )

        # v sukl_reg_est_new_new_prd_df naplním pouze pro záznamy s diagnozy = YES, zánamy s diagnozy = NO už jsou zpracované
        Sukl_reg_est_new_new_prd_upd = pd.read_sql(
            "SELECT * FROM Sukl_reg_est_new_new_prd_upd",
            sqlite_conn
        )
        dis_map = Sukl_dis_df_select.set_index("who_atc3")["units"]
        mask = Sukl_reg_est_new_new_prd_upd["diagnozy"] == "YES"

        Sukl_reg_est_new_new_prd_upd.loc[mask, "dis13"] = (
            Sukl_reg_est_new_new_prd_upd.loc[mask, "WHO_ATC3"]
            .map(dis_map)
            .fillna(0)
        )

        Sukl_reg_est_new_new_prd_upd.to_sql(
            "Sukl_reg_est_new_new_prd_upd",
            sqlite_conn,
            if_exists="replace",
            index=False
        )

        # (volitelné) kontrola
        print(f"Počet řádků v Sukl_dis_select: {len(Sukl_dis_df_select)}")
        print(f"Obsah selektu z Crm_sukl_dis pro danou WHOATC3 a typy odběratelů (Sukl_dis_df_select):\n {Sukl_dis_df_select}")


        mask = (
                Sukl_reg_est_new_new_prd_upd["diagnozy"].astype(str).str.strip().eq("YES")
                & (pd.to_numeric(Sukl_reg_est_new_new_prd_upd["whs_icz"], errors="coerce") > 0)
                & (pd.to_numeric(Sukl_reg_est_new_new_prd_upd["dis13"], errors="coerce") > 0)
        )

        Sukl_reg_est_new_new_prd_upd.loc[mask, "whs_icz/dis13"] = (
                pd.to_numeric(
                    Sukl_reg_est_new_new_prd_upd.loc[mask, "whs_icz"],
                    errors="coerce"
                )
                /
                pd.to_numeric(
                    Sukl_reg_est_new_new_prd_upd.loc[mask, "dis13"],
                    errors="coerce"
                )
        )

        # teprve potom ukládání
        Sukl_reg_est_new_new_prd_upd.to_sql(
            "Sukl_reg_est_new_new_prd_upd",
            sqlite_conn,
            if_exists="replace",
            index=False
        )

        #######################################################
        # Výběr WHOATC5, které jsou obsaženy v seznamu diagnóz

        query = """
        SELECT *
        FROM Sukl_reg_est_new_new_prd_upd
        """

        Sukl_reg_est_new_new_prd_upd = pd.read_sql(query, sqlite_conn)

        Sukl_reg_est_new_new_prd_upd["whs_icz/dis13"] = pd.to_numeric(
            Sukl_reg_est_new_new_prd_upd["whs_icz/dis13"],
            errors="coerce"
        )

        diagnozy_yes_and_share_up_3_perc = Sukl_reg_est_new_new_prd_upd[
            (Sukl_reg_est_new_new_prd_upd["diagnozy"] == "YES") &
            (Sukl_reg_est_new_new_prd_upd["whs_icz/dis13"].fillna(0) >= 0.03)
            ].copy()

        print(f"Nové záznamy, jejichž WHOATC5 skupina je v seznamu diagnóz a pokrytí v sell-in datech je více než 3%:\n {diagnozy_yes_and_share_up_3_perc}")


        # pokud existuje alespoň jeden záznam s podílem > 0.03, pokračuj

        sukl_reg_est_new_new_prd_add_df = pd.DataFrame({
            "INACTIVE": np.nan,
            "GK_MSTR": np.nan,
            "CLI_SEG": np.nan,
            "ICZ": np.nan,
            "ICZ_NAME": np.nan,
            "SUKL": diagnozy_yes_and_share_up_3_perc["SUKL"],
            "SUKL_NAME": diagnozy_yes_and_share_up_3_perc["PACK"],
            "WHO_ATC": diagnozy_yes_and_share_up_3_perc["WHO_ATC3"],
            "PERIOD_FROM": np.nan,
            "PERIOD_TO": np.nan,
            "WEIGHT": np.nan,
            "NOTE": "AUTOVýčet center, dopočet podle WHO_ATC3",
            "REASON": np.nan,
            "ATC4": diagnozy_yes_and_share_up_3_perc["ATC4"],
            "LAUNCH": diagnozy_yes_and_share_up_3_perc["LAUNCH"],
            "TYPE": "REG_EST_TYPE3",
            "MNF": diagnozy_yes_and_share_up_3_perc["MNF"],
            "CORP": np.nan
        })

        print(
            f"Záznamy jejichž skupiny se vyskytují v seznamu diagnóz a jejich pokrytí v sell-in datech je větší než 3%:\n {sukl_reg_est_new_new_prd_add_df}")

        # Volání Whs_df_select prp merge se sukl_reg_est_new_new_prd_add_df
        Whs_df_select = pd.read_sql(
            "SELECT * FROM Whs_df_select",
            sqlite_conn
        )

        # Propojení přes WHO_ATC = who_atc3
        sukl_reg_est_new_new_prd_add_df = (
            sukl_reg_est_new_new_prd_add_df
            .merge(
                Whs_df_select[
                    ["who_atc3", "gk_mstr", "id_nat", "name"]
                ],
                left_on="WHO_ATC",
                right_on="who_atc3",
                how="inner"
            )
        )

        # Naplnění sloupců GK_MSTR, ICZ a ICZ_NAME
        sukl_reg_est_new_new_prd_add_df["GK_MSTR"] = (
            sukl_reg_est_new_new_prd_add_df["gk_mstr"]
        )

        sukl_reg_est_new_new_prd_add_df["ICZ"] = (
            sukl_reg_est_new_new_prd_add_df["id_nat"]
        )

        sukl_reg_est_new_new_prd_add_df["ICZ_NAME"] = (
            sukl_reg_est_new_new_prd_add_df["name"]
        )

        # Odstranění pomocných slupců
        sukl_reg_est_new_new_prd_add_df = (
            sukl_reg_est_new_new_prd_add_df.drop(
                columns=["who_atc3", "gk_mstr", "id_nat", "name"]
            )
        )

        # Seřazení df podle SUKL a ICZ
        sukl_reg_est_new_new_prd_add_df = (
            sukl_reg_est_new_new_prd_add_df
            .sort_values(by=["SUKL", "ICZ"])
            .reset_index(drop=True)
        )

        # Připojení k SQLite databázi
        conn = sqlite3.connect("db/Dopocty.db")
        sukl_reg_est = pd.read_sql(
            "SELECT * FROM sukl_reg_est",
            sqlite_conn
        )

        # přidání nových záznamů
        sukl_reg_est = pd.concat(
            [sukl_reg_est, sukl_reg_est_new_new_prd_add_df],
            ignore_index=True
        )

        sukl_reg_est_new_new_prd_add_df.to_sql(
            "sukl_reg_est",
            sqlite_conn,
            if_exists="append",
            index=False
        )

        print(len(diagnozy_yes_and_share_up_3_perc))
        print(len(sukl_reg_est_new_new_prd_add_df))

        diagnozy_yes_and_share_below_3_perc = Sukl_reg_est_new_new_prd_upd[
            (Sukl_reg_est_new_new_prd_upd["diagnozy"] == "YES") &
            (Sukl_reg_est_new_new_prd_upd["whs_icz/dis13"].fillna(0) < 0.03)
            ].copy()

        print(f"řádek 1408, diagnozy_yes_and_share_below_3_perc: {diagnozy_yes_and_share_below_3_perc}")

        print(f"Část programu update_sukl_reg_est_by_new_prd byla úspěšně dokončena, "
              f"změna v počtu řádků je rovna {len(sukl_reg_est_new_new_prd_add_df)}."
        )

        if diagnozy_yes_and_share_below_3_perc.empty:
            print("Dopočtový koš byl úspěšně aktualizován")
            sys.exit(0)

        else:
            print("V Crm_file není dostatečná reference pro dopočet, tj. whs_icz/dis13 < 0.03")
            print("Je třeba spočítat pevné váhy.")

        outlook = win32.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)

        mail.To = 'martina.kukackova@iqvia.com'
        mail.Subject = "ALERT: Podklad z Crm_file pro dopočet pomocí dynamicky spočtených vah nebyl nenalezen"
        mail.Body = (
            f"V Crm_file není dostatečná reference pro dopočet u záznamů, kde whs_icz/dis13 < 0.03\n"
            "Je třeba spočítat pevné váhy.\n"
            f"Produkt který nebyl dopočten má podíl whs_icz/dis13 < 0.03: {diagnozy_yes_and_share_below_3_perc}"
            f"Seznam center a jejich lékáren: {Whs_df_select}\n"
        )
        mail.Send()

def export_sukl_reg_est_to_excel():
    print("\n========================= Část 7: export sukl_reg_est do Excelu =========================")

    db_path = "db/Dopocty.db"
    output_file = os.path.join(path2, "cz_sukl_reg_est_UPD.xlsx")

    conn = sqlite3.connect(db_path)

    try:
        # Načtení celé tabulky
        sukl_reg_est_df = pd.read_sql_query(
            "SELECT * FROM sukl_reg_est",
            conn
        )

        # Export do Excelu
        with pd.ExcelWriter(
                output_file,
                engine="openpyxl"
        ) as writer:

            sukl_reg_est_df.to_excel(
                writer,
                sheet_name="REGIONAL_SPLITS",
                index=False
            )

        print(
            f"Soubor byl úspěšně vytvořen:\n"
            f"{output_file}\n"
            f"Počet exportovaných řádků: {len(sukl_reg_est_df)}"
        )

    finally:
        conn.close()

        print(f"Část programu update_sukl_reg_est_by_new_prd byla úspěšně dokončena")

def main():

 vytvor_db() # vytvoření db s aktuálními zdroji
 stazeni_open_zdroju() # stažení souborů ze stránek VZP
 nacti_xls_do_db()
 update_sukl_reg_est_by_same_prd()
 update_sukl_reg_est_by_same_who()
 update_sukl_reg_est_by_new_prd()
 export_sukl_reg_est_to_excel()

if __name__ == '__main__':
    main()

# Logování celého běhu
with open(log_file, "w", encoding="utf-8") as f:
 with redirect_stdout(f), redirect_stderr(f):
     print(f"Log spuštění Python skriptu ({datetime.now()}):")
     print("------------------------------------------------")
     main()
     print("------------------------------------------------")
     print(f"Skript dokončen ({datetime.now()})")

