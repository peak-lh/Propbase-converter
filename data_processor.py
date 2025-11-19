"""
Data processing module - extracts and processes Excel files for Probase import
Refactored from complete_mapping.py to be reusable in Streamlit app
"""

import pandas as pd
import re


# Column mapping dictionary - exactly as in complete_mapping.py
COLUMN_MAPPING = {
    'Eigentümer': 'Mandant Bezeichnung',
    'Liegenschafts-Bezeichnung': 'Liegenschaft Bezeichnung',
    'Bemerkung Liegenschaft': None,
    'Gebäude-Bezeichnung': 'Liegenschaft Bezeichnung',
    'Bemerkung Gebäude': None,
    'Vertragszusätze zum Gebäude': None,
    'Mikrolage-Rating': None,
    'EGID': 'Liegenschaft Gebaeudeideidg',
    'Baujahr': None,
    'Anzahl Geschosse(Gebäude)': None,
    'Gebäudefläche': None,
    'Volumen': None,
    'Bauart': None,
    'Strasse': 'Liegenschaft Strasse',  # Will extract street name without number
    'Hausnummer': 'Liegenschaft Strasse',  # Will extract street number only
    'PLZ': 'Liegenschaft Postleitzahl',
    'Ort': 'Liegenschaft Ort',
    'Objekt-Nummer': 'Wohnung Nummer Physisch',
    'Objekt-Name': 'Bezeichnung',
    'Kategorie': 'Objekttyp Bezeichnung',
    'Unterobjektart': None,
    'Fläche': None,
    'Raumhöhe': None,
    'Besonderheiten': None,
    'Zustand': None,
    'Zimmer': 'Zimmerzahl Anzahl',
    'Etage': 'Etage Nummer',
    'Anzahl Geschosse': None,
    'EWID': 'Wohnung Id Eidg',
    'aWN': None,
    'Erstbezugsdatum': None,
    'Verwaltungsart': None,
    'Lage': None,
    'Lagequalität': None,
    'Zugeordnete Nebenräume': None,
    'Mitbenutzung': None,
    'Spezielle Vereinbarung': None,
    'Letzte Bauliche Änderung': None,
    'Bemerkung(Objekt)': None,
    'OTO-ID': None,
    'Vertragsnummer Export-System': None,
    'Vertragsstart': 'Verhaeltnis Gueltigvon',
    'Vertragsende': 'Verhaeltnis Gueltig Bis',
    'Monatlicher Netto-Mietzins': 'Nettomiete',
    'Akonto monatlich': 'Akonti',
    'Pauschale zu Gunsten Liegenschaft 1(monatlich)': None,
    'Pauschale zu Gunsten Liegenschaft 2(monatlich)': None,
    'Pauschale zu Gunsten Liegenschaft 3(monatlich)': None,
    'Pauschale zu Gunsten Nebenkosten 1(monatlich)': 'Pauschalen',
    'Pauschale zu Gunsten Nebenkosten 2(monatlich)': None,
    'Pauschale zu Gunsten Nebenkosten 3(monatlich)': None,
    'Monatlicher Brutto-Mietzins': 'Brutto',
    'Netto-Mietzins m2 / Jahr': 'Netto Pro M2Und Jahr',
    'Fälligkeiten': None,
    'Vertragsart': None,
    'Referenzzins Datum': None,
    'Referenzzins Effektiv': 'Ref Zins Satz',
    'Referenzzins Möglich': 1.25,
    'Landesindex Basisjahr': 'Basis Jahr',
    'Landesindex Basisdatum': 'Kosten Steigerung',
    'Landesindex Teuerung': 'Land Index',
    'Kostensteigerung Typ': None,
    'Kostensteigerung Datum': 'Kosten Steigerung',
    'Kostensteigerung Prozent': 0.5,
    'Monatsmiete zahlbar bis': 1,
    'Kostensteigerung Datum möglich': None,
    'Landesindex Datum möglich': None,
    'Nutzungsart': 'Objekttyp Bezeichnung',
    'Vertragstyp': None,
    'Nebenkostenabrechnung': None,
    'Familienwohnung': None,
    'Zweitwohnsitz': None,
    'Bemerkung(Mietverhältnis)': None,
    'Mieter1 (Kontaktnummer)': 'Mieter Person Person Id',
    'Mieter2 (Kontaktnummer)': None,
    'Mieter3 (Kontaktnummer)': None,
    'Mieter4 (Kontaktnummer)': None,
    'Korrespondenzadresse (Kontaktnummer)': None,
    'Solidarhafter (Kontaktnummer)': None,
    'Untermieter (Kontaktnummer)': None,
    'Untermieter Start': None,
    'Untermieter Ende': None,
    'Mitbewohner Vorname': None,
    'Mitbewohner Nachname': None,
    'Mitbewohner Geburtsdatum': None,
    'Optiert': 'Komponentesatz Mwst Unterstellungart Zeichen',
    'Steuerbar': None,
    'Vertragszusätze': None,
    'Kautionstyp': None,
    'Kautionsinstitut': None,
    'Clearing-Nummer': None,
    'Policennummer/Bankkonto': None,
    'PLZ(bei Kautionsversicherung)': None,
    'Ort(bei Kautionsversicherung)': None,
    'Strasse(bei Kautionsversicherung)': None,
    'Hausnummer(bei Kautionsversicherung)': None,
    'Kautionshöhe': None,
    'Kaution Zu zahlen bis': None,
    'Kaution bezahlt am': None,
    'Kaution ausbezahlt': None,
    'Kaution Bezahlter Betrag': None,
    'Rückerstattet am': None,
    'Kaution Rückerstattungshöhe': None,
    'Zertifikat erhalten am(bei Kautionsversicherung)': None,
    'Versicherter Betrag(bei Kautionsversicherung)': None,
    'Gültig ab(bei Bankgaranite)': None,
    'Gültig bis(bei Bankgaranite)': None,
    'Garantierter Betrag(bei Bankgaranite)': None,
    'Kaution Bemerkung': None,
    'Kündigungsfrist (Monate)(Mieter)': None,
    'Frühstes Kündigungs-Datum (Mieter)': None,
    'Kündigungstermine (Ende Monat)(Mieter)': None,
    'Kündigungsfrist (Monate)(Vermieter)': None,
    'Frühstes Kündigungs-Datum (Vermieter)': None,
    'Kündigungstermine (Ende Monat)(Vermieter)': None,
}


def extract_street_name(address):
    """Extract street name without house number"""
    if pd.isna(address) or address == '':
        return None
    address_str = str(address).strip()
    # Remove trailing numbers and spaces
    match = re.match(r'^(.+?)\s*\d+.*$', address_str)
    if match:
        return match.group(1).strip()
    return address_str


def extract_house_number(address):
    """Extract house number from address"""
    if pd.isna(address) or address == '':
        return None
    address_str = str(address).strip()
    # Extract numbers at the end (possibly with letters like 18a)
    match = re.search(r'\d+[a-zA-Z]?$', address_str)
    if match:
        return match.group(0)
    return None


def map_faelligkeit(periode_value):
    """Map Sollstellung Periode to Fälligkeiten (due dates)"""
    if pd.isna(periode_value):
        return None
    
    # Convert to integer if possible
    try:
        periode = int(float(periode_value))
    except (ValueError, TypeError):
        return None
    
    # Mapping based on the document specifications
    if periode == 1:
        # Monthly - all 12 months
        return "Jan, Feb, Mrz, Apr, Mai, Jun, Jul, Aug, Sep, Okt, Nov, Dez"
    elif periode == 4:
        # Quarterly - every 3 months
        return "Mrz, Jun, Sep, Dez"
    elif periode == 12:
        # Yearly - once per year
        return "Dez"
    else:
        return None


def map_optiert(mwst_value):
    """Map Komponentesatz Mwst Unterstellungart Zeichen to Optiert (+/None)"""
    if pd.isna(mwst_value) or mwst_value == '':
        return None
    
    # Convert to string and lowercase for case-insensitive matching
    value = str(mwst_value).strip().lower()
    
    # Map "Ja" to "+"
    if value == 'ja':
        return '+'
    # Map "Nein" to None (empty)
    elif value == 'nein':
        return None
    else:
        # If it's not Ja or Nein, return None
        return None


def map_kostensteigerung_typ(land_index_value):
    """Map Land Index to Kostensteigerung Typ - if value exists, return 'Index', otherwise None"""
    if pd.isna(land_index_value) or land_index_value == '':
        return None
    # If there's any value, return the string "Index"
    return 'Index'


def map_kategorie(objekttyp_value):
    """Map Objekttyp Bezeichnung to standardized Kategorie categories"""
    if pd.isna(objekttyp_value) or objekttyp_value == '':
        return None
    
    # Convert to string and lowercase for case-insensitive matching
    value = str(objekttyp_value).strip().lower()
    
    # Agrar category
    agrar_types = ['farm', 'alpwirtschaft', 'landwirtschaftsbetrieb', 'landwirtschaft']
    if any(t in value for t in agrar_types):
        return 'Agrar'
    
    # Garten category
    if 'schrebergarten' in value:
        return 'Garten'
    
    # Gastronomie category
    gastronomie_types = ['hotel', 'restaurant', 'café', 'bar', 'club', 'disco', 'casino', 
                         'kino', 'theater', 'squash', 'badminton', 'tennishalle', 
                         'tennisplatz', 'sportplatz', 'campingplatz', 'freibad', 
                         'hallenbad', 'golfplatz', 'motel', 'pub']
    if any(t in value for t in gastronomie_types):
        return 'Gastronomie'
    
    # Gewerblich category
    gewerblich_types = ['büro', 'ladenfläche', 'laden', 'werbefläche', 'gewerbe', 'lagerraum', 
                        'praxis', 'kiosk', 'gärtnerei', 'tankstelle', 'autowerkstatt', 
                        'käserei', 'metzgerei', 'bäckerei', 'coiffeursalon', 'shoppingcenter', 
                        'fabrik', 'industrieobjekt', 'arkade', 'atelier', 'wohn- und geschäftshaus',
                        'geschäftshaus', 'bücherei', 'krankenhaus', 'labor', 'minigolfplatz', 
                        'pflegeheim', 'reithalle', 'sanatorium', 'werkstatt', 'partyraum', 
                        'sauna', 'solarium', 'schreinerei', 'altersheim', 'heim', 'schaufenster', 
                        'parkhaus', 'parkfläche', 'automat', 'telefon', 'funk', 'antenne', 
                        'radio', 'fernseh', 'tiefabfläch', 'schule', 'schulungsraum', 'kindergarten']
    if any(t in value for t in gewerblich_types):
        return 'Gewerblich'
    
    # Grundstück category
    grundstueck_types = ['bauland', 'agrarland', 'gewerbeland', 'industrieland']
    if any(t in value for t in grundstueck_types):
        return 'Grundstück'
    
    # Haus category
    haus_types = ['rustico', 'chalet', 'stöckli', 'schloss', 'höhlen', 'erdhaus', 
                  'mehrfamilienhaus', 'bauernhaus', 'villa', 'terrassenhaus', 
                  'doppeleinfamilienhaus', 'reihenhaus', 'einfamilienhaus']
    if any(t in value for t in haus_types):
        return 'Haus'
    
    # Nebenräume category
    if 'hobbyraum' in value or 'estrich' in value or 'keller' in value:
        return 'Nebenräume'
    
    # Parkplatz category
    parkplatz_types = ['abstellplatz', 'unterstand', 'einzelgarage', 'doppelgarage', 
                       'einstellplatz', 'boot hallenplatz', 'boot stegplatz', 
                       'moto aussenplatz', 'stallboxe', 'boot bojenplatz', 'garage', 'parkplatz']
    if any(t in value for t in parkplatz_types):
        return 'Parkplatz'
    
    # Wohnung category
    wohnung_types = ['wohnung', 'maisonette', 'duplex', 'attikawohnung', 'dachwohnung', 
                     'studio', 'zimmer', 'möbliertes wohnobjekt', 'terrasse', 
                     'einliegerwohnung', 'loft', 'mansarde']
    if any(t in value for t in wohnung_types):
        return 'Wohnung'
    
    # If no match found, return the original value
    return objekttyp_value


def map_nutzungsart(objekttyp_value):
    """Map Objekttyp Bezeichnung to standardized Nutzungsart categories"""
    if pd.isna(objekttyp_value) or objekttyp_value == '':
        return None
    
    # Convert to string and lowercase for case-insensitive matching
    value = str(objekttyp_value).strip().lower()
    
    # Wohnung category
    wohnung_types = ['wohnung', 'maisonette', 'duplex', 'attikawohnung', 'dachwohnung', 
                     'studio', 'zimmer', 'möbliertes wohnobjekt', 'terrasse', 
                     'einliegerwohnung', 'loft', 'mansarde']
    if any(t in value for t in wohnung_types):
        return 'Wohnung'
    
    # Lager category
    if 'lagerraum' in value or 'lager' in value:
        return 'Lager'
    
    # Ferien-/Zweitwohnung category
    if 'ferien' in value or 'zweitwohnung' in value:
        return 'Ferien-/Zweitwohnung'
    
    # gastronomisc­he Nutzung category
    gastronomie_types = ['hotel', 'restaurant', 'café', 'bar', 'club', 'disco', 'casino', 
                         'kino', 'theater', 'squash', 'badminton', 'tennishalle', 
                         'tennisplatz', 'sportplatz', 'campingplatz', 'freibad', 
                         'hallenbad', 'golfplatz', 'motel', 'pub']
    if any(t in value for t in gastronomie_types):
        return 'gastronomisc­he Nutzung'
    
    # industrielle Nutzung category
    if 'fabrik' in value or 'industrieobjekt' in value or 'industrie' in value:
        return 'industrielle Nutzung'
    
    # Investition, im Umbau category
    if 'investition' in value or 'umbau' in value:
        return 'Investition, im Umbau'
    
    # Büro category (check before kommerzielle Nutzung since Büro is more specific)
    if value == 'büro':
        return 'Büro'
    
    # kommerzielle Nutzung category
    kommerzielle_types = ['gewerbe', 'praxis', 'kiosk', 'gärtnerei', 'tankstelle', 
                          'autowerkstatt', 'käserei', 'metzgerei', 'bäckerei', 
                          'coiffeursalon', 'shoppingcenter', 'arkade', 'atelier', 
                          'wohn- und geschäftshaus', 'bücherei', 'krankenhaus', 'labor', 
                          'minigolfplatz', 'pflegeheim', 'reithalle', 'sanatorium', 
                          'werkstatt', 'partyraum', 'sauna', 'solarium', 'schreinerei', 
                          'altersheim', 'geschäftshaus', 'heim', 'parkhaus', 'parkfläche', 
                          'automat', 'tiefabfläch', 'schule', 'schulungsraum', 'kindergarten']
    if 'büro' in value or any(t in value for t in kommerzielle_types):
        return 'kommerzielle Nutzung'
    
    # landwirtschaftlicher Betrieb category
    if 'landwirtschaft' in value:
        return 'landwirtschaftlicher Betrieb'
    
    # Laden category
    if 'laden' in value or 'ladenfläche' in value:
        return 'Laden'
    
    # Werbefläche category
    if 'werbefläche' in value or 'schaufenster' in value:
        return 'Werbefläche'
    
    # Funkantenne category
    if 'telefon' in value or 'funk' in value or 'antenne' in value or 'radio' in value or 'fernseh' in value:
        return 'Funkantenne'
    
    # Nebenräume category
    if 'hobbyraum' in value or 'estrich' in value or 'keller' in value:
        return 'Nebenräume'
    
    # Parken category
    parken_types = ['abstellplatz', 'unterstand', 'einzelgarage', 'doppelgarage', 
                    'einstellplatz', 'boot hallenplatz', 'boot stegplatz', 
                    'moto aussenplatz', 'stallboxe', 'boot bojenplatz', 'garage', 'parkplatz']
    if any(t in value for t in parken_types):
        # Check if it's fremdvermietet
        if 'fremdvermietet' in value:
            return 'Parken fremdvermietet'
        return 'Parken'
    
    # If no match found, return the original value
    return objekttyp_value


def process_files(mieterspiegel_df, personenliste_df, komponenten_df):
    """
    Main processing function that joins and maps the three Excel files.
    
    Args:
        mieterspiegel_df: DataFrame from Mieterspiegel.xlsx
        personenliste_df: DataFrame from Personenliste.xlsx
        komponenten_df: DataFrame from Komponenten.xlsx
    
    Returns:
        tuple: (mapped_result_df, suggested_filename)
            - mapped_result_df: Final mapped DataFrame ready for export
            - suggested_filename: Suggested filename based on street name
    """
    
    # Step 1: Filter Komponenten to avoid duplicates
    if 'Komponente Definition' in komponenten_df.columns:
        komponenten_filtered = komponenten_df[komponenten_df['Komponente Definition'] == 'Nettomiete'].copy()
    else:
        komponenten_filtered = komponenten_df.copy()
    
    # Step 2: Perform joins
    # Join 1: Mieterspiegel with Personenliste
    result = pd.merge(
        mieterspiegel_df,
        personenliste_df,
        left_on='Mieter Person Person Id',
        right_on='Id',
        how='left',
        suffixes=('_mieterspiegel', '_personenliste')
    )
    
    # Join 2: Result with filtered Komponenten
    result = pd.merge(
        result,
        komponenten_filtered,
        left_on='Id_mieterspiegel',
        right_on='Objekt Id',
        how='left',
        suffixes=('', '_komponenten')
    )
    
    # Debug: Print available columns to help identify missing mappings
    print("\n=== DEBUG: Available columns in merged result ===")
    print("Columns containing 'Mandant':", [col for col in result.columns if 'Mandant' in col or 'mandant' in col.lower()])
    print("Columns containing 'Eigentümer' or 'Eigentuemer':", [col for col in result.columns if 'Eigentümer' in col or 'eigentuemer' in col.lower() or 'Eigentümer' in col])
    print("Total rows in result:", len(result))
    if 'Mandant Bezeichnung' in result.columns:
        print("Mandant Bezeichnung - Non-null count:", result['Mandant Bezeichnung'].notna().sum())
        print("Mandant Bezeichnung - Sample values:", result['Mandant Bezeichnung'].dropna().unique()[:5])
    print("=== END DEBUG ===\n")
    
    # Step 3: Apply column mapping
    mapped_result = pd.DataFrame()
    
    for target_col, source_col in COLUMN_MAPPING.items():
        # Check if source_col is a constant value (number) or a column name (string)
        if source_col is not None and isinstance(source_col, str) and source_col in result.columns:
            # It's a column name - map from source data
            # Special handling for Strasse and Hausnummer
            if target_col == 'Strasse' and source_col == 'Liegenschaft Strasse':
                mapped_result[target_col] = result[source_col].apply(extract_street_name)
            elif target_col == 'Hausnummer' and source_col == 'Liegenschaft Strasse':
                mapped_result[target_col] = result[source_col].apply(extract_house_number)
            else:
                mapped_result[target_col] = result[source_col]
        elif source_col is not None and not isinstance(source_col, str):
            # It's a constant value (number, boolean, etc.) - set directly
            mapped_result[target_col] = source_col
        else:
            # It's None - leave empty
            mapped_result[target_col] = None
    
    # Special handling for Eigentümer - forward fill missing values
    # If some rows have the owner name and others don't, propagate it to all rows
    if 'Eigentümer' in mapped_result.columns:
        # Get the first non-null value
        first_eigentuemer = mapped_result['Eigentümer'].dropna().iloc[0] if len(mapped_result['Eigentümer'].dropna()) > 0 else None
        if first_eigentuemer is not None:
            # Fill all null values with the first non-null owner name
            mapped_result['Eigentümer'] = mapped_result['Eigentümer'].fillna(first_eigentuemer)
            print(f"INFO: Filled missing Eigentümer values with: {first_eigentuemer}")
    
    # Special handling for Fälligkeiten - transform from Sollstellung Periode
    if 'Sollstellung Periode' in result.columns:
        mapped_result['Fälligkeiten'] = result['Sollstellung Periode'].apply(map_faelligkeit)
    
    # Special handling for Kategorie - transform from Objekttyp Bezeichnung
    if 'Kategorie' in mapped_result.columns and 'Objekttyp Bezeichnung' in result.columns:
        mapped_result['Kategorie'] = result['Objekttyp Bezeichnung'].apply(map_kategorie)
    
    # Special handling for Nutzungsart - transform from Objekttyp Bezeichnung
    if 'Nutzungsart' in mapped_result.columns and 'Objekttyp Bezeichnung' in result.columns:
        mapped_result['Nutzungsart'] = result['Objekttyp Bezeichnung'].apply(map_nutzungsart)
    
    # Special handling for Optiert - transform from Komponentesatz Mwst Unterstellungart Zeichen
    if 'Optiert' in mapped_result.columns and 'Komponentesatz Mwst Unterstellungart Zeichen' in result.columns:
        mapped_result['Optiert'] = result['Komponentesatz Mwst Unterstellungart Zeichen'].apply(map_optiert)
    
    # Special handling for Kostensteigerung Typ - if Land Index has value, set to "Index"
    if 'Kostensteigerung Typ' in mapped_result.columns and 'Land Index' in result.columns:
        mapped_result['Kostensteigerung Typ'] = result['Land Index'].apply(map_kostensteigerung_typ)
    
    # Step 4: Generate suggested filename
    street_name = None
    if 'Liegenschafts-Bezeichnung' in mapped_result.columns:
        for value in mapped_result['Liegenschafts-Bezeichnung']:
            if pd.notna(value) and value != '':
                street_name = str(value).strip()
                break
    
    if street_name:
        clean_street_name = street_name.replace(' ', '_').replace('/', '_').replace('\\', '_').replace('.', '')
        clean_street_name = ''.join(c for c in clean_street_name if c.isalnum() or c == '_')
        suggested_filename = f'Probase_import_{clean_street_name}.xlsx'
    else:
        suggested_filename = 'Probase_import_UNKNOWN.xlsx'
    
    return mapped_result, suggested_filename

