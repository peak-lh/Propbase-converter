"""
Streamlit App zur Verarbeitung von Excel-Dateien und Generierung von Probase Import-Dateien
"""

import streamlit as st
import pandas as pd
from io import BytesIO
from data_processor import process_files

# Seitenkonfiguration
st.set_page_config(
    page_title="Probase Datenprozessor",
    page_icon="📊",
    layout="centered"
)

st.title("📊 Probase Datenprozessor")
st.markdown("Laden Sie Ihre Excel-Dateien hoch, um eine Probase Import-Datei zu generieren")

# Datei-Uploader
st.header("Dateien hochladen")

col1, col2, col3 = st.columns(3)

with col1:
    mieterspiegel_file = st.file_uploader(
        "Mieterspiegel.xlsx",
        type=['xlsx'],
        help="Laden Sie die Mieterspiegel Excel-Datei hoch"
    )

with col2:
    personenliste_file = st.file_uploader(
        "Personenliste.xlsx",
        type=['xlsx'],
        help="Laden Sie die Personenliste Excel-Datei hoch"
    )

with col3:
    komponenten_file = st.file_uploader(
        "Komponenten.xlsx",
        type=['xlsx'],
        help="Laden Sie die Komponenten Excel-Datei hoch"
    )

# Verarbeitungs-Button
st.markdown("---")

if st.button("🚀 Dateien verarbeiten", type="primary", use_container_width=True):
    # Prüfen, ob alle Dateien hochgeladen wurden
    if not mieterspiegel_file or not personenliste_file or not komponenten_file:
        st.error("❌ Bitte laden Sie alle drei Excel-Dateien hoch, bevor Sie die Verarbeitung starten.")
    else:
        try:
            with st.spinner("Dateien werden verarbeitet... Dies kann einen Moment dauern."):
                # Excel-Dateien in DataFrames laden
                mieterspiegel_df = pd.read_excel(mieterspiegel_file, engine='openpyxl')
                personenliste_df = pd.read_excel(personenliste_file, engine='openpyxl')
                komponenten_df = pd.read_excel(komponenten_file, engine='openpyxl')
                
                # Dateien verarbeiten
                mapped_result, suggested_filename = process_files(
                    mieterspiegel_df,
                    personenliste_df,
                    komponenten_df
                )
                
                # Ergebnisse im Session State speichern
                st.session_state['processed_data'] = mapped_result
                st.session_state['filename'] = suggested_filename
                st.session_state['processing_complete'] = True
                
                st.success(f"✅ Verarbeitung abgeschlossen! {len(mapped_result)} Zeilen generiert.")
                
        except Exception as e:
            st.error(f"❌ Fehler bei der Verarbeitung der Dateien: {str(e)}")
            st.session_state['processing_complete'] = False

# Download-Bereich
if st.session_state.get('processing_complete', False):
    st.markdown("---")
    st.header("Ergebnis herunterladen")
    
    # Excel-Datei im Speicher generieren
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        st.session_state['processed_data'].to_excel(writer, index=False, sheet_name='Sheet1')
    
    output.seek(0)
    
    # Download-Button
    filename = st.session_state.get('filename', 'Probase_import.xlsx')
    st.download_button(
        label="📥 Probase Import-Datei herunterladen",
        data=output,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
    
    st.info(f"💡 Die Datei wird gespeichert als: **{filename}**")

