# Probase Datenprozessor - Streamlit App

Eine einfache Web-Anwendung zur Verarbeitung von Excel-Dateien und Generierung von Probase Import-Dateien.

## Funktionen

- Hochladen von drei Excel-Dateien (Mieterspiegel, Personenliste, Komponenten)
- Automatisches Verknüpfen und Zuordnen von Daten
- Herunterladen der verarbeiteten Probase Import-Datei
- Saubere, einfache Benutzeroberfläche

## Installation

### Für lokales Testen

**Ja, Sie müssen Streamlit zuerst installieren, wenn Sie lokal testen möchten!**

**Wichtig:** Unter macOS müssen Sie eine virtuelle Umgebung verwenden (bereits für Sie erstellt).

1. Stellen Sie sicher, dass Python 3.8+ installiert ist

2. Aktivieren Sie die virtuelle Umgebung:
   ```bash
   source venv/bin/activate
   ```
   (Unter Windows: `venv\Scripts\activate`)

3. Abhängigkeiten installieren:
   ```bash
   pip install -r requirements.txt
   ```

4. App starten:
   ```bash
   streamlit run streamlit_app.py
   ```

5. Wenn Sie fertig sind, deaktivieren Sie die virtuelle Umgebung:
   ```bash
   deactivate
   ```

Die App öffnet sich in Ihrem Browser unter `http://localhost:8501`

**Hinweis:** Der `venv` Ordner ist bereits erstellt. Falls Sie ihn neu erstellen müssen:
```bash
python3 -m venv venv
```

### Für Streamlit Community Cloud Deployment

**Sie müssen Streamlit NICHT lokal installieren für das Deployment!**

Streamlit Cloud installiert automatisch alle Abhängigkeiten aus `requirements.txt` beim Deployment.

## Deployment auf Streamlit Community Cloud

1. Pushen Sie diesen Ordner in ein GitHub Repository
2. Gehen Sie zu [share.streamlit.io](https://share.streamlit.io)
3. Melden Sie sich mit Ihrem GitHub-Konto an
4. Klicken Sie auf "New app"
5. Wählen Sie Ihr Repository und Branch aus
6. Setzen Sie den Hauptdatei-Pfad auf: `streamlit_app.py`
7. Klicken Sie auf "Deploy"

Das war's! Streamlit Cloud übernimmt die gesamte Installation automatisch.

## Dateistruktur

```
probase-streamlit/
├── streamlit_app.py      # Haupt-Streamlit-Anwendung
├── data_processor.py    # Datenverarbeitungslogik
├── requirements.txt     # Python-Abhängigkeiten
└── README.md            # Diese Datei
```

## Verwendung

1. Laden Sie die drei erforderlichen Excel-Dateien hoch:
   - Mieterspiegel.xlsx
   - Personenliste.xlsx
   - Komponenten.xlsx

2. Klicken Sie auf "Dateien verarbeiten"

3. Laden Sie die generierte Probase Import-Datei herunter

## Anforderungen

- Python 3.8+
- pandas
- openpyxl
- streamlit

Alle Abhängigkeiten sind in `requirements.txt` aufgeführt.

