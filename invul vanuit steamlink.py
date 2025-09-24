import streamlit as st
from docx import Document
from io import BytesIO
import os
from datetime import datetime

st.set_page_config(page_title="Word Template Generator", layout="centered")
st.title("Word Template Generator - Testversie")

# --- Inputvelden ---
st.header("Voer gegevens in")

voornaam = st.text_input("Voornaam")
achternaam = st.text_input("Achternaam")
woonplaats = st.text_input("Woonplaats")
datum = st.text_input("Datum (bijv. 24-09-2025)")
werkplek = st.text_input("Werkplek")

st.markdown("""
**Template placeholders:**  
{voornaam}, {achternaam}, {woonplaats}, {datum}, {werkplek}
""")

# --- Template bestand ---
template_path = "template.docx"  # Zorg dat dit bestand in dezelfde map staat

# --- Functie om placeholders te vervangen ---
def replace_placeholders(doc, replacements):
    # Vervang in paragrafen
    for paragraph in doc.paragraphs:
        for key, value in replacements.items():
            if key in paragraph.text:
                paragraph.text = paragraph.text.replace(key, value)
    # Vervang in tabellen
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, value in replacements.items():
                    if key in cell.text:
                        cell.text = cell.text.replace(key, value)
    return doc

# --- Genereren knop ---
if st.button("Genereer Word-document"):
    if not os.path.exists(template_path):
        st.error(f"Template '{template_path}' niet gevonden! Zorg dat het in dezelfde map staat als dit script.")
    else:
        # Laad template
        doc = Document(template_path)

        # Vervangingsdictionary
        replacements = {
            "[voornaam]": voornaam or "",
            "[achternaam]": achternaam or "",
            "[woonplaats]": woonplaats or "",
            "[datum]": datum or datetime.now().strftime("%d-%m-%Y"),
            "[werkplek]": werkplek or ""
        }

        # Plaatsvervanging uitvoeren
        doc = replace_placeholders(doc, replacements)

        # Bestandsnaam genereren
        safe_naam = (voornaam + "_" + achternaam).replace(" ", "_") or "document"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{safe_naam}_{timestamp}.docx"

        # Opslaan in geheugen
        buffer = BytesIO()
        doc.save(buffer)
        buffer.seek(0)

        # Download button
        st.download_button(
            label="Download Word-document",
            data=buffer,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

        st.success(f"✅ Word-document '{filename}' klaar om te downloaden!")