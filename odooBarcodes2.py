import tkinter as tk
from tkinter import filedialog, scrolledtext
import pandas as pd
import barcode
from barcode.writer import ImageWriter
from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import sys
import subprocess

# Funktion zur Installation fehlender Abhängigkeiten
def install_missing_dependencies(package_name):
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", package_name])
        return True
    except subprocess.CalledProcessError:
        return False

# Überprüfung und Installation der Abhängigkeiten
required_packages = {
    'pandas': 'pandas',
    'openpyxl': 'openpyxl',
    'python-barcode': 'python-barcode',
    'python-docx': 'python-docx',
    'Pillow': 'Pillow'
}

for module_name, package_name in required_packages.items():
    try:
        __import__(module_name.replace('-', '_'))
    except ImportError:
        print(f"Installiere {package_name}...")
        if install_missing_dependencies(package_name):
            print(f"{package_name} erfolgreich installiert.")
        else:
            print(f"Fehler beim Installieren von {package_name}.")

class BarcodeGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Barcode Generator für Avery 3490")
        self.root.geometry("600x400")

        self.excel_file = None

        # GUI Elemente
        self.label = tk.Label(root, text="Barcode Generator für Avery 3490 Etiketten", font=("Arial", 14))
        self.label.pack(pady=10)

        # Button für Dateiauswahl
        self.btn_select_file = tk.Button(root, text="Excel-Datei auswählen", command=self.select_file,
                                         bg="#4CAF50", fg="white", font=("Arial", 12), width=20)
        self.btn_select_file.pack(pady=10)

        # Label für ausgewählte Datei
        self.file_label = tk.Label(root, text="Keine Datei ausgewählt", fg="gray")
        self.file_label.pack(pady=5)

        # Button für Barcode-Generierung
        self.btn_generate = tk.Button(root, text="Barcodes generieren", command=self.generate_barcodes,
                                      bg="#2196F3", fg="white", font=("Arial", 12), width=20)
        self.btn_generate.pack(pady=10)

        # Konsolenausgabe für Fehlermeldungen
        self.console_label = tk.Label(root, text="Konsolenausgabe:", font=("Arial", 10))
        self.console_label.pack(pady=5)

        self.console = scrolledtext.ScrolledText(root, width=70, height=10, wrap=tk.WORD)
        self.console.pack(pady=10)

    def log_message(self, message):
        """Schreibt eine Nachricht in die Konsole"""
        self.console.insert(tk.END, message + "\n")
        self.console.see(tk.END)
        self.root.update()

    def select_file(self):
        """Öffnet einen Dateidialog zur Auswahl einer Excel-Datei"""
        self.excel_file = filedialog.askopenfilename(
            title="Excel-Datei auswählen",
            filetypes=[("Excel-Dateien", "*.xlsx *.xls"), ("Alle Dateien", "*.*")]
        )

        if self.excel_file:
            self.file_label.config(text=f"Ausgewählt: {os.path.basename(self.excel_file)}", fg="green")
            self.log_message(f"Datei ausgewählt: {self.excel_file}")
        else:
            self.file_label.config(text="Keine Datei ausgewählt", fg="gray")

    def generate_barcodes(self):
        """Generiert Barcodes aus der Excel-Datei und erstellt ein DOCX-Dokument"""
        if not self.excel_file:
            self.log_message("FEHLER: Bitte zuerst eine Excel-Datei auswählen!")
            return

        try:
            self.log_message("Starte Barcode-Generierung...")

            # Excel-Datei einlesen
            self.log_message("Lese Excel-Datei ein...")
            df = pd.read_excel(self.excel_file, dtype=str)

            if len(df.shape) < 2:
                self.log_message("FEHLER: Excel-Datei muss mindestens 2 Spalten haben!")
                return

            # Zweite Spalte auslesen (Index 1) und bereinigen
            self.log_message("Verarbeite Daten aus Spalte 2...")
            barcode_data = []

            for idx, value in enumerate(df.iloc[:, 1]):
                if pd.isna(value) or value == '' or str(value).strip() == '':
                    self.log_message(f"Zeile {idx+1}: Überspringe leere Zelle")
                    continue

                try:
                    clean_value = str(value).strip()
                    clean_value = ''.join(c for c in clean_value if c.isalnum() or c in ['-', '_'])

                    if clean_value:
                        barcode_data.append(clean_value)
                        self.log_message(f"Zeile {idx+1}: Wert '{clean_value}' hinzugefügt")
                    else:
                        self.log_message(f"Zeile {idx+1}: Wert konnte nicht verarbeitet werden")
                except Exception as e:
                    self.log_message(f"Zeile {idx+1}: FEHLER beim Verarbeiten - {str(e)}")
                    continue

            if not barcode_data:
                self.log_message("FEHLER: Keine gültigen Daten in Spalte 2 gefunden!")
                return

            self.log_message(f"Gefunden: {len(barcode_data)} gültige Einträge")

            # Barcodes generieren
            self.log_message("Generiere Barcodes...")
            barcode_images = []
            temp_dir = "temp_barcodes"

            if not os.path.exists(temp_dir):
                os.makedirs(temp_dir)

            CODE39 = barcode.get_barcode_class('code39')

            for idx, data in enumerate(barcode_data):
                try:
                    code39 = CODE39(data, writer=ImageWriter(), add_checksum=False)
                    filename = os.path.join(temp_dir, f'barcode_{idx}')
                    code39.save(filename)
                    barcode_images.append((filename + '.png', data))
                    self.log_message(f"Barcode {idx+1}/{len(barcode_data)} erstellt: {data}")
                except Exception as e:
                    self.log_message(f"FEHLER bei Barcode {data}: {str(e)}")

            if not barcode_images:
                self.log_message("FEHLER: Keine Barcodes konnten erstellt werden!")
                return

            # DOCX-Dokument erstellen
            self.log_message("Erstelle DOCX-Dokument...")
            doc = Document()

            # Seitenränder setzen
            sections = doc.sections
            for section in sections:
                section.top_margin = Mm(4)
                section.bottom_margin = Mm(4)
                section.left_margin = Mm(3)
                section.right_margin = Mm(3)

                # Optional: Seitengröße explizit auf A4 setzen
                section.page_height = Mm(297)   # A4 Höhe
                section.page_width = Mm(210)    # A4 Breite

            # Tabelle erstellen: 8 Zeilen x 3 Spalten
            rows_per_page = 8
            cols_per_page = 3
            labels_per_page = rows_per_page * cols_per_page

            # Etikettengröße: 70mm x 36mm
            label_width = Mm(70)
            label_height = Mm(36)

            # Barcodes in Tabellen einfügen
            for page_start in range(0, len(barcode_images), labels_per_page):
                table = doc.add_table(rows=rows_per_page, cols=cols_per_page)
                table.style = 'Table Grid'

                for row_idx in range(rows_per_page):
                    # Setze die Zeilenhöhe
                    row = table.rows[row_idx]
                    tr = row._tr
                    trPr = tr.get_or_add_trPr()
                    trHeight = OxmlElement('w:trHeight')
                    trHeight.set(qn('w:val'), str(int(label_height.twips)))
                    trHeight.set(qn('w:hRule'), 'exact')
                    trPr.append(trHeight)

                    for col_idx in range(cols_per_page):
                        barcode_idx = page_start + (row_idx * cols_per_page) + col_idx

                        if barcode_idx < len(barcode_images):
                            cell = table.rows[row_idx].cells[col_idx]

                            # Setze die Zellenbreite
                            cell.width = label_width

                            # Vertikale Zentrierung der Zelle
                            tc = cell._element
                            tcPr = tc.get_or_add_tcPr()
                            tcVAlign = OxmlElement('w:vAlign')
                            tcVAlign.set(qn('w:val'), 'center')
                            tcPr.append(tcVAlign)

                            # Lösche alle existierenden Paragraphen
                            for paragraph in cell.paragraphs:
                                p = paragraph._element
                                p.getparent().remove(p)

                            # Füge Barcode-Bild hinzu
                            barcode_path, serial_number = barcode_images[barcode_idx]

                            # Paragraph für Barcode
                            p_barcode = cell.add_paragraph()
                            p_barcode.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_barcode.space_before = Pt(0)
                            p_barcode.space_after = Pt(2)

                            run_barcode = p_barcode.add_run()
                            run_barcode.add_picture(barcode_path, width=Mm(60))

                            # Paragraph für Text (Seriennummer)
                            p_text = cell.add_paragraph()
                            p_text.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_text.space_before = Pt(0)
                            p_text.space_after = Pt(0)

                            run_text = p_text.add_run(serial_number)
                            run_text.font.size = Pt(10)
                            run_text.font.name = 'Arial'

                # Seitenumbruch nach jeder Seite (außer der letzten)
                if page_start + labels_per_page < len(barcode_images):
                    doc.add_page_break()

            # Dokument speichern
            output_file = "barcodes_avery3490.docx"
            doc.save(output_file)
            self.log_message(f"ERFOLG! Dokument gespeichert: {output_file}")
            self.log_message(f"Insgesamt {len(barcode_images)} Barcodes erstellt.")

            # Temporäre Dateien löschen
            self.log_message("Räume temporäre Dateien auf...")
            for img_path, _ in barcode_images:
                try:
                    os.remove(img_path)
                except:
                    pass
            try:
                os.rmdir(temp_dir)
            except:
                pass

            self.log_message("Fertig!")

        except Exception as e:
            self.log_message(f"FEHLER: {str(e)}")
            import traceback
            self.log_message(traceback.format_exc())

# Hauptprogramm
if __name__ == "__main__":
    root = tk.Tk()
    app = BarcodeGeneratorApp(root)
    root.mainloop()
