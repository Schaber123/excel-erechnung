# Excel eRechnung Tool V1.8.2

**XRechnung & ZUGFeRD direkt aus Excel erstellen — offline, ohne ERP-Wechsel, mit KoSIT-Validierung.**

🌐 **Website & Download:** [techit-consulting.de/excel-erechnung.html](https://www.techit-consulting.de/excel-erechnung.html)

---

## Was ist das?

Das **Excel eRechnung Tool** ist ein Desktop-Konverter für Windows und macOS, der bestehende Excel-Rechnungsvorlagen in gesetzeskonforme **XRechnungen (XML nach EN 16931)** und **ZUGFeRD-PDFs** umwandelt — vollständig offline, ohne Cloud, ohne monatliche Kosten.

Ideal für Freelancer, Handwerksbetriebe und KMU, die Excel behalten möchten und trotzdem die **eRechnungspflicht ab 2025** erfüllen müssen.

---

## Neu in Version 1.8.2

- **Textzeilen als Zusatztext per Haken:** Zeilen in der Positionstabelle nur mit Text (ohne Menge, Preis und Betrag) lassen sich unter Einstellungen › Mapping mit einem Haken als Zusatztext an die Position darüber hängen (BT-127), statt als eigene Position zu 0 € zu erscheinen. Bisher ging das nur über einen Eintrag in der Mapping-Datei.
- Neue Anleitung V1.8.2; Musterrechnung und Mapping bleiben V1.8

Bestehende Vorlagen und Einstellungen funktionieren weiter.

### Früher: Version 1.8.1

- **Neue Steuerarten aus der Excel-Datei:** innergemeinschaftliche Lieferung (EU) und Ausfuhr in Drittländer – mit Prüfung der Pflichtangaben (USt-IdNr. und Land des Kunden, Leistungsdatum, eigene USt-IdNr.)
- **GLN der Leistungsstelle** (BT-71) als neues Mapping-Feld, mit Prüfziffer-Kontrolle
- **Briefpapier optional auch unter dem PDF aus Excel** (Schalter je Firma unter Einstellungen › Ausgabe, Standard aus)
- **Archiv-Ordner frei wählbar** (leer = wie bisher `<Ausgabe>/Archiv`)
- Neue Anleitung V1.8.1; Musterrechnung und Mapping bleiben V1.8

### Früher: Version 1.8

- **Steuerart je Rechnung aus der Excel-Datei**: Normalsatz, § 13b, § 25a (Differenzbesteuerung) oder § 19 – per Schalter im Mapping; die feste Einstellung bleibt möglich
- **Anzeigename je Firma** zur Unterscheidung in der Firmenauswahl; bei gleichen Namen ist jetzt auch das zweite Profil wählbar
- Mehrere Profile mit derselben USt-IdNr. zählen als **eine** Firma der Lizenz
- **Rückfrage bei fehlendem Liefer-/Leistungsdatum** (über 250 € brutto)
- Verständliche Meldung, wenn als Ausgabe-Ordner eine Datei eingetragen ist
- Neue Anleitung, Musterrechnung V1.8 mit passender Mapping-Datei

### Früher: Version 1.7

- Versand als Entwurf in **Outlook** (Windows und Mac), **Thunderbird** oder **Apple Mail** (Mac) — senden von Hand
- **Microsoft 365** (Entwurf oder direkter Versand) mit der eigenen App-Registrierung des Kunden
- Kopie im **Gesendet-Ordner** (IMAP) und Blindkopie (BCC) an das eigene Postfach
- **Gemeinsamer Speicherort** für mehrere Benutzer (Netzlaufwerk, Terminalserver, Nextcloud); die Lizenz bleibt rechnerspezifisch
- **Nur prüfen**, **Rechnungsausgangsbuch** mit Warnung vor doppelter Rechnungsnummer, IBAN-Prüfung
- Support-Paket mit bereinigtem Protokoll; unter Windows wird Excel nur noch einmal gestartet

### Früher: Version 1.6

- Positions- und Gesamtrabatte, gemischte Umsatzsteuersätze, Gutschriften, Abschlags- und Schlussrechnungen
- Optionaler Leistungszeitraum, abweichende Lieferanschrift, bearbeitbarer Verkäuferkontakt, erweiterte Mengeneinheiten
- Verbesserter PDF-Export einzelner Rechnungsblätter

## Features

- ✅ **XRechnung (XML)** nach EN 16931 / UBL erstellen
- ✅ **ZUGFeRD-PDF** (hybrides Format mit eingebettetem XML) erstellen
- ✅ **KoSIT-Validator integriert** — automatische Normprüfung vor dem Versand
- ✅ **Excel Add-in** für direkten Export aus der Tabelle (VBA-Modul)
- ✅ **Eigene Excel-Vorlage** weiterverwenden — konfigurierbares Mapping, einmalig einrichten
- ✅ **Vollständig offline** — keine Daten verlassen den PC, keine Cloud-Abhängigkeit
- ✅ **Mehrere Firmen** in einer Installation — je Firma eigene Stammdaten und eigene Excel-Vorlage
- ✅ **Versand per Outlook, Thunderbird, Apple Mail oder Microsoft 365** — als Entwurf oder direkt
- ✅ **Windows 10/11 + macOS** — keine Python-Installation nötig

---

## So funktioniert es

```
1. Excel ausfüllen   →   Rechnungsdaten in Ihre gewohnte Vorlage eintragen
2. Exportieren       →   Auf "eRechnung erstellen" klicken — KoSIT-Validierung läuft automatisch
3. Versenden         →   XRechnung-XML + ZUGFeRD-PDF liegen im Ausgabeordner
```

---

## Download

| Datei | Beschreibung |
|---|---|
| `ExcelRechnung_Setup_v1.8.2.exe` | Windows Installer (Setup) |
| `ExcelRechnung_v1.8.2.dmg` | macOS App |
| `Musterrechnung_V1.8.xlsx` | Excel-Vorlage für V1.8 |
| `excel_mapping_Musterrechnung_V1.8.yaml` | Passende Feldzuordnung zur Musterrechnung |
| `ExcelRechnung.bas` | Excel Add-in (VBA-Modul, manuelle Installation) |
| `Installationsanleitung_ExcelRechnung_V1.8.2.pdf` | Schritt-für-Schritt Anleitung |

👉 [Alle Downloads auf der Release-Seite](../../releases/latest)

---

## Preise

| Plan | Firmen | Preis | Rechnungen | Besonderheit |
|---|---|---|---|---|
| **Kostenlos** | 1 | 0 € | 5 / Monat | XRechnung + ZUGFeRD, KoSIT-Validierung, PDF mit Wasserzeichen |
| **Standard** | 1 | 129 € / Jahr | Unbegrenzt | Ohne Wasserzeichen, E-Mail-Support, Updates für 1 Jahr |
| **Lifetime** | 1 | 249 € einmalig | Unbegrenzt | Lifetime-Updates, E-Mail-Support, kein Abo |
| **Mehrfirmen** | bis 3 | 179 € / Jahr oder 349 € einmalig | Unbegrenzt | Firmen-Umschalter, je Firma eigene Vorlage |
| **Büro** | unbegrenzt | 299 € / Jahr oder 599 € einmalig | Unbegrenzt | Für Buchhaltungsbüros und Dienstleister |

Alle Preise zzgl. MwSt. → [Jetzt kaufen](https://www.techit-consulting.de/excel-erechnung.html#pricing)

---

## Systemanforderungen

- **Windows:** Windows 10 oder Windows 11 (64-bit)
- **macOS:** macOS 12 Monterey oder neuer
- **Microsoft Excel:** für das VBA Add-in (optional)
- **Internetverbindung:** nicht erforderlich

---

## FAQ

**Funktioniert das Tool mit meiner bestehenden Excel-Vorlage?**  
Ja. Das Mapping wird einmalig eingerichtet, danach läuft alles automatisch.

**Kann ich Rechnungen für mehrere Firmen erstellen?**  
Ja. Standard und Lifetime gelten für 1 Firma, Mehrfirmen für bis zu 3 und Büro für unbegrenzt viele Firmen. Gezählt wird der Rechnungsabsender (USt-IdNr.).

**Ist die erzeugte XRechnung normkonform?**  
Ja. Jede Rechnung wird automatisch durch den offiziellen KoSIT-Validator geprüft.

**Brauche ich eine Internetverbindung?**  
Nein. Alles läuft vollständig offline auf Ihrem PC.

**Was passiert nach Ablauf der Standard-Lizenz?**  
Sie können weiterhin 5 Rechnungen/Monat kostenlos erstellen.

---

## Hersteller

**Tech-IT Consulting — Markus Gehring**  
🌐 [techit-consulting.de](https://www.techit-consulting.de)  
📧 info@techit-consulting.de

---

*Dieses Repository enthält keine Quelltexte. Der Quellcode ist proprietär. Die Installer und Beispieldateien stehen unter der [Lizenzvereinbarung auf der Produktseite](https://www.techit-consulting.de/excel-erechnung.html).*
