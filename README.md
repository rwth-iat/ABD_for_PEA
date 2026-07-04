# As-Built-Dokumentation (ABD) einer modularen Anlage / PEA

## PEA Parser

Ein Python-Tool zur automatisierten Erfassung, Strukturierung und Versionierung der technischen Dokumentation einer **Process Equipment Assembly (PEA)** nach dem **MTP-Standard** (Module Type Package, VDI/VDE/NAMUR 2658).

---

## Übersicht

Eine PEA ist eine modulare Prozessanlage, die über eine standardisierte MTP-Schnittstelle in übergeordnete Leitsysteme **(Process Orchestration Layer, POL)** eingebunden wird. Dieser Parser liest die MTP-Informationen einer PEA aus einer AML-Datei, deren elektrische bzw. PLT-Dokumentation aus Excel-Dateien sowie das R&I-Fließbild aus einer DEXPI/ProteusXML-Datei ein, fügt alle Quellen zu einem einheitlichen Datenmodell zusammen und verwaltet Änderungen automatisch über ein Versionierungssystem.

---

## Datenquellen

| Datei | Format | Inhalt |
|---|---|---|
| `*_manifest.aml` | AutomationML (`.aml`) | MTP-Informationen: OPC UA-Server, Instanzen, Services, Prozeduren, HMI-Layouts |
| `*_Komponenten.xlsx` | Excel | Elektrische Komponenten (Hauptschalter, Schutzschalter, Netzteile, Buskoppler, Relais, Sicherungen, Busklemmen, Feldgeräte) |
| `*_Feldgeräte.xlsx` | Excel | Feldgeräte (Sensoren, Aktoren, Motoren) mit Prozess- und Signaldaten |
| `*_Busklemmen_Kanäle.xlsx` | Excel | Busklemmen mit ihren Signalkanälen |
| `*_Klemmenplan.xlsx` | Excel | Klemmenplan mit vollständiger Verdrahtung |
| `*_RI` | DEXPI/Proteus-XML 4.1.1 (ohne Endung) | R&I-Fließbild: Equipment (inkl. Hierarchie & grafischer Linien), Nozzles, Instrumentierung (ILF/PIF), Rohrleitungstopologie, Tag-Namen |

Die Excel-Parser lesen die Spalten **kopfzeilenbasiert** - Spalten können in den Dateien verschoben oder ergänzt werden, ohne dass der Code angepasst werden muss.

---

## Datenmodell (`peamodel.py`, `mtpmodel.py`, `dexpimodel.py`)

Das Datenmodell ist dreischichtig aufgebaut. Die MTP-Klassen liegen in `mtpmodel.py`, die DEXPI-Klassen in `dexpimodel.py`. Alle drei Quellen werden als **direkte Felder** im zentralen `Pea`-Objekt (`peamodel.py`) zusammengeführt - DEXPI also genauso wie MTP und Excel, ohne separates Teilmodell-Objekt:

**MTP-Schicht** (aus AML, befüllt durch `mtpparser.py`)
- `Instance` - OPC UA-Datenpunkt mit Grenzwerten, Einheit und Parameterstruktur
- `Service`, `Procedure` - Services und Prozeduren der PEA
- `HMI`, `VisualObject`, `Pipe`, `Line`, `Junction`, `Source`, `Sink`, `Port` - HMI-Topologie

**Excel-Schicht** (aus Excel, befüllt durch `excelparser.py`)
- `Component` - Basisklasse für alle elektrischen Komponenten (TAG, Typ, Hersteller, Artikelnummer, Eingangsspannung)
  - `MainSwitch` - Hauptschalter (Modell, Polzahl, Schutzart IP)
  - `CircuitBreaker` - Schutzschalter (Modell, Gerätetyp, Polzahl)
  - `PowerSupply` - Netzteil (Eingangs- und Ausgangsspannung)
  - `BusCoupler` - Buskoppler (Modell, Ausgangs­spannung, Einschalt- und Überlaststrom)
  - `Fuse` - Sicherung (zugehöriges Relais, Ziel)
  - `Relay` - Relais (Funktion, zugehörige Sicherung, Ziel)
  - `BusTerminal` - Busklemme (Modell, Steckplatz, Kanaltyp, und `Channel`-Liste)
  - `FieldDevice` - Feldgerät (Funktion, Gerätetyp, Modell, Signalart, Messbereich, Prozessdruck, Prozessanschluss, Stromaufnahme, Leistung)
  - `Terminal` - Klemme (Gruppe, Eingang/Ausgang, Leiterfarben)
- `Channel` - Kanal einer Busklemme (Kanal-Nr./Port, Ziel-TAG, Protokoll, Leiterfarbe, Signal, Anschlussklemme, Funktion)
- `VoltageInfo` - Strukturierte Spannungsangabe (Wert, Einheit, Phase, Nennstrom)
- `ComponentType` - Enum der unterstützten Komponententypen
- `ChannelType` - Enum der Busklemmen-Kanaltypen (DI, DO, AI, AO)

**R&I-Schicht** (aus DEXPI, befüllt durch `dexpiparser.py`, Klassen in `dexpimodel.py`)

Die DEXPI-Daten liegen - wie MTP und Excel - als **direkte Felder** in der `Pea` (`plantInfo`, `drawing`, `equipments`, `ilfs`, `pifs`, `pnSystems`, `pnSegments`). Ein separates `Dexpi`-Objekt gibt es nicht. Die zugehörigen Klassen aus `dexpimodel.py`:
- `Equipment` / `Nozzle` - Apparate und Stutzen. Equipment trägt zusätzlich grafische `Line`-Elemente, eine Liste enthaltener `subEquipments` (Dekomposition) und einen `parentId`-Verweis
- `Line` - grafisches `<Line>`-Element (Koordinaten + Darstellung) aus Equipment/Nozzle
- `ILF` / `PIF` - Messkreise und MSR-Funktionen
- `PNSystem` / `PNSegment` - Rohrleitungssysteme und ihre Teilstrecken

- `Pea` - Wurzelobjekt, enthält alle Instanzen, Services, Prozeduren, HMIs, Komponenten sowie die DEXPI-Felder (`plantInfo`, `drawing`, `equipments`, `ilfs`, `pifs`, `pnSystems`, `pnSegments`)

---

## Versionierung

Bei jedem Lauf vergleicht der Parser die **SHA-256-Prüfsummen** aller Eingabedateien (MTP, DEXPI und Excel) mit dem letzten gespeicherten Stand. Bei Änderungen wird automatisch eine neue Version nach **Semantic Versioning** erstellt:

| Releasetyp | Auslöser |
|---|---|
| `major` | Mehr als 10 neue oder gelöschte Komponenten (Schwellenwert konfigurierbar in `peaparser.py`) oder Änderung ausschließlich an der MTP- bzw. DEXPI-Datei|
| `minor` | Neue oder gelöschte Komponenten (bis zu 10) |
| `patch` | Ausschließlich geänderte Attribute bestehender Komponenten |

Jede Version wird als JSON-Snapshot und AASX-Datei gespeichert. Parallel werden zwei Dateien gepflegt:

```
{Arbeitsverzeichnis}/
|-- {PEA-Name}_versions/
│   |-- pea_v1.0.0.json
│   |-- pea_v1.0.0.aasx
│   |-- pea_v1.0.1.json
│   |-- pea_v1.0.1.aasx
│   |__ ...
|-- metadata.json        <- aktuelle Version, Datum, Prüfsummen
|__ history.json         <- vollständige Änderungshistorie
```

Das Änderungs-Tracking (`trackChanges()`) vergleicht Komponenten auf Attributebene und protokolliert `NEW`, `CHANGED` und `DELETED`-Einträge, auch auf Kanalebene für Busklemmen.

---

## AAS-Exporter (`aas_exporter.py`)

Der AAS-Exporter konvertiert ein gepartes `Pea`-Objekt in eine standardkonforme **Verwaltungsschale (Asset Administration Shell, AAS)** nach dem AAS-Metamodell V3 und exportiert sie als `.aasx`-Paket. Die erzeugte Datei kann direkt im [AAS Manager](https://github.com/rwth-iat/aas_manager) geöffnet werden.

Der Export wird automatisch bei jeder neuen Version ausgelöst - es ist kein manueller Aufruf nötig. Das DEXPI-Submodell wird dabei aus den DEXPI-Feldern der `Pea` erzeugt.

Die AAS wird in **fünf Submodelle** aufgeteilt, die jeweils einem IDTA-Standard entsprechen:

| Submodell | IDTA-Standard | Inhalt |
|---|---|---|
| `Nameplate` | IDTA 02006-3-0-1 | Digitales Typenschild der PEA (Hersteller, Bezeichnung, Version) |
| `ModuleTypePackage` | IDTA 02001-1-0 | Eingebettete `.aml`-MTP-Datei + `MTPReferences` (Verknüpfung MTP-Instanzen <-> Feldgeräte) |
| `ProcessEquipmentAssembly` | IDTA 02001-1-0 | OPC UA-Server-URL, Services, Prozeduren, Sensoren/Aktuatoren |
| `TechnicalData` | IDTA 02003-1-2 | Alle elektrischen Komponenten gruppiert nach Typ in `MainSection`-Elementen |
| `Dexpi` | IDTA 02012-1-0 | Eingebettete ProteusXML-Datei, Plant-Metadaten, Equipment/Instrumentierung, `MappingDirectory` (Tag-Verknüpfung DEXPI <-> Feldgeräte) |

**Eigene semanticIds für PEA-spezifische Elemente:** Für die Elemente im `ProcessEquipmentAssembly`-Submodell ohne etablierte IDTA-/ECLASS-Semantik (Services, Prozeduren, Parameter, Sensoren/Aktoren samt ihrer Container) vergibt der Exporter stabile, eigene `GLOBAL_REFERENCE`-semanticIds nach dem Schema `urn:pea:<name>:<art>[:<element>]`. Die Basis `urn:pea:<name>` wird aus `pea.name` abgeleitet (z. B. `urn:pea:hc10`), sodass das Schema auch für HC20/HC30 stimmt:

- **Container:** `urn:pea:hc10:services`, `:procedures`, `:parameters`, `:sensorsactuators`
- **Service / Prozedur:** `urn:pea:hc10:service:stirring`, `urn:pea:hc10:procedure:heat`
- **Parameter / Sensor-Aktor:** `urn:pea:hc10:parameter:temperature`, `urn:pea:hc10:sensoractuator:tempsensor`

Eigene URNs sind hier zulässig, da kein passendes Standardkonzept existiert. Wo eine etablierte Konzept-IRI verfügbar ist, sollte diese bevorzugt werden.

---

## Installation

```bash
pip install openpyxl defusedxml basyx-python-sdk
```

---

## Verwendung

```python
from peaparser import PeaParser

parser = PeaParser("Artefakte") # Tatsächliches Arbeitsverzeichnis mit den Eingabedateien
pea = parser.parse()

print(pea) # Zusammenfassung der PEA

if parser.hasChanges():
    changes = parser.trackChanges()
    parser.createVersion(releaseType="minor", message="Neue Feldgeräte hinzugefügt")
    # -> Erzeugt automatisch pea_v*.json und pea_v*.aasx

parser.printVersionHistory()
```

Die Konfiguration der Dateinamen erfolgt über die Konstanten am Anfang von `peaparser.py`:

```python
TESTMTP   = 'HC10_manifest_new.aml'
TESTDEXPI = 'HC10_2026-03-31_RI'
TESTDOC1  = 'HC10_Komponenten.xlsx'
TESTDOC2  = 'HC10_Feldgeräte.xlsx'
TESTDOC3  = 'HC10_Busklemmen_Kanäle.xlsx'
TESTDOC4  = 'HC10_Klemmenplan.xlsx'
```

Die drei Quell-Parser lassen sich auch einzeln als Skript ausführen (jeweils mit `-s` für JSON-Export und `-n` zum Ausblenden der Zusammenfassung):

```bash
python mtpparser.py   <Pfad zur MTP-Datei>
python dexpiparser.py <Pfad zur DEXPI-Datei>
python excelparser.py <Pfad zum Ordner mit den vier Excel-Dateien>
```

---

## Projektstruktur

```
...
|-- Artefakte/                        Verzeichnis mit allen PEA-Datenquellen und Versionen
|   |-- HC10_2026-03-31_RI            R&I-Fließbild der PEA
|   |-- HC10_manifest_new.aml         MTP-Datei der PEA
|   |-- HC10_Komponenten.xlsx         Excel: Elektrische Komponenten
|   |-- HC10_Feldgeräte.xlsx          Excel: Feldgeräte
|   |-- HC10_Busklemmen_Kanäle.xlsx   Excel: Busklemmen und Kanäle
|   |-- HC10_Klemmenplan.xlsx         Excel: Klemmenplan
|   |-- {PEA-Name}_versions/          Versionierte JSON- und AASX-Snapshots
|   |-- metadata.json                 Aktuelle Version und SHA-256-Prüfsummen
|   |__ history.json                  Vollständige Änderungshistorie
|-- peamodel.py                       Zentrales Datenmodell (Pea, Komponenten. Es hält MTP- und DEXPI-Teilmodell)
|-- mtpmodel.py                       MTP-spezifische Datenklassen (Instance, Service, Procedure, etc.)
|-- dexpimodel.py                     DEXPI-spezifische Datenklassen (Dexpi, Equipment, Nozzle, Line, ILF, PIF, ...)
|-- peaparser.py                      Orchestrator: ruft die Parser auf, Versionierung, Haupteinstiegspunkt
|-- excelparser.py                    Parser für die vier Excel-Dateien (eigenständig per CLI)
|-- mtpparser.py                      Parser für AML-Dateien (MTP, auch eigenständig per CLI)
|-- dexpiparser.py                    Parser für DEXPI/Proteus-XML-Dateien (R&I-Fließbild, auch eigenständig per CLI)
|-- aas_exporter.py                   AAS-Exporter (Pea -> AASX, 5 IDTA-Submodelle)
|-- unit_map.py                       Mapping: numerische Einheitenkennungen <-> Einheitenstrings (MTP)
|__ README.md
```

---

## Kontext

Dieses Tool entstand im Rahmen einer Masterarbeit am [RWTH Aachen / Lehrstuhl für Informations- und Automatisierungssysteme für die Prozess- und Werkstofftechnik (IAT)](https://www.iat.rwth-aachen.de).

Entwickler: [Yves Kalak](mailto:yves.kalak@yahoo.de)  
Betreuer: [Benedikt Schmetz](mailto:b.schmetz@iat.rwth-aachen.de)