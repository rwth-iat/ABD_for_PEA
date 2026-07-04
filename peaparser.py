"""
peaparser.py
===============
    Parser zur automatisierten Erfassung, Strukturierung und Versionierung der technischen Dokumentation einer Process Equipment Assembly (PEA).
    
    Datenquellen
    ------------
    - AML-Datei (.aml, AutomationML):
        MTP-Informationen der Anlage: OPC-UA Serveradresse, Instanzen, Services, Prozeduren und HMI-Layouts.
    - Excel-Dateien:
        - HC10_Komponenten.xlsx             Elektrische Komponenten (Schutzschalter, Netzteile, Relais, Sicherungen, etc.)
        - HC10_Feldgeräte.xlsx              Feldgeräte (Sensoren, Aktuatoren, Motoren)
        - HC10_Busklemmen_Kanäle.xlsx       Busklemmen mit Signalkanälen
        - HC10_Klemmenplan.xlsx             Klemmenplan und Verdrahtung
    - DEXPI-Datei(.xml, ProteusXML):
        Aspekte der Anlagenplanung: Rohrleitungstopologie und deren grafische Darstellung, die Instrumentierungsstruktur sowie die Tag-Namen    

    Versionierung
    -------------
    Bei jedem Lauf werden die SHA-256-Prüfsummen der Eingabedateien mit dem letzten gespeicherten Stand verglichen. 
    Bei Änderungen wird automatisch eine neue Version nach Semantic Versioning (Major / Minor / Patch) erstellt und 
    als JSON-Snapshot unter {PEA-Name}_versions/pea_v{Version}.json gespeichert. 
    Metadaten und Versionshistorie werden in metadata.json bzw. history.json abgelegt.
    """

from dexpiparser import parseDexpi as parseDexpiFile
from dexpimodel import Dexpi
from mtpparser import parseMtp as parseMtpFile, getSummary as mtpGetSummary
from excelparser import ExcelParser, getSummary as excelGetSummary
from aas_exporter import AasExporter
from peamodel import *
from pathlib import Path
import hashlib
import shutil
import json


# Statische Variablen
# TESTDEXPI = '2026-03-31HC20_RI'
# TESTMTP = '2025-11-18-Zenon_HC10_MTP_V3.0.0.mtp'
TESTDEXPI = 'HC10_2026-03-31_RI'
TESTMTP = 'HC10_manifest_new.aml'
TESTDOC1 = 'HC10_Komponenten.xlsx'
TESTDOC2 = 'HC10_Feldgeräte.xlsx'
TESTDOC3 = 'HC10_Busklemmen_Kanäle.xlsx'
TESTDOC4 = 'HC10_Klemmenplan.xlsx'
TERMINAL_WIDTH = 65 # shutil.get_terminal_size().columns



# ──────────────────────────────────────────────────────────────────────────
# DEXPI-Verknüpfung
# ──────────────────────────────────────────────────────────────────────────
def normalizeTag(text: str) -> str:
    """TAG fürs Matching normalisieren: Leerzeichen, Bindestriche, Unterstriche entfernen, Kleinbuchstaben"""
    return text.replace(" ", "").replace("-", "").replace("_", "").lower()

def applyDexpiToPea(dexpi: Dexpi, pea) -> None:
    """
    Verknüpft DEXPI-Messkreise (ILF) und Equipment mit bestehenden PEA-Objekten.

    Matching-Strategie:
        1. Feldgeräte (ComponentType.FELDGERAET): TAG normalisiert mit ILF.tag abgleichen
        2. MTP-Instanzen (pea.instances): name normalisiert mit Equipment.tag abgleichen 
        Bei Treffer: DEXPI-Attribute in fielddevice.dexpiInfo schreiben.

    Args:
        dexpi:  Geparste Dexpi-Instanz
        pea:    Pea-Objekt aus peamodel.py
    """
    fieldDevices = pea.getComponentsByType(ComponentType.FELDGERAET)

    # Messkreise -> Feldgeräte
    loopIndex = {normalizeTag(loop.tagName): loop for loop in dexpi.ilfs}

    for fd in fieldDevices:
        normTag = normalizeTag(getattr(fd, "tag", ""))
        if normTag in loopIndex:
            loop = loopIndex[normTag]
            # Neue Attribute am Feldgerät setzen
            if not fd.function:
                fd.function = loop.attributes.get("Komplette Funktion")
            if not getattr(fd, "persistentId", None):
                fd.persistentId = loop.attributes.get("SystemUID")
            if not getattr(fd, "fullName", None):
                fd.fullName = loop.attributes.get("FullName")
            if not getattr(fd, "pifIds", None):
                fd.pifIds = loop.pifIds

    # Equipment -> PEA-Instanzen verknüpfen (Tag-basiertes Matching über pea.instances)
    eqIndex = {normalizeTag(e.tagName): e for e in dexpi.equipments}
    for inst in getattr(pea, "instances", []):
        normTag = normalizeTag(getattr(inst, "name", ""))
        if normTag in eqIndex:
            eq = eqIndex[normTag]
            if not hasattr(inst, "dexpiInfo"):
                inst.dexpiInfo = {}
            inst.dexpiInfo.update({
                "componentClass": eq.componentClass,
                "classUri": eq.classUri,
                "componentName": eq.componentName,
                "componentType": eq.componentType,
                "status": eq.status,
                "position": eq.position,
                "connections": eq.connections,
                "nozzles": eq.nozzles,
                "attributes": eq.attributes
            })

class PeaParser:
    """Die technische Dokumentation einer PEA erfassen und versionieren"""
    def __init__(self, basepath: str):
        self.basepath = Path(basepath) # Artefakte
        self.pea = Pea() # PEA, dessen Daten geparst werden sollen
        self.peaDir: Path = None # Verzeichnis, in dem alle versions der PEA gespeichert werden
        self.dexpi = None # Wird für getFullSummarry() aufbewahrt

        self.metadataFile = self.basepath / "metadata.json"
        self.historyFile = self.basepath / "history.json"
        self.metadata = self.loadMetadata() # Metadaten laden
        self.history = self.loadHistory() # Versionshistorie laden
        self.fileHashes: Dict[str, str] = {} # Cache für SHA-256-Prüfsummen
        self.excelFiles = {
            'components': globals().get('TESTDOC1'),
            'fielddevices': globals().get('TESTDOC2'),  
            'busterminals': globals().get('TESTDOC3'),
            'terminals': globals().get('TESTDOC4')
        }
        self.otherFiles = {
            'mtp': globals().get('TESTMTP'),
            'dexpi': globals().get('TESTDEXPI')
        }

    def parse(self) -> Pea:
        """Hauptmethode zum Parsen aller Dateien"""
        self.validateInputs()                      
        self.parseMtp() # MTP-Informationen
        ExcelParser(self.basepath, self.excelFiles).parse(self.pea) # Elektrische Excel-Dokumentation
        self.parseDexpi() # R&I-Fließbild

        self.peaDir = self.basepath / f"{self.pea.name}_versions"
        self.peaDir.mkdir(exist_ok=True)
        
        return self.pea

    def getFullSummary(self) -> str:
        """Gesamtuebersicht: fasst die getSummary() aller Parser-Module zusammen.

        Ruft die bestehenden Einzel-Zusammenfassungen auf (keine doppelte
        Zaehllogik) und verbindet sie zu einem Block:
          - mtpparser.getSummary(pea)    MTP/AML-Elemente
          - excelparser.getSummary(pea)  elektrische Komponenten (Excel)
          - Dexpi.getSummary()           DEXPI-Elemente (falls geparst)
        """
        parts = [
            mtpGetSummary(self.pea),
            excelGetSummary(self.pea),
        ]
        if self.dexpi is not None:
            parts.append(self.dexpi.getSummary())
        return "\n\n".join(parts)

    def validateInputs(self) -> None:
        """Arbeitsordner und erwartete Eingabedateien prüfen.

        Abbruch mit einer klaren Meldung, wenn:
            - der Ordner gar nicht existiert,
            - eine Konstante nicht gesetzt ist (auskommentiert/undefiniert) oder
            - eine als Konstante gesetzte Datei im Ordner nicht gefunden wird
            (Tippfehler im Dateinamen oder falscher Ordner)

        Raises:
            FileNotFoundError: bei fehlendem Ordner, nicht gesetzter Konstante oder nicht gefundener Datei
        """
        if not self.basepath.exists() or not self.basepath.is_dir():
            raise FileNotFoundError(
                f"Folder not found: '{self.basepath}'"
                f"Please specify a valid folder containing the PEA artifacts"
            )

        # Role -> Name der zugehörigen Konstante    
        constNames = {
            'components': 'TESTDOC1',
            'fielddevices': 'TESTDOC2',
            'busterminals': 'TESTDOC3',
            'terminals': 'TESTDOC4',
            'mtp': 'TESTMTP',
            'dexpi': 'TESTDEXPI'
        }
        allSources = {**self.excelFiles, **self.otherFiles}

        unset = [] # Konstante nicht gesetzt (auskommentiert/undefiniert)
        notFound = [] # Konstante gesetzt, aber Datei fehllt (Tippfehler/falscher Ordner)

        for role, fileName in allSources.items():
            const = constNames.get(role, role)
            if not fileName or not str(fileName).strip():
                unset.append(const)
            elif not (self.basepath / fileName).exists():
                notFound.append((const, fileName))
        
        if not unset and not notFound:
            return # Alle Eingaben sind vorhanden

        lines = [f"Invalid input configuration (Folder: '{self.basepath}'):"]
        for const in unset:
            lines.append(f"  - {const} is not set (commented out or undefined)")
        for const, filename in notFound:
            lines.append(
                f"  - File not found: '{filename}' "
                f"(from {const} – A typo in the file name or the wrong folder?)"
            )
        raise FileNotFoundError("\n".join(lines))

    def parseMtp(self):
        """MTP-Datei parsen"""
        mtpName = TESTMTP #if TESTMTP.endswith(".aml") else TESTMTP + ".aml"
        mtpPath = self.basepath / mtpName
        # if not mtpPath.exists():
        #     print(f"\nFile not found: {TESTMTP}")
        #     return

        parseMtpFile(mtpPath, self.pea)

    def parseDexpi(self):
        """R&I-Fließbild (DEXPI/Proteus-XML) parsen und mit PEA verknüpfen"""
        dexpiPath = self.basepath / TESTDEXPI
        # if not dexpiPath.exists():
        #     print(f"\nFile not found: {TESTDEXPI}")
        #     return

        dexpi = parseDexpiFile(str(dexpiPath))

        # if dexpi.errors:
        #     for err in dexpi.errors:
        #         print(f"\n  DEXPI-Error: {err}")
        #     if not dexpi.equipments and not dexpi.ilfs:
        #         return

        applyDexpiToPea(dexpi, self.pea)
        self.pea.plantInfo  = dexpi.plantInfo
        self.pea.drawing    = dexpi.drawing
        self.pea.equipments = dexpi.equipments
        self.pea.ilfs       = dexpi.ilfs
        self.pea.pifs       = dexpi.pifs
        self.pea.pnSystems  = dexpi.pnSystems
        self.pea.pnSegments = dexpi.pnSegments
        self.dexpi = dexpi
        
    def toDict(self) -> Dict[str, Any]:
        """PEA als Dictionary exportieren"""
        peaData = {
            "name": self.pea.name,
            "url": self.pea.url,
            "namespace": self.pea.namespace,
            "instances": [i.toDict() for i in self.pea.instances],
            "sensorsActuators": [s.toDict() for s in self.pea.sensorsActuators],
            "procedures": [p.toDict() for p in self.pea.procedures],
            "services": [s.toDict() for s in self.pea.services],
            "hmis": [h.toDict() for h in self.pea.hmis],
            "components": [c.toDict() for c in sorted(self.pea.components, key=lambda comp: (comp.compType.value if comp.compType else "Unknown", comp.tag))]
        }
        # DEXPI-Zusammenfassung in den Snapshot aufnehmen (falls geparst)
        if self.pea.drawing.name or self.pea.equipments:
            peaData["dexpi"] = {
                "drawing": self.pea.drawing.name,
                "schemaVersion": self.pea.plantInfo.schemaVersion,
                "date": self.pea.plantInfo.date,
                "equipments": len(self.pea.equipments),
                "ilfs": len(self.pea.ilfs),
                "pnSystems": len(self.pea.pnSystems),
            }

        return {"data": peaData}


    # ──────────────────────────────────────────────────────────────────────────
    # Hilfsmethoden für die Versionsverwaltung
    # ──────────────────────────────────────────────────────────────────────────
    def getFileHash(self, filename: str) -> str:
        """SHA-256 Hash einer Datei zur Verfolgung von Änderungen berechnen"""
        if filename in self.fileHashes:
            return self.fileHashes[filename]

        filepath = self.basepath / filename
        if not filepath.exists():
            self.fileHashes[filename] = ""
            return ""

        checksum = hashlib.sha256()
        with open(filepath, 'rb') as file:
            for chunk in iter(lambda: file.read(4096), b""):
                checksum.update(chunk)
        result = checksum.hexdigest()
        self.fileHashes[filename] = result
        return result

    def getChangedFiles(self) -> Dict[str, str]:
        """Dateien zurückgeben, die sich seit dem letzten Lauf CHANGED haben"""
        changedFiles = {}
        lastHashes = self.metadata.get("checksums", {})

        allSources = {**self.excelFiles, **self.otherFiles}
        for key, file in allSources.items():
            currentHash = self.getFileHash(file)
            if file not in lastHashes or currentHash != lastHashes[file]:
                changedFiles[file] = currentHash
        return changedFiles

    def createVersion(self, releaseType: str = "patch", message: str = "", changes: list = None):
        """Eine Version erstellen, falls Änderungen vorliegen"""
        changedFiles = self.getChangedFiles()

        if not changedFiles:
            print(f"\nNo changes detected. The version {self.metadata.get('version', '1.0.0')} is up to date")
            return

        if changes is None:
            changes = self.trackChanges()

        if len(self.history["versions"]) == 0:
            newVersion = self.metadata.get("version", "1.0.0")
        else:
            newVersion = self.createNextVersion(releaseType)

        self.exportData(self.peaDir, newVersion)

        # Versionshistorie aktualisieren
        newRelease = {
            "version": newVersion,
            "changeDate": date.today().isoformat(),
            "message": message,
            "compCount": len(self.pea.components),
            "changes": changes,
            "changedFiles": list(changedFiles.keys())
        }
        self.history["versions"].append(newRelease)

        # Metadaten aktualisieren
        self.metadata.update({
            "name": self.pea.name,
            "version": newVersion,
            "changeDate": date.today().isoformat(),
            "checksums": {
                **{f: self.getFileHash(f) for _, f in self.excelFiles.items()},
                **{f: self.getFileHash(f) for _, f in self.otherFiles.items()}
                },
            "versionsCount": len(self.history["versions"])
        })

        self.saveMetadata()
        self.saveHistory()

    def createNextVersion(self, releaseType: str = "patch") -> str:
        """Nächste Versionsnummer anhand der Semantische Versionierung Logik vorschlagen"""
        actual = self.metadata.get("version", "1.0.0")
        try: 
            parts = actual.split('.')
            if len(parts) != 3:
                raise ValueError
            major, minor, patch = map(int, actual.split('.'))
        except (ValueError, AttributeError):
            print(f"\nWarning: Invalid version format '{actual}'. Resetting to 1.0.0 ...")
            major, minor, patch = 1, 0, 0
        
        if releaseType == "major":              # Große Umbauten
            return f"{major + 1}.0.0"
        elif releaseType == "minor":            # Komponenten hinzugefügt/gelöscht
            return f"{major}.{minor + 1}.0"
        elif releaseType == "patch":            # Kleine Korrekturen
            return f"{major}.{minor}.{patch + 1}"
        else:
            raise ValueError(f"Unknown change type: {releaseType}")

    def loadMetadata(self) -> dict:
        """Metadaten über die aktuelle Version der PEA laden"""
        defaults = {
                "name": "",
                "version": "1.0.0",
                "changeDate": date.today().isoformat(),
                "versionsCount": 0,
                "checksums": {}
            }

        if not self.metadataFile.exists():
            return defaults
        
        try:
            with open(self.metadataFile, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            print(f"\nWarning: {self.metadataFile.name} is damaged. Creating new metadata...")
            return defaults
    
    def saveMetadata(self):
        """Metadata der modularen Anlage speichern"""
        with open(self.metadataFile, 'w', encoding='utf-8') as f:
            json.dump(self.metadata, f, indent=2, ensure_ascii=False)

    def loadHistory(self) -> dict:
        """Versionshistorie der modularen Anlage laden"""
        if self.historyFile.exists():
            try:
                with open(self.historyFile, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                print(f"\n Warning: {self.historyFile.name} is damaged. Creating new history...")

        return {
            "versions": [],
        }

    def saveHistory(self):
        """Historie der modularen Anlage speichern"""
        with open(self.historyFile, 'w', encoding='utf-8') as f:
            json.dump(self.history, f, indent=2, ensure_ascii=False, default=str)

    def hasChanges(self) -> bool:
        """Überprüfe anhand von Hashwerten, ob sich eine oder mehrere Eingabedateien seit der letzten Verarbeitung geändert haben"""
        allSources = {**self.excelFiles, **self.otherFiles}
        currentHashes = {f: self.getFileHash(f) for f in allSources.values()}

        lastHashes = self.metadata.get("checksums", {})
        return currentHashes != lastHashes

    def trackChanges(self):
        """Aktuelle Komponenten mit dem letzten gespeicherten Stand vergleichen"""
        changes = []
        lastVersion = self.metadata.get("version")
        if self.peaDir is None:
            return ["Initial Import (No changes)"]
        lastFile = self.peaDir / f"pea_v{lastVersion}.json"

        if not lastFile.exists():
            return ["Initial Import (No changes)"]
        try:
            with open(lastFile, 'r', encoding='utf-8') as f:
                oldData = json.load(f)
                # Map: Tag -> Komponenten-Dict erstellen
                oldCompMap = {comp['tag']: comp for comp in oldData.get('data', {}).get('components', [])}
        except Exception as e:
            return [f"Error loading the latest version: {e}"]

        currentTags = set()
        for comp in self.pea.components:
            tag = comp.tag
            currentTags.add(tag)
            currentDict = comp.toDict()

            # Die Komponente ist neu, wenn ihr TAG nicht im alten Komponenten-Dictionary enthalten ist
            if tag not in oldCompMap:
                cp = comp.compType.value if comp.compType else "Unknown"
                changes.append(f"NEW: Component {tag} ({cp})")
            # Vergleich der Attribute, wenn die Komponente schon im alten Komponenten-Dictionary enthalten war
            else:       
                oldComp = oldCompMap[tag]
                for key, value in currentDict.items():
                    if key not in oldComp:
                        continue

                    # Kanäle auf Kanalebene vergleichen
                    if key == "channels" and isinstance(value, list) and isinstance(oldComp[key], list):
                        oldChannelMap = {k.get('name'): k for k in oldComp[key] if k.get('name')}
                        fallBackMap = {i: k for i, k in enumerate(oldComp[key])}
                        currentKeys = set()

                        for idx, channel in enumerate(value):
                            name = channel.get('name')
                            currentKey = name if name is not None else idx
                            currentKeys.add(currentKey)
                            oldChannel = oldChannelMap.get(name) if name is not None else fallBackMap.get(idx)
                            if oldChannel is None:
                                changes.append(f"NEW: {tag} - Channel '{name or idx + 1}'")
                                continue
                            for k, val in channel.items():
                                if k in oldChannel:
                                    norm_new = str(val).strip() if val is not None else ""
                                    norm_old = str(oldChannel[k]).strip() if oldChannel[k] is not None else ""
                                    if norm_new != norm_old:
                                        changes.append(f"CHANGED: {tag} - Channel '{name or idx + 1}' - {k}: '{oldChannel[k]}' -> '{val}'")

                        for name in oldChannelMap:
                            if name not in currentKeys:
                                changes.append(f"DELETED: {tag} - Channel '{name}'")
                        
                    elif key != "channels":
                        norm_new = str(value).strip() if value is not None else ""
                        norm_old = str(oldComp[key]).strip() if oldComp[key] is not None else ""
                        if norm_new != norm_old:
                            changes.append(f"CHANGED: {tag} - {key}: '{oldComp[key]}' -> '{value}'")

        # Gelöschte Komponenten finden
        deletedTags = set(oldCompMap.keys()) - currentTags
        if deletedTags:
            changes.extend([f"DELETED: Component {tag} ({oldCompMap[tag].get('compType', '?')})" for tag in deletedTags])
        return changes

    def exportData(self, destinationDir: Path, version: str):
        """Extrahierte Daten in JSON- und AASX-Format exportieren"""
        # JSON-Snapshot für Versionierung und Änderungs-Tracking
        json_path = destinationDir / f"pea_v{version}.json"
        with open(json_path, 'w', encoding='utf-8') as file:
            json.dump(self.toDict(), file, indent=2, ensure_ascii=False, default=str)
        print(f"JSON file exported: {json_path}")

        # AASX für den AAS Manager
        aasx_path = destinationDir / f"pea_v{version}.aasx"
        mtp_path = self.basepath / TESTMTP                
        dexpi_path = self.basepath / TESTDEXPI
        AasExporter(self.pea, version=version).export(
            aasx_path,
            mtp_path=mtp_path if mtp_path.exists() else None,
            dexpi_path=dexpi_path if dexpi_path.exists() else None,
        )
        print(f"AASX file exported: {aasx_path}")

    def printVersionHistory(self):
        """Zusammenfassung der Versionshistorie ausgeben"""
        if not self.history["versions"]:
            print("\nNo version history available")
            return

        print(f"\n{'='*TERMINAL_WIDTH}")
        print(f"{'VERSION':<7} | {'DATE':^10} | {'COMPONENTS':<10} | {'CHANGES'}")
        print(f"{'-'*TERMINAL_WIDTH}")

        versions = sorted(self.history["versions"], key=lambda x: x.get("changeDate", ""), reverse=True)

        for vers in versions:
            if vers is None:
                continue

            vDate = vers.get("changeDate", "Unknown")            
            version = vers.get("version", "?.?.?")
            count = vers.get("compCount", 0)
            message = vers.get("message", "")
            
            print(f"{version:^7} | {vDate:<10} | {count:^10} | {message}")
            
            # Falls spezifische Änderungen gelistet sind, diese eingerückt anzeigen
            changes = vers.get("changes")
            if changes:
                for change in changes:
                    print(f"{' ':<35} - {change}")
            else:
                print(f"{' ':<35} - No specific changes detected")

        print(f"{'='*TERMINAL_WIDTH}\n")
    
# ──────────────────────────────────────────────────────────────────────────
# Hauptmethode
# ──────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    import argparse
    import textwrap

    ap = argparse.ArgumentParser(description=textwrap.dedent('''\
        PEA Parser for Analyzing Plant Data from a Modular Plant (PEA)
        Usage: python %(prog)s [-h] [-n] <Path to all required input files>
        '''), usage='python %(prog)s -h or --help for more information', formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument('Artefakte', help='<Path to all required input files>')
    ap.add_argument('-s', '--txt', metavar=f'summary.txt', help='Save the summary')
    ap.add_argument('-n', '--no-summary', action='store_true', help='Hide version history')
    args = ap.parse_args()

    parser = PeaParser(args.Artefakte)
    try:
        PEA = parser.parse()
    except FileNotFoundError as e:
        print(f"\n[Aborting] {e}")
        sys.exit(1)
    
    if not args.no_summary:
        print(parser.getFullSummary())

        if parser.hasChanges():
            changes = parser.trackChanges()
            msg = "; ".join(changes)
            
            newCount = sum(1 for c in changes if c.startswith("NEW:"))
            deletedCount = sum(1 for c in changes if c.startswith("DELETED:"))
            # MTP-/DEXPI-Datei geaendert -> major
            structuralFiles = set(parser.otherFiles.values())
            structuralChanged = any(f in structuralFiles for f in parser.getChangedFiles())
            if structuralChanged or newCount > 10 or deletedCount > 10:
                releaseType = "major"
            elif newCount > 0 or deletedCount > 0:
                releaseType = "minor"
            else:
                releaseType = "patch"
                
            parser.createVersion(
                releaseType=releaseType,
                message=msg if not parser.history["versions"] else f"Changes in: {', '.join(parser.getChangedFiles().keys())}",
                changes=changes
            )
        else:
            print("No changes detected. The version is up to date")

        parser.printVersionHistory()

    if args.txt:
        with open('summary.txt', 'w', encoding="utf-8") as f:
            print(parser.getFullSummary(), file=f)
