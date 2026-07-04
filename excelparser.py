"""
excelparser.py
==============
    Parser für die elektrische bzw. PLT-Dokumentation einer Process Equipment Assembly (PEA).

    Liest vier Excel-Arbeitsmappen (Komponenten, Feldgeräte, Busklemmen/Kanäle, Klemmenplan)
    kopfzeilenbasiert ein und befüllt damit ein Pea-Objekt aus peamodel.py

    Schnittstelle:
        ExcelParser(basepath, excelFiles).parse(pea)
"""

from peamodel import *
from pathlib import Path
from typing import Dict, Optional
import openpyxl
import re


# Standard-Dateinamen der vier Excel-Quellen (fuer die eigenstaendige Nutzung als Skript)
EXCEL_FILES = {
    "components": "HC10_Komponenten.xlsx",
    "fielddevices": "HC10_Feldgeräte.xlsx",
    "busterminals": "HC10_Busklemmen_Kanäle.xlsx",
    "terminals": "HC10_Klemmenplan.xlsx",
}

class ExcelParser:
    """Liest die vier Excel-Quellen der PEA und befüllt das übergebene Pea-Objekt"""
    def __init__(self, basepath, excelFiles: Dict[str, str]):
        self.basepath = Path(basepath) # Arbeitsverzeichnis mit den Excel-Dateien
        self.excelFiles = excelFiles # {Schlüssel: Dateiname}
        self.workbooks: Dict[str, openpyxl.Workbook] = {} # geladene Arbeitsmappen
        self.pea = None # wird in parse() gesetzt

    def parse(self, pea) -> "Pea":
        """Alle Excel-Quellen einlesen und Ergebnisse direkt in *pea* schreiben"""
        self.pea = pea
        self.loadWorkbooks()
        self.parseComponents() # Elektrische Komponenten
        self.parseFieldDevices() # Feldgeräte (Sensoren, Aktoren, Motoren)
        self.parseBusTerminals() # Busklemmen und Kanäle
        self.parseTerminalPlan() # Klemmen und Verdrahtung
        return pea

    def loadWorkbooks(self):
        for key, filename in self.excelFiles.items():
            filepath = self.basepath / filename
            if filepath.exists():
                self.workbooks[key] = openpyxl.load_workbook(filepath, data_only=True)
            else:
                print(f"\n  File not found: {filename}")
            
    def parseComponents(self):
        """Komponenten der PEA parsen"""
        if "components" not in self.workbooks:
            return

        ws = self.workbooks['components'].active
        header = self.getHeaderMap(ws)

        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG')
            componentType = self.getCellValue(ws, row, header, 'Komponententyp')
            
            if not tag:
                continue

            manufacturer = self.getCellValue(ws, row, header, 'Hersteller')
            deviceType_model = self.getCellValue(ws, row, header, 'Gerätetyp / Modell')
            articleNr = self.getCellValue(ws, row, header, 'Artikelnummer')
            inputVoltage = self.getCellValue(ws, row, header, 'Eingangsspannung (Wert | Einheit | Phase)')
            outputVoltage = self.getCellValue(ws, row, header, 'Ausgangsspannung (Wert | Einheit | Phase)')
            current_power = self.getCellValue(ws, row, header, 'Strom / Leistung')
            fuseRef = self.getCellValue(ws, row, header, 'Zugehörige Sicherung')
            relayRef = self.getCellValue(ws, row, header, 'Zugehöriges Relais')
            remark = self.getCellValue(ws, row, header, 'Bemerkung')

            component = self.createComponent(
                tag=tag, 
                compType=componentType, 
                manufacturer=manufacturer,
                deviceType_model=deviceType_model, 
                articleNr=articleNr, 
                inputVoltage=inputVoltage, 
                outputVoltage=outputVoltage,
                current_power=current_power, 
                fuseRef=fuseRef, 
                relayRef=relayRef, 
                remark=remark
            )
            if component:
                self.pea.addComponent(component)

    def parseFieldDevices(self):
        """Erweiterte Details für die Feldgeräte parsen"""
        if "fielddevices" not in self.workbooks:
            return
        
        ws = self.workbooks['fielddevices'].active
        header = self.getHeaderMap(ws)
        
        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG')
            if not tag:
                continue

            function = self.getCellValue(ws, row, header, 'Funktion')
            manufacturer = self.getCellValue(ws, row, header, 'Hersteller')
            deviceType = self.getCellValue(ws, row, header, 'Gerätetyp')
            model = self.getCellValue(ws, row, header, 'Modell')
            articleNr = self.getCellValue(ws, row, header, 'Seriennummer')
            signalType = self.getCellValue(ws, row, header, 'Signalart')
            measRange = self.getCellValue(ws, row, header, 'Messbereich')
            procPressure = self.getCellValue(ws, row, header, 'Prozessdruck')
            procConnection = self.getCellValue(ws, row, header, 'Prozessanschluss')
            auxPower = self.getCellValue(ws, row, header, 'Hilfsenergie')
            current_power = self.getCellValue(ws, row, header, 'Stromaufnahme [A] / Leistung [W]')
            microFuse = self.getCellValue(ws, row, header, 'Feinsicherung / Sicherung')

            comp = self.pea.getComponent(tag)
            if comp and isinstance(comp, FieldDevice):
                comp.function = function
                comp.manufacturer = manufacturer or getattr(comp, 'manufacturer', None)
                comp.deviceType = deviceType or getattr(comp, 'deviceType', None)
                comp.model = model or getattr(comp, 'model', None)
                comp.articleNumber = articleNr or getattr(comp, 'articleNumber', None)
                comp.signalType = signalType or getattr(comp, 'signalType', None)
                comp.measRange = measRange
                comp.procPressure = procPressure
                comp.procConnection = procConnection
                comp.inputVoltage = VoltageInfo.fromString(auxPower) or getattr(comp, 'inputVoltage', None)
                comp.currentConsumption = self.extractRatedCurrentIn(current_power) or getattr(comp, 'currentConsumption', None)
                comp.power = self.extractPower(current_power) or getattr(comp, 'power', None)
                comp.microFuse = microFuse
               
            elif not comp:
                fielddevice = FieldDevice(
                    tag=tag,
                    compType=ComponentType.FELDGERAET,
                    manufacturer=manufacturer,
                    articleNumber=articleNr,
                    deviceType=deviceType,
                    model=model,
                    function=function,
                    signalType=signalType,
                    measRange=measRange,
                    procPressure=procPressure,
                    procConnection=procConnection,
                    inputVoltage=VoltageInfo.fromString(auxPower) if auxPower else None,
                    currentConsumption=self.extractRatedCurrentIn(current_power),
                    power=self.extractPower(current_power),
                    microFuse=microFuse
                )
                self.pea.addComponent(fielddevice)

    def parseBusTerminals(self):
        """Busklemmen und Kanäle der PEA parsen"""
        if 'busterminals' not in self.workbooks:
            return

        ws = self.workbooks['busterminals'].active
        header = self.getHeaderMap(ws)

        # Dictionary, um Kanäle nach Steckplatz zu gruppieren
        busterminalsDict = {}

        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG')
            model = self.getCellValue(ws, row, header, 'Modell')           
            slot = self.getCellValue(ws, row, header, 'Steckplatz')      
            channelType = self.getCellValue(ws, row, header, 'Kanaltyp')    
            protocol = self.getCellValue(ws, row, header, 'Protokoll')       
            port = self.getCellValue(ws, row, header, 'Kanal-Nr. / Port')         
            wireColor = self.getCellValue(ws, row, header, 'Leiterfarbe')      
            signal = self.getCellValue(ws, row, header, 'Signal / Beschreibung')           
            targetTag = self.getCellValue(ws, row, header, 'Ziel TAG')         
            terminal = self.getCellValue(ws, row, header, 'Anschlussklemme')           
            function = self.getCellValue(ws, row, header, 'Funktion')        
            
            if not slot or not tag:
                continue
            
            slot = self.extractNumber(slot)
            
            if slot not in busterminalsDict:
                busterminalsDict[slot] = {  
                    'tag': tag,
                    'model': model,
                    'channelType': channelType, 
                    'channels': []
                }
            elif channelType and not busterminalsDict[slot]['channelType']:
                busterminalsDict[slot]['channelType'] = channelType
            
            channel = Channel(
                name=port, 
                target=targetTag, 
                protocol=protocol,
                wireColor=wireColor,
                signal=signal,
                terminal=terminal, # Anschlussklemme
                function=function
            )
            busterminalsDict[slot]['channels'].append(channel)
        
        # Busklemmen-Objekte erstellen und zur PEA hinzufügen
        for slot, data in sorted(busterminalsDict.items()):
            channelType = None
            if data['channelType']:
                try:
                    channelType = ChannelType[str(data['channelType']).strip()]
                except (KeyError, ValueError):
                    channelType = self.getChannelType(data['model'])

            busterminal = self.pea.getComponent(data['tag'])
            if not busterminal:
                busterminal = BusTerminal(
                    tag=data['tag'], 
                    compType=ComponentType.BUSKLEMME, 
                    slot=slot,
                    model=data['model'], 
                    channelType=channelType, 
                    channels=data['channels']
                )
                self.pea.addComponent(busterminal)
            else:
                busterminal.tag = data['tag'] or busterminal.tag
                busterminal.compType = ComponentType.BUSKLEMME
                busterminal.slot = slot if slot is not None else getattr(busterminal, 'slot', 0)
                busterminal.model = data['model'] or getattr(busterminal, 'model', None)
                busterminal.channelType = channelType or getattr(busterminal, 'channelType', None)
                busterminal.channels = data['channels']

    def parseTerminalPlan(self):
        """Klemmenplan der PEA parsen"""
        if 'terminals' not in self.workbooks:
            return

        ws = self.workbooks['terminals'].active
        header = self.getHeaderMap(ws)

        for row in range(2, ws.max_row + 1):
            number = self.getCellValue(ws, row, header, 'Nummer')
            group = self.getCellValue(ws, row, header, 'Gruppe')
            inputVoltage = self.getCellValue(ws, row, header, 'Nennspannung (Wert | Einheit | Phase)')
            wireColorIn = self.getCellValue(ws, row, header, 'Leiterfarbe Eingang')
            compIn = self.getCellValue(ws, row, header, 'Eingang (Betriebsmittel / Zugang)')
            wireColorOut = self.getCellValue(ws, row, header, 'Leiterfarbe Ausgang')
            compOut = self.getCellValue(ws, row, header, 'Ausgang (Betriebsmittel / Abgang)')
            # targetTag = self.getCellValue(ws, row, header, 'Ziel-TAG')
            # remark = self.getCellValue(ws, row, header, 'Bemerkung')

            if not number:
                continue

            number = str(number).strip()
            inputVoltage = VoltageInfo.fromString(str(inputVoltage)) if inputVoltage else None

            terminal = Terminal(
                tag=number,
                group=group,
                compType=ComponentType.KLEMME,
                inputVoltage=inputVoltage,
                compIn=compIn,
                compOut=compOut,
                wireColorIn=wireColorIn,
                wireColorOut=wireColorOut
            )
            self.pea.addComponent(terminal)


    # ──────────────────────────────────────────────────────────────────────────────
    # Hilfsmethoden
    # ──────────────────────────────────────────────────────────────────────────────
    def getHeaderMap(self, ws) -> Dict[str, int]:
        """Kopfzeile einer Excel-Tabelle als Map {Spaltenname: Spaltenindex} einlesen"""
        return {
            str(ws.cell(row=1, column=col).value).strip(): col
            for col in range(1, ws.max_column + 1)
            if ws.cell(row=1, column=col).value is not None
        }
 
    def getCellValue(self, ws, row: int, header: Dict[str, int], name: str):
        """Zellwert einer Excel-Datei anhand des Spaltennamens auslesen, None wenn Spalte nicht vorhanden"""
        col = header.get(name)
        if col is None:
            return None
        
        val = ws.cell(row=row, column=col).value
        if val in [None, "-", "", "nan"]:
            return None
        if isinstance(val, str):
            return val.strip()
        return val

    def normalizeTagText(self, text: str) -> str:
        """Umlaute für Enum-Key-Vergleich normalisieren"""
        return (str(text).strip()
            .upper()
            .replace("Ä", "AE")
            .replace("Ö", "OE")
            .replace("Ü", "UE")
            .replace("ß", "SS")
        )

    def createComponent(self, tag: str, compType: str, manufacturer, deviceType_model, articleNr, inputVoltage, outputVoltage, current_power, fuseRef, relayRef, remark) -> Optional[Component]:
        """Passende Komponente basierend auf ComponentType erstellen"""
        # Komponententyp mit 'compType' bestimmen
        try:
            typ = ComponentType[self.normalizeTagText(compType)]
        except (KeyError, ValueError):
            print(f"Warning: Unknown Componenttype '{compType}' for TAG '{tag}'")
            typ = None

        # Nennspannungen und ggf. Nennströme parsen
        inputVoltage = VoltageInfo.fromString(inputVoltage) if inputVoltage else None
        outputVoltage = VoltageInfo.fromString(outputVoltage) if outputVoltage else None
        if typ != ComponentType.FELDGERAET:
            if inputVoltage:
                inputVoltage.ratedCurrent = self.extractRatedCurrentIn(current_power) if current_power else None

            if outputVoltage:
                outputVoltage.ratedCurrent = self.extractRatedCurrentOut(current_power) if current_power else None


        # Spezifische Komponente basierend auf Typ erstellen
        if typ == ComponentType.HAUPTSCHALTER:
            return MainSwitch(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr, 
                inputVoltage=inputVoltage,
                model=self.extractModel(deviceType_model),
                poleNumber=self.extractPoleNumber(remark),
                ipRating=self.extractIpRating(remark))
        elif typ == ComponentType.SCHUTZSCHALTER:
            return CircuitBreaker(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                deviceType=self.extractDeviceType(deviceType_model),
                model=self.extractModel(deviceType_model), 
                inputVoltage=inputVoltage, 
                poleNumber=self.extractPoleNumber(remark)
            )
        elif typ == ComponentType.NETZTEIL:
            return PowerSupply(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                inputVoltage=inputVoltage, 
                outputVoltage=outputVoltage
            )
        elif typ == ComponentType.BUSKOPPLER:
            return BusCoupler(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                model=self.extractModel(deviceType_model), 
                inputVoltage=inputVoltage, 
                outputVoltage=outputVoltage, 
                overloadCurrent=self.extractOverloadCurrent(remark),
                inrushCurrent=self.extractInrushCurrent(remark)
            )
        elif typ == ComponentType.BUSKLEMME:
            return BusTerminal(
                tag=tag,
                compType=typ,
                manufacturer=manufacturer,
                model=self.extractModel(deviceType_model),
                inputVoltage=inputVoltage,
                channelType=self.getChannelType(self.extractModel(deviceType_model))
            )
        elif typ == ComponentType.SICHERUNG:
            return Fuse(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr, 
                relay=relayRef, 
                target=self.extractTargetOfFuse(remark),
                inputVoltage=inputVoltage
            )
        elif typ == ComponentType.RELAIS:
            return Relay(
                tag=tag,  
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                inputVoltage=inputVoltage, 
                fuse=fuseRef, 
                target=self.extractTargetOfRelay(remark),
                function=remark
            )
        elif typ == ComponentType.FELDGERAET:
            if inputVoltage:
                inputVoltage.ratedCurrent = None
            return FieldDevice(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                deviceType=self.extractDeviceType(deviceType_model),
                model=self.extractModel(deviceType_model),
                function=remark,
                inputVoltage=inputVoltage,          # Hilfsenergie
                currentConsumption=self.extractRatedCurrentIn(current_power),
                power=self.extractPower(current_power),
                fuse=fuseRef,
                relay=relayRef
            )
        else:
            return Component(
                tag=tag, 
                compType=typ, 
                manufacturer=manufacturer, 
                articleNumber=articleNr,
                inputVoltage=inputVoltage
            )

    def getChannelType(self, model: Optional[str]) -> Optional[ChannelType]:
        """KanalTyp aus Modelbezeichnung bestimmen"""
        if not model:
            return None
        model = str(model).upper()
        
        if "EL1" in model or "DI" in model:
            return ChannelType.DIGITAL_INPUT
        elif "EL2" in model or "DO" in model:
            return ChannelType.DIGITAL_OUTPUT
        elif "EL3" in model or "AI" in model:
            return ChannelType.ANALOG_INPUT
        elif "EL4" in model or "AO" in model:
            return ChannelType.ANALOG_OUTPUT
        return None

    def extractIpRating(self, text: Optional[str]) -> Optional[str]:
        """IP-Schutzart extrahieren (z.B. IP65)"""
        if not text:
            return None
        match = re.search(r'IP\d+', str(text), re.IGNORECASE)
        return match.group() if match else None

    def extractNumber(self, text: str) -> Optional[int]:
        """Erste Zahl aus einem Text extrahieren"""
        if text is None:
            return None
        match = re.search(r'\d+', str(text))
        return int(match.group()) if match else None

    def extractPoleNumber(self, text: Optional[str]) -> Optional[int]:
        """Polzahl einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        
        pattern = r'(\d+)\s*(?:pol|p|pole)(?:\+([nN]))?'
        match = re.search(pattern, str(text), re.IGNORECASE)
        if match:
            poleCount = int(match.group(1))
            if match.group(2):
                poleCount += 1
            return poleCount
        return None

    def extractInrushCurrent(self, text: Optional[str]) -> Optional[int]:
        """Einschaltstrom eines Buskopplers aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        match = re.search(r'Einschaltstrom(?:stoß)?\s+(\d+\s*A)', str(text), re.IGNORECASE)
        return match.group(1) if match else None

    def extractOverloadCurrent(self, text: Optional[str]) -> Optional[str]:
        """Ueberlaststrom eines Buskopplers aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        match = re.search(r'Überlaststrom\s+(\d+\s*A)', str(text), re.IGNORECASE)
        return match.group(1) if match else None

    def extractTargetOfFuse(self, text: Optional[str]) -> Optional[str]:
        """Ziel einer Sicherung aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None

        pattern = r'Ziel:\s*([A-Z0-9]+)'
        match = re.search(pattern, str(text), re.IGNORECASE)
        return match.group(1).strip() if match else text.strip()  

    def extractTargetOfRelay(self, text: Optional[str]) -> Optional[str]:
        """Ziel eines Relais aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None

        pattern = r'\bHC\d+[A-Z]\d+'
        match = re.search(pattern, str(text), re.IGNORECASE)
        return match.group().strip() if match else text.strip()  

    def extractDeviceType(self, text: Optional[str]) -> Optional[str]:
        """Gerätetyp einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        return str(text).split("|")[0].strip() if "|" in str(text) else None

    def extractModel(self, text: Optional[str]) -> Optional[str]:
        """Model einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        return str(text).split("|")[0].strip()

    def extractRatedCurrentIn(self, text: Optional[str]) -> Optional[str]:
        """Nennstrom am Eingang einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        if "/" in str(text):
            parts = str(text).split("/")
            if "A" in str(parts[0]) and "A" in str(parts[1]):
                return parts[0].strip()
            elif "A" in str(parts[0]) and "W" in str(parts[1]):
                return parts[0].strip()
        return str(text).strip() if "A" in str(text) and "W" not in str(text) else None

    def extractRatedCurrentOut(self, text: Optional[str]) -> Optional[str]:
        """Nennstrom am Ausgang einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        if "/" in str(text):
            parts = str(text).split("/")
            if "A" in str(parts[0]) and "A" in str(parts[1]):
                return parts[1].strip() if len(parts) > 1 else None
            elif "W" in str(parts[0]) and "A" in str(parts[1]):
                return None
        return None

    def extractPower(self, text: Optional[str]) -> Optional[str]:
        """Leistung [W] einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        if "/" in str(text):
            parts = str(text).split("/")
            for part in parts:
                if "W" in part and "A" not in part:
                    return part.strip()
            return None
        return str(text).strip() if "W" in str(text) and "A" not in str(text) else None


# ──────────────────────────────────────────────────────────────────────────
# Eigenstaendige Nutzung als Skript
# ──────────────────────────────────────────────────────────────────────────
def getSummary(pea) -> str:
    """Kurzuebersicht der aus den Excel-Quellen geparsten Komponenten."""
    import shutil
    from collections import Counter
    width = 65 # shutil.get_terminal_size().columns
    comps = pea.components
    lines = [
        "=" * width,
        f"  Excel-Ergebnis: {len(comps)} Komponenten",
        "=" * width,
    ]
    counts = Counter((c.compType.value if c.compType else "Unbekannt") for c in comps)
    for typ, n in sorted(counts.items(), key=lambda x: (-x[1], str(x[0]))):
        lines.append(f"  {n:4d}  {typ}")
    return "\n".join(lines)

def exportJson(pea, path: str) -> None:
    """Geparste Komponenten als JSON speichern."""
    import json
    data = [c.toDict() for c in pea.components]
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"JSON file exported: {path}")

if __name__ == "__main__":
    import sys
    import argparse
    import textwrap

    ap = argparse.ArgumentParser(description=textwrap.dedent('''\
        Excel Parser for the electrical/PCE documentation of a PEA (four .xlsx files)
        Usage: python %(prog)s [-h] [-s <output>.json] [-n] <Path to the folder with the Excel files>
        '''), usage='python %(prog)s --help for more information', formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument('folder', help='<Path to the folder containing the four Excel files>')
    ap.add_argument('-s', '--json', metavar='Excel_Components.json', help='Save parsed components as JSON')
    ap.add_argument('-n', '--no-summary', action='store_true', help='Hide Summary')
    args = ap.parse_args()

    folder = Path(args.folder)
    if not folder.is_dir():
        print(f"\n[Aborting] Folder not found: {folder}")
        sys.exit(1)

    pea = ExcelParser(args.folder, EXCEL_FILES).parse(Pea())

    if not args.no_summary:
        print(getSummary(pea))

    if args.json:
        exportJson(pea, args.json)