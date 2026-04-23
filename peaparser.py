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
    - DEXPI-Datei(.xml, Extensible ML):
        Aspekte der Anlagenplanung: Rohrleitungstopologie und deren grafische Darstellung, die Instrumentierungsstruktur sowie die Tag-Namen    

    Versionierung
    -------------
    Bei jedem Lauf werden die SHA-256-Prüfsummen der Excel-Dateien mit dem letzten gespeicherten Stand verglichen. 
    Bei Änderungen wird automatisch eine neue Version nach Semantic Versioning erstellt (Major / Minor / Patch) und 
    als JSON-Snapshot unter {PEA-Name}_versions/pea_v{Version}.json gespeichert. 
    Metadaten und Versionshistorie werden in metadata.json bzw. history.json abgelegt.
    """

from dexpiparser import parseDexpi as parseDexpiFile, Dexpi
from mtpparser import parseMtp as parseMtpFile
from aas_exporter import AasExporter
from peamodel import *
from pathlib import Path
import openpyxl
import hashlib
import shutil
import json
import re


### Statische Variablen
TESTPATH = r"Artefakte"
TESTDEXPI = "HC10_2026-03-31_RI"
TESTMTP = 'HC10_manifest_new.aml'
TESTDOC1 = 'HC10_Komponenten.xlsx'
TESTDOC2 = 'HC10_Feldgeräte.xlsx'
TESTDOC3 = 'HC10_Busklemmen_Kanäle.xlsx'
TESTDOC4 = 'HC10_Klemmenplan.xlsx'
TERMINAL_WIDTH = shutil.get_terminal_size().columns



# ──────────────────────────────────────────────────────────────────────────
# DEXPI-Verknüpfung
# ──────────────────────────────────────────────────────────────────────────
def normalizeTag(text: str) -> str:
    """TAG für Matching normalisieren: Leerzeichen, Bindestriche, Unterstriche entfernen, Kleinbuchstaben"""
    return text.replace(" ", "").replace("-", "").replace("_", "").lower()

def applyDexpiToPea(dexpi: Dexpi, pea) -> None:
    """
    Verknüpft DEXPI-Messkreise (ILF) und Equipment mit bestehenden PEA-Objekten.

    Matching-Strategie:
        1. Feldgeräte (ComponentType.FELDGERAET): TAG normalisiert mit ILF.tag abgleichen
        2. MTP-Instanzen (pea.insts): name normalisiert mit Equipment.tag abgleichen 
        Bei Treffer: DEXPI-Attribute in fielddevice.dexpiInfo schreiben.

    Args:
        dexpi: Geparste Dexpi-Instanz
        pea: Pea-Objekt aus peamodel.py
    """
    fieldDevices = pea.getComponentsByType(ComponentType.FELDGERAET)

    ### Messkreise -> Feldgeräte
    loopIndex = {normalizeTag(loop.tag): loop for loop in dexpi.ilfs}

    for fd in fieldDevices:
        normTag = normalizeTag(getattr(fd, "tag", ""))
        if normTag in loopIndex:
            loop = loopIndex[normTag]
            # Neue Attribute am Feldgerät setzen
            if not fd.function:
                fd.function = loop.function
            # if not getattr(fd, "persistentId", None):
            #     fd.persistentId = loop.persistentId
            # if not getattr(fd, "fullName", None):
            #     fd.fullName = loop.fullName
            # if not getattr(fd, "pifIds", None):
            #     fd.pifIds = loop.pifIds

    ### Equipment -> PEA-Instanzen verknüpfen (Tag-basiertes Matching über pea.insts)
    eqIndex = {normalizeTag(e.tag): e for e in dexpi.equipments}
    for inst in getattr(pea, "insts", []):
        normTag = normalizeTag(getattr(inst, "tag", ""))
        if normTag in eqIndex:
            eq = eqIndex[normTag]
            if not hasattr(inst, "dexpiInfo"):
                inst.dexpiInfo = {}
            inst.dexpiInfo.update({
                "componentClass": eq.componentClass,
                "classUri": eq.classUri,
                "position": eq.position,
            })


class PeaParser:
    """Die technische Dokumentation einer PEA erfassen und versionieren"""
    def __init__(self, basepath: str):
        self.basepath = Path(basepath) # Artefakte
        self.pea = Pea() # PEA, dessen Daten geparst werden sollen
        self.workbooks: Dict[str, openpyxl.Workbook] = {} # Arbeitsmappen
        self.peaDir: Path = None # Verzeichnis, in dem alle versions der PEA gespeichert werden
        self.dexpi: "Dexpi | None" = None   # Geparste DEXPI-Daten, werden in parseDexpi() gesetzt

        self.metadataFile = self.basepath / "metadata.json"
        self.historyFile = self.basepath / "history.json"
        self.metadata = self.loadMetadata() # Metadaten laden
        self.history = self.loadHistory() # Versionshistorie laden
        self.fileHashes: Dict[str, str] = {} # Cache für SHA-256-Prüfsummen
        self.excelFiles = {
            'components': TESTDOC1,
            'fielddevices': TESTDOC2,  
            'busterminals': TESTDOC3,
            'terminals': TESTDOC4
        }

    def parse(self) -> Pea:
        """Hauptmethode zum Parsen aller Dateien"""
        self.parseMtp()                 # MTP-Informationen

        self.loadWorkbooks()
        self.parseComponents()          # Komponenten der PEA
        self.parseFieldDevices()        # Feldgeräte der PEA
        self.parseBusTerminals()        # Busklemmen und Kanälen
        self.parseTerminalPlan()        # Klemmen und Verdrahtung

        self.parseDexpi()               # R&I-Fließbild

        self.peaDir = self.basepath / f"{self.pea.name}_versions"
        self.peaDir.mkdir(exist_ok=True)
        
        return self.pea

    def parseMtp(self):
        """MTP-Datei parsen"""
        mtpName = TESTMTP if TESTMTP.endswith(".aml") else TESTMTP + ".aml"
        mtpPath = self.basepath / mtpName
        if not mtpPath.exists():
            print(f"\nFile not found: {TESTMTP}")
            return

        parseMtpFile(mtpPath, self.pea)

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
                terminal=terminal,          # Anschlussklemme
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
                    channelType = str(self.getChannelType(data['model']))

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
                busterminal.slot = slot or getattr(busterminal, 'slot', 0)
                busterminal.model = data['model'] or getattr(busterminal, 'model', None)
                busterminal.channelType = channelType or getattr(busterminal, 'channelType', None)
                busterminal.channels = data['channels']

    def parseTerminalPlan(self):
        """Klemmenplan der Pea parsen"""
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

    def parseDexpi(self):
        """R&I-Fließbild (DEXPI/Proteus-XML) parsen und mit PEA verknüpfen"""
        dexpiPath = self.basepath / TESTDEXPI
        if not dexpiPath.exists():
            print(f"\nFile not found: {TESTDEXPI}")
            return

        dexpi = parseDexpiFile(str(dexpiPath))

        if dexpi.errors:
            for err in dexpi.errors:
                print(f"\n  DEXPI-Error: {err}")
            if not dexpi.equipments and not dexpi.ilfs:
                return

        applyDexpiToPea(dexpi, self.pea)
        self.dexpi = dexpi   # Für den AAS-Export merken (submodelDexpi in aas_exporter.py)
        # print(f"  DEXPI: {len(dexpi.ilfs)} Messkreise, {len(dexpi.equipments)} Equipment, {len(dexpi.pipingSystems)} Rohrsysteme")


    ### Hilfsmethoden für den Parser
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

    def toDict(self) -> Dict[str, Any]:
        """PEA als Dictionary exportieren"""
        peaData = {
            "name": self.pea.name,
            "url": self.pea.url,
            "namespace": self.pea.ns,
            "instances": [i.toDict() for i in self.pea.insts],
            "sensorsActuators": [s.toDict() for s in self.pea.sensacts],
            "procedures": [p.toDict() for p in self.pea.procs],
            "services": [s.toDict() for s in self.pea.servs],
            "hmis": [h.toDict() for h in self.pea.hmis],
            "components": [c.toDict() for c in sorted(self.pea.comps, key=lambda comp: (comp.compType.value if comp.compType else "Unknown", comp.tag))]
        }
        return {"data": peaData}



    ### Hilfsmethoden für die Versionsverwaltung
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

        for key, file in self.excelFiles.items():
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
            "compCount": len(self.pea.comps),
            "changes": changes,
            "changedFiles": list(changedFiles.keys())
        }
        self.history["versions"].append(newRelease)

        # Metadaten aktualisieren
        self.metadata.update({
            "name": self.pea.name,
            "version": newVersion,
            "changeDate": date.today().isoformat(),
            "checksums": {f: self.getFileHash(f) for _, f in self.excelFiles.items()},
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
            print(f"\nWarning: Invalid version format '{actual}', resetting to 1.0.0")
            major, minor, patch = 1, 0, 0
        
        if releaseType == "major":              ### Große Umbauten
            return f"{major + 1}.0.0"
        elif releaseType == "minor":            ### Komponenten hinzugefügt/gelöscht
            return f"{major}.{minor + 1}.0"
        elif releaseType == "patch":            ### Kleine Korrekturen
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
        currentHashes = {f: self.getFileHash(f) for f in self.excelFiles.values()}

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
        for comp in self.pea.comps:
            tag = comp.tag
            currentTags.add(tag)
            currentDict = comp.toDict()

            ### Die Komponente ist neu, wenn ihr TAG nicht im alten Komponenten-Dictionary enthalten ist
            if tag not in oldCompMap:
                cp = comp.compType.value if comp.compType else "Unknown"
                changes.append(f"NEW: Component {tag} ({cp})")
            ### Vergleich der Attribute, wenn die Komponente schon im alten Komponenten-Dictionary enthalten war
            else:       
                oldComp = oldCompMap[tag]
                for key, value in currentDict.items():
                    if key not in oldComp:
                        continue

                    ### Kanäle auf Kanalebene vergleichen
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
        dexpi_xml_path = self.basepath / TESTDEXPI
        AasExporter(self.pea).export(
            aasx_path,
            mtp_path=mtp_path if mtp_path.exists() else None,
            dexpi=self.dexpi,
            dexpi_xml_path=dexpi_xml_path if dexpi_xml_path.exists() else None,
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

            date = vers.get("changeDate", "Unknown")            
            version = vers.get("version", "?.?.?")
            count = vers.get("compCount", 0)
            message = vers.get("message", "")
            
            print(f"{version:^7} | {date:<10} | {count:^10} | {message}")
            
            # Falls spezifische Änderungen gelistet sind, diese eingerückt anzeigen
            changes = vers.get("changes")
            if changes:
                for change in changes:
                    print(f"{' ':<35} - {change}")
            else:
                print(f"{' ':<35} - No specific changes detected")

        print(f"{'='*TERMINAL_WIDTH}\n")
    

### Hauptmethode
if __name__ == "__main__":
    parser = PeaParser(TESTPATH)
    PEA = parser.parse()
    
    print(f"\n{'='*TERMINAL_WIDTH}")
    print(f"Analysis of the PEA: {PEA.name}")
    print(f"{'='*TERMINAL_WIDTH}")

    if parser.hasChanges():
        changes = parser.trackChanges()
        msg = "; ".join(changes)
        
        newCount = sum(1 for c in changes if c.startswith("NEW:"))
        deletedCount = sum(1 for c in changes if c.startswith("DELETED:"))
        if newCount > 10 or deletedCount > 10:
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