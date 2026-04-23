"""
dexpiparser.py
===============
Parser für DEXPI/Proteus-XML-Dateien (Schema-Version 4.1.1).
Zugeschnitten auf COMOS 10.5-Exporte der HC10-Anlage.

Getestete Datei: HC10_2026-03-31_RI (Proteus XML 4.1.1, kein Namespace)
Erzeugendes System: SIEMENS COMOS 10.5.0.0.0

Struktur der Eingabedatei
--------------------------
PlantModel
|-- PlantInformation                -> Metadaten (Version, Datum, System)
|-- Drawing                         -> Zeichnungsname, Labels
|-- Equipment                       -> Geräte (Pumpe, Behälter, Wärmetauscher, etc.)
|-- ProcessInstrumentationFunction  -> MSR-Funktionen (Kreissymbole)
|-- InstrumentationLoopFunction     -> Messkreise (z.B. HC10F16, HC10T10)
|-- PipingNetworkSystem             -> Rohrleitungssysteme (Q003, Q004, etc.)
│   |__ PipingNetworkSegment        -> Teilstrecken mit Prozessdaten
|__ ShapeCatalogue                  -> Lokale Symbolbibliothek

Integration in PeaParser
------------------------
    from dexpiparser import parseDexpi, Dexpi

    def parse(self) -> Pea:
        ...
        dexpiPath = self.basepath / TESTDEXPI
        if dexpiPath.exists():
            dexpi = parseDexpi(str(dexpiPath))
            self.processDexpi(dexpi)
        ...

Abhängigkeiten
--------------
    Nur Python-Stdlib: xml.etree.ElementTree
    defusedxml wird empfohlen (wie im Rest des Projekts):
        from defusedxml.ElementTree import parse as safeParse
"""

from __future__ import annotations
from defusedxml.ElementTree import parse as safeParse
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional


# ──────────────────────────────────────────────────────────────────────────
# Datenmodell
# ──────────────────────────────────────────────────────────────────────────
@dataclass
class PlantInfo:
    """
    PlantInformation aus der DEXPI-Datei.
    Feld 'schemaVersion' ist z.B. '4.1.1', 'application' z.B. 'Dexpi'
    """
    schemaVersion: str = ""
    application: str = ""
    appVersion: str = ""
    originSystem: str = "" # z.B. "COMOS"
    originVersion: str = "" # z.B. "10.5.0.0.0"
    date: str = ""
    units: dict = field(default_factory=dict) # Distance, Pressure, etc.

@dataclass
class Drawing:
    """Drawing-Element: Name und Titel der R&I-Zeichnung"""
    name: str = "" # z.B. "FB.001"
    type: str = "" # z.B. "PID"
    title: str = "" # z.B. "R&I-Fließschema …"

@dataclass
class Equipment:
    """
    Equipment-Objekt (Pumpe, Behälter, Wärmetauscher, etc.).
    'tag' = ComponentName, 'componentClass' = ComponentClass,
    'connections' = Liste der Node-Namen der ConnectionPoints
    """
    id: str
    tag: str
    componentClass: str
    classUri: str = ""
    componentType: str = ""
    status: str = ""
    position: Optional[tuple] = None # (x, y) in mm
    connections: list[str] = field(default_factory=list)
    attributes: dict = field(default_factory=dict)

@dataclass
class ILF:
    """
    InstrumentationLoopFunction (z.B. HC10F16, HC10T10).
    'function' = COMOS 'Komplette Funktion' (z.B. "FI", "TI"),
    'description' = COMOS 'Description' (z.B. "Durchfluss"),
    'pifIds' = verknüpfte ProcessInstrumentationFunction-IDs (via Association)
    """
    id: str
    tag: str # z.B. "HC10F16"
    function: str = "" # z.B. "FI"
    description: str = "" # z.B. "Durchfluss"
    fullName: str = "" # z.B. "=A10.A10.HC10.HC10F16"
    persistentId: str = "" # COMOS-interne UID
    pifIds: list[str] = field(default_factory=list)
    attributes: dict = field(default_factory=dict)

@dataclass
class PIF:
    """
    ProcessInstrumentationFunction - grafischer MSR-Block (Kreissymbol).
    'componentName' ist der COMOS-Templatepfad (z.B. "@30|M00|A25|U20|F!F")
    """
    id: str
    componentName: str # COMOS-Templatepfad
    classUri: str = ""
    componentType: str = ""
    status: str = ""
    position: Optional[tuple] = None

@dataclass
class PipingSystem:
    """
    PipingNetworkSystem + enthaltenes PipingNetworkSegment.
    'tag' = Kennzeichen (z.B. "Q003"),
    'medium', 'dn', 'pn' aus GenericAttributes Set=Systemdaten / Prozessdaten
    """
    id: str
    tag: str
    medium: str = ""
    dn: str = "" # Nennweite
    pn: str = "" # Nenndruck
    material: str = ""
    pipeClass: str = ""
    segmentId: str = "" # PipingNetworkSegment-ID
    attributes: dict = field(default_factory=dict)

@dataclass
class Dexpi:
    """Gesamtergebnis eines parseDexpi()-Aufrufs"""
    plantInfo: PlantInfo = field(default_factory=PlantInfo)
    drawing: Drawing = field(default_factory=Drawing)
    equipments: list[Equipment] = field(default_factory=list)
    ilfs: list[ILF] = field(default_factory=list)
    pifs: list[PIF] = field(default_factory=list)
    pipingSystems: list[PipingSystem] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    ### Schnellzugriff-Indizes (werden nach dem Parsen aufgebaut)
    eqByTag: dict = field(default_factory=dict, repr=False)
    ilfByTag: dict = field(default_factory=dict, repr=False)
    pipeByTag: dict = field(default_factory=dict, repr=False)

    def __post_init__(self):
        # Indizes erst nach vollständigem Parsen sinnvoll
        pass

    def buildIndices(self):
        """Interne Tag -> Objekt-Indizes aufbauen (nach dem Parsen aufrufen)"""
        self.eqByTag = {e.tag: e for e in self.equipments}
        self.ilfByTag = {l.tag: l for l in self.ilfs}
        self.pipeByTag = {p.tag: p for p in self.pipingSystems}

    def getEquipmentByTag(self, tag: str) -> Optional[Equipment]:
        return self.eqByTag.get(tag)

    def getIlfByTag(self, tag: str) -> Optional[ILF]:
        return self.ilfByTag.get(tag)

    def getPipingSystemByTag(self, tag: str) -> Optional[PipingSystem]:
        return self.pipeByTag.get(tag)

    def getSummary(self) -> str:
        """Lesbare Kurzübersicht des Ergebnisses"""
        lines = [
            f"DEXPI-Ergebnis [{self.drawing.name}]",
            f"  Schema: {self.plantInfo.schemaVersion} | {self.plantInfo.originVersion}",
            f"  Datum: {self.plantInfo.date}",
            f"  Equipments: {len(self.equipments)}",
            f"  Messkreise: {len(self.ilfs)}",
            f"  MSR-Funktionen: {len(self.pifs)}",
            f"  Rohrsysteme: {len(self.pipingSystems)}",
        ]
        if self.errors:
            lines.append(f" FEHLER:        {len(self.errors)}")
            for err in self.errors:
                lines.append(f"    - {err}")
        return "\n".join(lines)


# ──────────────────────────────────────────────────────────────────────────
# Hilfsfunktionen
# ──────────────────────────────────────────────────────────────────────────
def getGenericAttributes(element: ET.Element, setName: str) -> dict:
    """
    Alle GenericAttribute-Einträge eines bestimmten Sets als dict zurückgeben.
    Schlüssel = Name-Attribut, Wert = Value-Attribut.

    COMOS exportiert mehrere <GenericAttributes Set="..."> je Objekt.
    Diese Funktion sammelt alle Einträge eines Sets in einem Dict
    """
    result = {}
    for gaSet in element.findall("GenericAttributes"):
        if gaSet.get("Set") == setName:
            for ga in gaSet.findall("GenericAttribute"):
                name  = ga.get("Name", "")
                value = ga.get("Value", "")
                if name:
                    result[name] = value
    return result

def getPosition(element: ET.Element) -> Optional[tuple]:
    """Grafische Position (x, y) in mm aus dem Extent/Min-Subelement lesen. Falls nicht vorhanden -> None"""
    extent = element.find("Extent")
    if extent is not None:
        minElem = extent.find("Min")
        if minElem is not None:
            try:
                return (float(minElem.get("X", 0)), float(minElem.get("Y", 0)))
            except (ValueError, TypeError):
                pass
    return None


# ──────────────────────────────────────────────────────────────────────────
# Haupt-Parser
# ──────────────────────────────────────────────────────────────────────────
def parseDexpi(filePath: str) -> Dexpi:
    """
    Eine DEXPI/Proteus-XML-Datei (Schema 4.1.1, kein XML-Namespace) parsen und ein strukturiertes Dexpi zurückgeben

    Args:
        filePath: Pfad zur .xml-Datei (COMOS Proteus-Export)

    Returns:
        Dexpi mit allen geparsten Objekten + aufgebauten Indizes

    Raises:
        FileNotFoundError: Wenn die Datei nicht existiert
        ET.ParseError: Wenn die XML-Datei fehlerhaft ist

    Hinweis zur Sicherheit:
        Für produktive Umgebungen empfiehlt sich defusedxml statt xml.etree.ElementTree (Schutz gegen XXE-Angriffe):
            from defusedxml.ElementTree import parse as safeParse
    """
    path = Path(filePath)
    if not path.exists():
        raise FileNotFoundError(f"DEXPI file not found: {filePath}")

    result = Dexpi()

    ### BOM-sicheres Parsen: COMOS exportiert UTF-8 mit BOM (\xef\xbb\xbf)
    ### ET.parse() kann damit umgehen, aber wir lesen explizit um sicher zu sein.
    try:
        tree = safeParse(path)
        root = tree.getroot()
    except ET.ParseError as e:
        result.errors.append(f"XML parsing error: {e}")
        return result

    ### Sicherheitsprüfung: Root muss PlantModel sein
    if root.tag != "PlantModel":
        result.errors.append(
            f"Unexpected root element '{root.tag}', expected 'PlantModel'."
        )
        return result

    ### Teilparser aufrufen
    parsePlantInfo(root, result)
    parseDrawing(root, result)
    parseEquipments(root, result)
    parsePifs(root, result)
    parseIlfs(root, result)
    parsePipingSystems(root, result)

    ### Schnellzugriff-Indizes aufbauen
    result.buildIndices()

    return result


# ──────────────────────────────────────────────────────────────────────────
# Teilparser
# ──────────────────────────────────────────────────────────────────────────
def parsePlantInfo(root: ET.Element, result: Dexpi):
    """PlantInformation -> PlantInfo"""
    pi = root.find("PlantInformation")
    if pi is None:
        result.errors.append("PlantInformation-Element not found")
        return

    info = result.plantInfo
    info.schemaVersion = pi.get("SchemaVersion", "")
    info.application = pi.get("Application", "")
    info.appVersion = pi.get("ApplicationVersion", "")
    info.originSystem = pi.get("OriginatingSystem", "")
    info.originVersion = pi.get("OriginatingSystemVersion", "")
    info.date = pi.get("Date", "")

    uom = pi.find("UnitsOfMeasure")
    if uom is not None:
        info.units = dict(uom.attrib)

def parseDrawing(root: ET.Element, result: Dexpi):
    """Drawing parsen"""
    drw = root.find("Drawing")
    if drw is None:
        return

    result.drawing.name = drw.get("Name", "")
    result.drawing.type = drw.get("Type", "")
    result.drawing.title = drw.get("Title", "")

def parseEquipments(root: ET.Element, result: Dexpi):
    """Equipment-Elemente parsen. Suche direkt im Root UND im ShapeCatalogue (COMOS exportiert Symboldefinitionen dort, die eigentlichen Instanzen im Root)"""
    for eq in root.iter("Equipment"):
        eqId = eq.get("ID", "")
        eqClass = eq.get("ComponentClass", "")
        uri = eq.get("ComponentClassURI", "")
        name = eq.get("ComponentName", "")
        eqType = eq.get("ComponentType", "")
        status = eq.get("Status", "")

        connections = []
        cp = eq.find("ConnectionPoints")
        if cp is not None:
            for node in cp.findall("Node"):
                nodeName = node.get("Name", "")
                if nodeName and nodeName != "Origin":
                    connections.append(nodeName)

        ### COMOS-GenericAttributes: Set "ComosProperties" enthält Description, FullName, ComosClass usw.
        comosProps = getGenericAttributes(eq, "ComosProperties")

        equipment = Equipment(
            id = eqId,
            tag = name,
            componentClass = eqClass,
            classUri = uri,
            componentType=eqType,
            status = status,
            position = getPosition(eq),
            connections = connections,
            attributes = comosProps,
        )
        result.equipments.append(equipment)

def parsePifs(root: ET.Element, result: Dexpi):
    """
    ProcessInstrumentationFunction-Elemente (die grafischen Kreissymbole im R&I-Fließbild) parsen
    Sie werden via Association mit InstrumentationLoopFunction verknüpft
    """
    ### Direkte Kinder des Root (Instanzen)
    for pif in root.findall("ProcessInstrumentationFunction"):
        addPIF(pif, result)

    ### ShapeCatalogue enthält ebenfalls PIF-Definitionen
    shapeCatalogue = root.find("ShapeCatalogue")
    if shapeCatalogue is not None:
        for pif in shapeCatalogue.findall("ProcessInstrumentationFunction"):
            addPIF(pif, result)

def addPIF(elem: ET.Element, result: Dexpi):
    """Einzelnes ProcessInstrumentationFunction-Element verarbeiten"""
    pif = PIF(
        id=elem.get("ID", ""),
        componentName=elem.get("ComponentName", ""),
        classUri=elem.get("ComponentClassURI", ""),
        componentType=elem.get("ComponentType", ""),
        status=elem.get("Status", ""),
        position=getPosition(elem),
    )
    result.pifs.append(pif)

def parseIlfs(root: ET.Element, result: Dexpi):
    """
    InstrumentationLoopFunction -> ILF
    Direkte Kinder des Root UND im Drawing-Element suchen
    'pifIds' werden aus Association-Elementen gelesen:
        <Association Type="is a collection including" ItemID="XMP_12"/>
    """
    for ilfElem in root.iter("InstrumentationLoopFunction"):
        ilfId = ilfElem.get("ID", "")
        tagName = ilfElem.get("TagName", "")

        comosProps = getGenericAttributes(ilfElem, "ComosProperties")
        posData = getGenericAttributes(ilfElem, "Positionsdaten")

        ### PersistentID (COMOS-interne UID)
        pidElem = ilfElem.find("PersistentID")
        persistentId = pidElem.get("Identifier", "") if pidElem is not None else ""

        ### Verknüpfte MSR-Funktionen
        pifIds = [
            assoc.get("ItemID", "")
            for assoc in ilfElem.findall("Association")
            if assoc.get("Type") == "is a collection including"
        ]

        ilf = ILF(
            id=ilfId,
            tag=tagName,
            function=posData.get("Komplette Funktion", ""),
            description=comosProps.get("Description", ""),
            fullName=comosProps.get("FullName", ""),
            persistentId=persistentId,
            pifIds=[p for p in pifIds if p],
            attributes={**comosProps, **posData},
        )
        result.ilfs.append(ilf)

def parsePipingSystems(root: ET.Element, result: Dexpi):
    """
    PipingNetworkSystem -> PipingSystem
    Jedes PNS enthält genau ein PipingNetworkSegment (in dieser Datei)
    Prozessdaten (Medium, Aggregatzustand) aus Set="Prozessdaten"
    Rohrleitungslistendaten aus Set="Rohrleitungsliste"
    """
    for pns in root.findall("PipingNetworkSystem"):
        pnsId = pns.get("ID", "")
        tag   = pns.get("TagName", "")

        sysData = getGenericAttributes(pns, "Systemdaten")
        procData = getGenericAttributes(pns, "Prozessdaten")
        pipeData = getGenericAttributes(pns, "Rohrleitungsliste")
        comosProps = getGenericAttributes(pns, "ComosProperties")

        # PipingNetworkSegment (enthält die eigentliche Rohrklasse/DN/PN)
        seg = pns.find("PipingNetworkSegment")
        segmentId = seg.get("ID", "") if seg is not None else ""

        # Nennweite, Nenndruck und Rohrklasse kommen aus dem Segmentnoder aus den Rohrleitungsliste-Links
        # In der HC10-Datei sind diese Werte in den Link-Feldern definiert, aber noch nicht mit konkreten Werten befüllt (Felder zeigen nur Typ)
        # Alles in 'attributes' zur Weiterverarbeitung speichern
        allAttributes = {**comosProps, **sysData, **procData, **pipeData}

        ps = PipingSystem(
            id=pnsId,
            tag=tag,
            medium=procData.get("Medium", ""),
            segmentId=segmentId,
            attributes=allAttributes,
        )
        result.pipingSystems.append(ps)


# ──────────────────────────────────────────────────────────────────────────
# CLI-Test
# ──────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python dexpiparser.py <xml path>")
        sys.exit(1)

    result = parseDexpi(sys.argv[1])
    print(result.getSummary())

    print("\n--- Equipments ---")
    for eq in result.equipments[:5]:
        print(f"  [{eq.id}] {eq.componentClass:40s} Tag={eq.tag}")

    print("\n--- Measurement circuits ---")
    for loop in result.ilfs:
        print(f"  [{loop.id}] {loop.tag:15s} Function={loop.function:5s} Description={loop.description}")

    print("\n--- Piping systems ---")
    for pipe in result.pipingSystems:
        print(f"  [{pipe.id}] {pipe.tag:8s} Medium={pipe.medium}")
