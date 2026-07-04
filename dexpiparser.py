"""
dexpiparser.py
===============
Parser für DEXPI/ProteusXML-Dateien (Schema-Version 4.1.1).
Zugeschnitten auf COMOS 10.5-Exporte der HC10-Anlage.

Getestete Datei: HC10_2026-03-31_RI (Proteus XML 4.1.1, kein Namespace)
Erzeugendes System: SIEMENS COMOS 10.5.0.0.0

Struktur der Eingabedatei
--------------------------
PlantModel
|-- PlantInformation                -> Metadaten (Version, Datum, System)
|-- Drawing                         -> Zeichnungsname, Labels
|-- Equipment                       -> Geräte (Pumpe, Behälter, Wärmetauscher, etc.)
|   |__ Nozzle                      -> Stutzen des Equipments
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
from pathlib import Path
from typing import Optional
from dexpimodel import (PlantInfo, Label, Drawing, Line, Nozzle, Equipment, ILF, PIF, PNSystem, PNSegment, Dexpi)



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
    """Grafische Position (x, y, z) in mm aus dem Position/Location-Subelement lesen. Falls nicht vorhanden -> (0,0,0)"""
    position = element.find("Position")
    if position is not None:
        location = position.find("Location")
        if location is not None:
            try:
                return (float(location.get("X", 0)), float(location.get("Y", 0)), float(location.get("Z", 0)))
            except (ValueError, TypeError):
                pass
    return (0,0,0)

def parseLine(lineElem: ET.Element) -> Line:
    """Ein einzelnes grafisches <Line>-Element in ein Line-Objekt umwandeln.

    Liest das <Presentation>-Kind (Darstellungsattribute) und alle <Coordinate>-Kinder
    (Geometriepunkte). Zusätzlich werden alle XML-Attribute des <Line>-Elements roh
    übernommen, sodass auch nicht explizit modellierte Attribute erhalten bleiben.
    """
    presentation = {}
    pres = lineElem.find("Presentation")
    if pres is not None:
        presentation = dict(pres.attrib)
 
    coordinates = []
    for coord in lineElem.findall("Coordinate"):
        try:
            coordinates.append((
                float(coord.get("X", 0)),
                float(coord.get("Y", 0)),
                float(coord.get("Z", 0)),
            ))
        except (ValueError, TypeError):
            pass
 
    return Line(
        lineId=lineElem.get("ID", ""),
        presentation=presentation,
        coordinates=coordinates,
        attributes=dict(lineElem.attrib),
    )

def parseLines(parent: ET.Element) -> list:
    """Alle direkten <Line>-Kinder eines Elements (Equipment/Nozzle) parsen.

    Bewusst nur DIREKTE Kinder (findall), damit Linien verschachtelter Nozzles
    oder Sub-Equipments nicht doppelt erfasst werden - diese werden bei der
    jeweiligen Verarbeitung dieser Kinder gelesen.
    """
    return [parseLine(le) for le in parent.findall("Line")]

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

    ### BOM(Byte Order Mark)-sicheres Parsen: COMOS exportiert UTF-8 mit BOM (\xef\xbb\xbf)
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
    parsePIFs(root, result)
    parseILFs(root, result)
    parsePNSystems(root, result)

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
    info.systemVendor = pi.get("OriginatingSystemVendor", "")
    info.originSystem = pi.get("OriginatingSystem", "")
    info.originVersion = pi.get("OriginatingSystemVersion", "")
    info.date = pi.get("Date", "")
    info.time = pi.get("Time", "")
    info.is3D = pi.get("Is3D", "")
    info.discipline = pi.get("Discipline", "")

    uom = pi.find("UnitsOfMeasure")
    if uom is not None:
        info.units = dict(uom.attrib)

def parseDrawing(root: ET.Element, result: Dexpi):
    """Drawing parsen"""
    drw = root.find("Drawing")
    if drw is None:
        return

    result.drawing.name = drw.get("Name", "")
    result.drawing.drawingType = drw.get("Type", "")
    result.drawing.title = drw.get("Title", "")

    ### Labels parsen
    for labelElem in drw.findall("Label"):
        label = Label(
            labelId=labelElem.get("ID", ""),
            componentClass=labelElem.get("ComponentClass", ""),
            classUri=labelElem.get("ComponentClassURI", ""),
            componentName=labelElem.get("ComponentName", ""),
            position=getPosition(labelElem)
        )
        result.drawing.labels.append(label)

def parseEquipments(root: ET.Element, result: Dexpi):
    """Equipment-Elemente parsen - inklusive grafischer <Line>-Elemente und Hierarchie.
 
    Equipments können andere Equipments enthalten (DEXPI-Dekomposition). Damit die
    Eltern-Kind-Beziehung nicht verloren geht, werden die Equipments hierarchisch
    geparst: jedes Equipment erhält seine direkt enthaltenen Equipments in
    'subEquipments' und einen 'parentId'-Verweis.
 
    Die flache Liste result.equipments enthält weiterhin alle Equipments (Top-Level
    und verschachtelte) - dieselben Objektinstanzen, die auch in 'subEquipments'
    referenziert werden. So bleiben bestehende Konsumenten (Indizes, AAS-Export)
    unverändert funktionsfähig.
    """
    # Eltern-Zuordnung aufbauen (ElementTree kennt keine Eltern-Zeiger)
    parentMap = {child: parent for parent in root.iter() for child in parent}
 
    for eq in root.iter("Equipment"):
        parent = parentMap.get(eq)
        # Nur Top-Level-Equipments hier starten; verschachtelte werden rekursiv erfasst
        if parent is None or parent.tag != "Equipment":
            parseOneEquipment(eq, result, parentId=None)

def parseOneEquipment(eq: ET.Element, result: Dexpi, parentId: Optional[str]) -> Equipment:
    """Ein einzelnes Equipment (mit Nozzles, Linien und Sub-Equipments) verarbeiten"""
    eqId = eq.get("ID", "")
    eqTag = eq.get("TagName", "")
    eqClass = eq.get("ComponentClass", "")
    eqUri = eq.get("ComponentClassURI", "")
    eqName = eq.get("ComponentName", "")
    eqType = eq.get("ComponentType", "")
    eqStatus = eq.get("Status", "")
    comosProps = getGenericAttributes(eq, "ComosProperties")
    technicalData = getGenericAttributes(eq, "TechnischeDaten")
    # prozessData = getGenericAttributes(eq, "Prozessdaten")
    # proteusData = getGenericAttributes(eq, "Proteus")
    # anschluss = getGenericAttributes(eq, "Anschluss")
    # montage = getGenericAttributes(eq, "Montageschlüssel")
    allAttributes = {**comosProps, **technicalData}

    connections = []
    cp = eq.find("ConnectionPoints")
    if cp is not None:
        for node in cp.findall("Node"):
            nodeName = node.get("Name", "")
            nodeId = node.get("ID", "")
            if nodeName:# and nodeName != "Origin":
                connections.append(nodeId)

    nozzles = []
    for nozzleElem in eq.findall("Nozzle"):
        nozzleComos = getGenericAttributes(nozzleElem, "ComosProperties")
        nozzleGraphical = getGenericAttributes(nozzleElem, "GrafischeOptionen")
        # nozzleProcess = getGenericAttributes(nozzleElem, "Prozessdaten")
        nozzleAttributes = {**nozzleComos, **nozzleGraphical}
        nozzleTagName = nozzleComos.get("Name", "")
        if nozzleTagName:
            nozzles.append(Nozzle(
                nozzleId=nozzleElem.get("ID", ""),
                tagName=nozzleTagName,
                componentClass=nozzleElem.get("ComponentClass", ""),
                classUri=nozzleElem.get("ComponentClassURI", ""),
                componentName=nozzleElem.get("Name", ""),
                componentType=nozzleElem.get("ComponentType", ""),
                status=nozzleElem.get("Status", ""),
                isVirtual=nozzleElem.get("IsVirtual", ""), 
                attributes=nozzleAttributes,
                lines=parseLines(nozzleElem)
            ))

    equipment = Equipment(
        eqId=eqId,
        tagName=eqTag,
        componentClass=eqClass,
        classUri=eqUri,
        componentName=eqName,
        componentType=eqType,
        status=eqStatus,
        position=getPosition(eq),
        connections=connections,
        nozzles=[n for n in nozzles],
        attributes=allAttributes,
        lines=parseLines(eq),
        parentId=parentId
    )
    result.equipments.append(equipment)

    # Direkt enthaltene Equipments rekursiv verarbeiten (Dekomposition)
    for childEq in eq.findall("Equipment"):
        sub = parseOneEquipment(childEq, result, parentId=eqId)
        equipment.subEquipments.append(sub)
 
    return equipment

def parsePIFs(root: ET.Element, result: Dexpi):
    """
    ProcessInstrumentationFunction-Elemente (die grafischen Kreissymbole im R&I-Fließbild) parsen
    Sie werden via Association mit InstrumentationLoopFunction verknüpft
    """
    for pif in root.findall("ProcessInstrumentationFunction"):
        addPIF(pif, result)

    ### ShapeCatalogue enthält ebenfalls PIF-Definitionen
    shapeCatalogue = root.find("ShapeCatalogue")
    if shapeCatalogue is not None:
        for pif in shapeCatalogue.findall("ProcessInstrumentationFunction"):
            addPIF(pif, result)

def addPIF(elem: ET.Element, result: Dexpi):
    """Einzelnes ProcessInstrumentationFunction-Element verarbeiten"""
    comosProps = getGenericAttributes(elem, "ComosProperties")
    functionData = getGenericAttributes(elem, "Funktionsdaten")
    allAttributes = {**comosProps, **functionData}

    pif = PIF(
        pifId=elem.get("ID", ""),
        tagName=elem.get("TagName", ""),
        componentClass=elem.get("ComponentClass"),
        componentName=elem.get("ComponentName", ""),
        classUri=elem.get("ComponentClassURI", ""),
        componentType=elem.get("ComponentType", ""),
        status=elem.get("Status", ""),
        position=getPosition(elem),
        attributes=allAttributes
    )
    result.pifs.append(pif)

def parseILFs(root: ET.Element, result: Dexpi):
    """
    InstrumentationLoopFunction -> ILF
    Direkte Kinder des Root UND im Drawing-Element suchen
    'pifIds' werden aus Association-Elementen gelesen:
        <Association Type="is a collection including" ItemID="XMP_12"/>
    """
    for ilfElem in root.iter("InstrumentationLoopFunction"):

        comosProps = getGenericAttributes(ilfElem, "ComosProperties")
        posData = getGenericAttributes(ilfElem, "Positionsdaten")
        allAttributes = {**comosProps, **posData}

        ### Verknüpfte MSR-Funktionen
        pifIds = [
            assoc.get("ItemID", "")
            for assoc in ilfElem.findall("Association")
            if assoc.get("Type") == "is a collection including"
        ]

        ilf = ILF(
            ilfId=ilfElem.get("ID", ""),
            tagName=ilfElem.get("TagName", ""),
            componentClass=ilfElem.get("ComponentClass", ""),
            classUri=ilfElem.get("ComponentClassURI", ""),
            status=ilfElem.get("Status", ""),
            pifIds=[p for p in pifIds if p],
            attributes=allAttributes,
        )
        result.ilfs.append(ilf)

def parsePNSystems(root: ET.Element, result: Dexpi):
    """PipingNetworkSystem -> PNSystem inkl. aller enthaltenen PipingNetworkSegment(e)"""
    for pns in root.findall("PipingNetworkSystem"):
        sysData = getGenericAttributes(pns, "Systemdaten")
        procData = getGenericAttributes(pns, "Prozessdaten")
        pipeData = getGenericAttributes(pns, "Rohrleitungsliste")
        comosProps = getGenericAttributes(pns, "ComosProperties")
        allAttributes = {**comosProps, **sysData, **procData}

        ps = PNSystem(
            pnsId=pns.get("ID", ""),
            tagName=pns.get("TagName", ""),
            componentClass=pns.get("ComponentClass", ""),
            classUri=pns.get("ComponentClassURI", ""),
            status=pns.get("Status", ""),
            attributes=allAttributes,
        )

        for seg in pns.findall("PipingNetworkSegment"):
            segment = parseOneSegment(seg)
            ps.segments.append(segment)
            result.pnSegments.append(segment)
        result.pnSystems.append(ps)

def parseOneSegment(seg: ET.Element) -> PNSegment:
    """Ein einzelnes PipingNetworkSegment in ein PNSegment-Objekt umwandeln"""
    comosProps = getGenericAttributes(seg, "ComosProperties")
    sysData    = getGenericAttributes(seg, "Systemdaten")
    procData   = getGenericAttributes(seg, "Prozessdaten")
    allAttributes = {**comosProps, **sysData, **procData}
 
    return PNSegment(
        segId=seg.get("ID", ""),
        tagName=seg.get("TagName", ""),
        componentClass=seg.get("ComponentClass", ""),
        classUri=seg.get("ComponentClassURI", ""),
        status=seg.get("Status", ""),
        fromEquipment=sysData.get("Von Equipment", ""),
        toEquipment=sysData.get("Zu Equipment", ""),
        medium=procData.get("Medium", ""),
        attributes=allAttributes,
    )


# ──────────────────────────────────────────────────────────────────────────
# Hauptmethode
# ──────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    import argparse
    import textwrap
    
    ap = argparse.ArgumentParser(description=textwrap.dedent('''\
        DEXPI Parser for parsing data from a DEXPI file (ProteusXml)
        Usage: python %(prog)s [-h] [-s <Name of the output file>.json] [-n] <Path to the DEXPI file>
        '''), usage='python %(prog)s --help for more information', formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument('xmlPath', help='<Path to the DEXPI file>')
    ap.add_argument('-s', '--json', metavar='DEXPI_File.json', help='Save results as JSON')
    ap.add_argument('-n', '--no-summary', action='store_true', help='Hide Summary')
    args = ap.parse_args()

    try:
        result = parseDexpi(args.xmlPath)
    except FileNotFoundError as e:
        print(f"\n[Aborting] {e}")
        sys.exit(1)
    
    if not args.no_summary:
        print(result.getSummary())
 
    if args.json:
        result.exportJson(args.json)