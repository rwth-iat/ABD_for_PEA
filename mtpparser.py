"""
mtpparser.py
===============
    Parser für MTP-Dateien (Module Type Package, AutomationML / .aml).
    Liest Instanzen, Services, Prozeduren und HMI-Layouts aus einer AML-Datei
    und schreibt die Daten direkt in ein übergebenes Pea-Objekt.

    Schnittstelle
    -------------
        from mtpparser import parseMtp
 
        pea = Pea()
        parseMtp(amlPath, pea)
 
    Parameter
    ---------
        amlPath: str | Path
            Pfad zur .aml-Datei
        pea: Pea
            Zielobjekt - wird direkt befüllt (kein Rückgabewert)
    
    Standalone-Nutzung (Terminal)
    -----------------------------
        python mtpparser.py <Hier kommt der Pfad zur MTP-Datei>
 
        Optionen:
            -s, --json <ausgabedatei.json>  Geparste Daten als JSON speichern
            -n, --no-summary                Zusammenfassung im Terminal anzeigen (Standard)
 
    Abhängigkeiten
    --------------
        pip install defusedxml
"""

from defusedxml.ElementTree import parse, fromstring
from dataclasses import dataclass, field
from typing import Union, Optional
from unit_map import UNIT_MAP
from pathlib import Path
from peamodel import Pea
from mtpmodel import *
import zipfile
# import io
import json

import shutil
TERMINAL_WIDTH = 65 # shutil.get_terminal_size().columns


# ──────────────────────────────────────────────────────────────────────────────
# Konstanten
# ──────────────────────────────────────────────────────────────────────────────
NAMESPACE = "{http://www.dke.de/CAEX}"

INSTANCE_SKIP_PATHS = {
    "MTPDataObjectSUCLib/DataAssembly/PeaElement/PeaInformationLabel",
    "MTPDataObjectSUCLib/DataAssembly/PeaElement/WebServerUrlInfo",
    "MTPDataObjectSUCLib/DataAssembly/ServiceElement/ProcedureHealthView",
}

INSTANCE_SKIP_NAMES = {"InstanceList", "Instances"}

INSTANCE_ATTRIBUTES = {
    "WQC", "OSLevel", "CommandInfo", "CommandOp", "CommandInt", "CommandExt", "ProcedureOp","ProcedureInt",
    "ProcedureExt", "StateCur", "CommandEn", "ProcedureCur", "ProcedureReq", "PosTextID", "InteractQuestionID",
    "InteractAnswerID", "InteractAddInfo", "StateChannel", "StateOffAut", "StateOpAut", "StateAutAut", "StateOffOp",
    "StateOpOp", "StateAutOp", "StateOpAct", "StateAutAct", "StateOffAct", "SrcChannel", "SrcExtAut", "SrcIntAut",
    "SrcExtOp", "SrcIntOp","SrcIntAct", "SrcExtAct", "ProcParamApplyEn", "ProcParamApplyExt", "ProcParamApplyOp",
    "ProcParamApplyInt", "ConfigParamApplyEn", "ConfigParamApplyExt", "ConfigParamApplyOp", "ConfigParamApplyInt",
    "ReportValueFreeze", "ApplyEn", "ApplyExt", "ApplyOp", "ApplyInt", "Sync", "VExt", "VInt", "VOp", "VReq", "VFbk",
    "VOut", "V", "Pos", "Ctrl", "FwdCtrl", "RevCtrl", "VSclMin", "VSclMax", "VMin", "VMax", "VUnit"
}

SERVICE_KEYS = [
    "CommandEn", "CommandExt", "CommandInt", "CommandOp",
    "ConfigParamApplyEn", "ConfigParamApplyExt", "ConfigParamApplyInt", "ConfigParamApplyOp",
    "InteractAddInfo", "InteractAnswerID", "InteractQuestionID", "OSLevel", "PosTextID",
    "ProcParamApplyEn", "ProcParamApplyExt", "ProcParamApplyInt", "ProcParamApplyOp",
    "ProcedureCur", "ProcedureExt", "ProcedureInt", "ProcedureOp", "ProcedureReq",
    "ReportValueFreeze", "SrcChannel", "SrcExtAct", "SrcExtAut", "SrcExtOp",
    "SrcIntAct", "SrcIntAut", "SrcIntOp", "StateAutAct", "StateAutAut", "StateAutOp",
    "StateChannel", "StateCur", "StateOffAct", "StateOffAut", "StateOffOp",
    "StateOpAct", "StateOpAut", "StateOpOp"
]

# HMI-Pfade zu Builder-Funktionen
HMI_VISUAL_PATH = "MTPHMISUCLib/VisualObject"
HMI_JUNCTION = "MTPHMISUCLib/TopologyObject/Junction"
HMI_SINK = "MTPHMISUCLib/TopologyObject/Termination/Sink"
HMI_SOURCE = "MTPHMISUCLib/TopologyObject/Termination/Source"
HMI_PIPE = "MTPHMISUCLib/Connection/Pipe"
HMI_MLINE = "MTPHMISUCLib/Connection/MeasurementLine"
HMI_FLINE = "MTPHMISUCLib/Connection/FunctionLine"
HMI_NOZZLE = "MTPHMISUCLib/PortObject/Nozzle"
HMI_LOGPORT = "MTPHMISUCLib/PortObject/LogicalPort"
HMI_MEASPOINT = "MTPHMISUCLib/PortObject/MeasurementPoint"


# ──────────────────────────────────────────────────────────────────────────
# Hilfsfunktion
# ──────────────────────────────────────────────────────────────────────────
def getUnit(unitNr: int) -> str: 
    """Einheit zurückgeben, die der Kennung entspricht"""
    return UNIT_MAP.get(unitNr, f"Unbekannte Einheit ({unitNr})")

def attr(node, name: str) -> Optional[str]:
    """Entweder Value oder DefaultValue lesen. None zurückgeben wenn beide fehlen"""
    return (
        node.findtext(f".//{NAMESPACE}Attribute[@Name='{name}']/{NAMESPACE}Value")
        or node.findtext(f".//{NAMESPACE}Attribute[@Name='{name}']/{NAMESPACE}DefaultValue")
    )

def attrDirect(node, name: str) -> Optional[str]:
    """Wie attr, aber nur direkte Kind-Attribute werden gelesen (Kein .//)"""
    return (
        node.findtext(f"{NAMESPACE}Attribute[@Name='{name}']/{NAMESPACE}Value")
        or node.findtext(f"{NAMESPACE}Attribute[@Name='{name}']/{NAMESPACE}DefaultValue")
    )

def attrInt(node, name: str, parent=None) -> Optional[int]:
    """attr als int, mit optionalem Fallback auf direktes Kind"""
    raw = attr(node, name) if parent is None else (
        parent.findtext(f"{NAMESPACE}Value") or parent.findtext(f"{NAMESPACE}DefaultValue")
    )
    return int(raw) if raw is not None else None


# ──────────────────────────────────────────────────────────────────────────────
# Ports-Builder
# ──────────────────────────────────────────────────────────────────────────────
def builPort(pn, portPath: str = HMI_NOZZLE) -> Port:
    """Port-Objekt aus einem Nozzle / LogicalPort / MeasurementPoint aufbauen"""
    port = Port()
    port.name = pn.get("Name")
    port.x = attr(pn, "X")
    port.y = attr(pn, "Y")
    if portPath == HMI_NOZZLE:
        connector = pn.find(f".//ExternalInterface[@Name='Connector']")
        port.connectId = connector.get("ID") if connector is not None else None
    return port

def buildPorts(node, portPath: str = HMI_NOZZLE) -> list:
    """Alle Ports eines Knotens sammeln"""
    return [builPort(pn, portPath) for pn in node.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='{portPath}']")]


# ──────────────────────────────────────────────────────────────────────────────
# HMI-Objekt-Builder
# ──────────────────────────────────────────────────────────────────────────────
def buildVisualObject(node, pea: Pea) -> VisualObject:
    v = VisualObject()
    v.name = node.get("Name")
    v.width = attr(node, "Width")
    v.height = attr(node, "Height")
    v.x = attr(node, "X")
    v.y = attr(node, "Y")
    v.zIndex = attr(node, "ZIndex")
    v.rotation = attr(node, "Rotation")
    v.eClassVers = attr(node, "eClassVersion")
    v.eClassClass = attr(node, "eClassClassificationClass")
    v.eClassIRDI = attr(node, "eClassIRDI")
    v.refId = attr(node, "RefID")
    v.refInst = pea.getInstance(instId=v.refId)
    v.ports = buildPorts(node, HMI_NOZZLE)
    return v

def buildJunction(node) -> Junction:
    j = Junction()
    j.name = node.get("Name")
    j.x = attr(node, "X")
    j.y = attr(node, "Y")
    j.zIndex = attr(node, "ZIndex")
    j.ports = buildPorts(node, HMI_NOZZLE)
    return j

def buildSink(node) -> Sink:
    s = Sink()
    s.name = node.get("Name")
    s.x = attr(node, "X")
    s.y = attr(node, "Y")
    s.zIndex = attr(node, "ZIndex")
    s.termId = attr(node, "TermID")
    s.ports = buildPorts(node, HMI_NOZZLE)
    return s

def buildSource(node) -> Sink:
    s = Source()
    s.name = node.get("Name")
    s.x = attr(node, "X")
    s.y = attr(node, "Y")
    s.zIndex = attr(node, "ZIndex")
    s.termId = attr(node, "TermID")
    s.ports = buildPorts(node, HMI_NOZZLE)
    return s

def buildPipe(node) -> Pipe:
    p = Pipe()
    p.name = node.get("Name")
    p.direct = attr(node, "Directed")
    p.edgePath = attr(node, "Edgepath")
    p.zIndex = attr(node, "ZIndex")
    p.ports =buildPorts(node, HMI_NOZZLE)
    return p

def buildMeasurementLine(node) -> Line:
    l = Line()
    l.type = "Measurement Line"
    l.name = node.get("Name")
    l.edgePath = attr(node, "Edgepath")
    l.zIndex = attr(node, "ZIndex")
    l.ports = buildPorts(node, HMI_MEASPOINT)
    return l
 
def buildFunctionLine(node) -> Line:
    l = Line()
    l.type = "Function Line"
    l.name = node.get("Name")
    l.edgePath = attr(node, "Edgepath")
    l.ports = buildPorts(node, HMI_LOGPORT)
    return l


# ──────────────────────────────────────────────────────────────────────────────
# HMI-Kinder verteilen
# ──────────────────────────────────────────────────────────────────────────────
def parseHMIChildren(hmiNode, hmi: HMI, pea: Pea) -> None:
    """Breite / Höhe / Hierarchie und alle grafischen Objekte eines HMI-Knotens lesen"""
    for child in hmiNode:
        tag = child.tag
        path = child.get("RefBaseSystemUnitPath", "")

        if tag == f"{NAMESPACE}Attribute":
            name = child.get("Name")
            v = child.findtext(f"{NAMESPACE}Value")
            d = child.findtext(f"{NAMESPACE}DefaultValue")
            val = v if v is not None else d
            if name == "Width" and val: hmi.width = int(val)
            elif name == "Height" and val: hmi.height = int(val)
            elif name == "HierarchyLevel" and val: hmi.hierarchy = val
        
        elif tag == f"{NAMESPACE}InternalElement":
            if path == HMI_VISUAL_PATH: hmi.visuals.append(buildVisualObject(child, pea))
            elif path == HMI_JUNCTION: hmi.junctions.append(buildJunction(child))
            elif path == HMI_SINK: hmi.sinks.append(buildSink(child))
            elif path == HMI_SOURCE: hmi.sources.append(buildSource(child))
            elif path == HMI_PIPE: hmi.pipes.append(buildPipe(child))
            elif path == HMI_MLINE: hmi.lines.append(buildMeasurementLine(child))
            elif path == HMI_FLINE: hmi.lines.append(buildFunctionLine(child))

        elif tag == f"{NAMESPACE}InternalLink":
            hmi.links.append((child.get("RefPartnerSideA"), child.get("RefPartnerSideB")))


# ──────────────────────────────────────────────────────────────────────────────
# Abschnitts-Parser
# ──────────────────────────────────────────────────────────────────────────────
def parseModuleTypePackage(node, pea: Pea) -> None:
    firstElem = node.find(f"{NAMESPACE}InternalElement")
    if firstElem is not None:
        pea.nameMtp(name=firstElem.get("Name"))
 
    for gchild in node.iter(f"{NAMESPACE}InternalElement"):
        if gchild.get("Name") not in ["CommunicationSet", "Communication"]:
            continue
 
        # Interface-Lookup aufbauen
        interfaceLookup = {
            ext.get("ID"): ext.findtext(f"{NAMESPACE}Attribute[@Name='Identifier']/{NAMESPACE}Value")
            for ext in gchild.findall(f".//{NAMESPACE}ExternalInterface")
            if ext.get("ID")
        }
 
        for child in gchild:
            if child.get("Name") in ["InstanceList", "Instances"]:
                parseInstances(child, pea, interfaceLookup)
            elif child.get("Name") in ["SourceList", "Sources"]:
                pea.addUrl(url=child.findtext(f".//*[@Name='Endpoint']/{NAMESPACE}Value"))
                pea.namespace = child.findtext(f".//*[@Name='Namespace']/{NAMESPACE}Value")
 
 
def parseInstances(node, pea: Pea, interfaceLookup: dict) -> None:
    for instNode in node.iter(f"{NAMESPACE}InternalElement"):
        if instNode.get("Name") in INSTANCE_SKIP_NAMES:
            continue
        if instNode.get("RefBaseSystemUnitPath") in INSTANCE_SKIP_PATHS:
            continue
 
        inst = Instance(name=instNode.get("Name"), id=instNode.get("ID"))
 
        for attrNode in instNode.iter(f"{NAMESPACE}Attribute"):
            name = attrNode.get("Name")
            val = attrNode.findtext(f"{NAMESPACE}Value")
            defaultVal = attrNode.findtext(f"{NAMESPACE}DefaultValue")
 
            if name == "RefID":
                inst.addRefId(val)
            elif name in INSTANCE_ATTRIBUTES:
                inst.paramElem[name]["ID"]      = interfaceLookup.get(val)
                inst.paramElem[name]["Default"] = defaultVal
                if   name == "VReq" and defaultVal: inst.default  = float(defaultVal)
                elif name == "VMin" and defaultVal: inst.addMin(float(defaultVal))
                elif name == "VMax" and defaultVal: inst.addMax(float(defaultVal))
                elif name == "VUnit" and defaultVal:
                    uid = int(defaultVal)
                    inst.unitval = uid
                    inst.addUnit(getUnit(uid))
 
        pea.addInstance(inst)
 
 
def parseServices(node, pea: Pea) -> None:
    for gchild in node:
        if gchild.tag != f"{NAMESPACE}InternalElement":
            continue
 
        refId = gchild.findtext(f"./{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")
        inst = pea.getInstance(instId=refId)
 
        serv = Service()
        serv.name = gchild.get("Name")
        serv.id = gchild.get("ID")
        serv.refId = refId
        if inst is not None:
            for key in SERVICE_KEYS:
                serv.paramElem[key] = inst.paramElem[key]
        pea.addService(serv)
 
        for ggchild in gchild:
            if ggchild.tag != f"{NAMESPACE}InternalElement":
                continue
 
            proc = Procedure(name=ggchild.get("Name"), id=ggchild.findtext(f"./{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value"))
            proc.serviceId = serv.id
            serv.procedures.append(proc)
            pea.procedures.append(proc)
 
            for paramNode in ggchild:
                if paramNode.tag == f"{NAMESPACE}InternalElement":
                    for refNode in paramNode.iter(f"{NAMESPACE}Attribute"):
                        if refNode.get("Name") == "RefID":
                            refVal = refNode.findtext(f"{NAMESPACE}Value")
                            if pea.hasInstance(refVal):
                                proc.addParameter(pea.getInstance(refVal))
                elif paramNode.tag == f"{NAMESPACE}Attribute":
                    if   paramNode.get("Name") == "IsSelfCompleting":
                        proc.setSelfCompleting(paramNode.findtext(f"{NAMESPACE}Value"))
                    elif paramNode.get("Name") == "ProcedureID":
                        raw = paramNode.findtext(f"{NAMESPACE}Value")
                        if raw is not None:
                            proc.procId = int(raw)
 

def parseHMI(node, pea: Pea) -> None:
    pictures = node.findall(".//*[@RefBaseSystemUnitPath='MTPHMISUCLib/Picture']")
    if not pictures:
        return
 
    if len(pictures) == 1:
        # HC2040: ein Bild, immer RI
        hmi = HMI()
        hmi.type = "RI_Fliessbild"
        parseHMIChildren(pictures[0], hmi, pea)
        pea.hmis.append(hmi)
    else:
        # PEA: mehrere Bilder (Services + RI_Fliessbild)
        hmi = HMI()
        for pic in pictures:
            if pic.get("Name") == "Services":
                hmi.type = "Service"
                parseHMIChildren(pic, hmi, pea)
                pea.hmis.append(hmi)
                hmi = HMI()
            elif pic.get("Name") == "RI_Fliessbild":
                hmi.type = "RI_Fliessbild"
                parseHMIChildren(pic, hmi, pea)
                pea.hmis.append(hmi)
                hmi = HMI()
 

def parsePictures(node, pea: Pea) -> None:
    """HC30-Variante: InstanceHierarchy 'Pictures'."""
    pic = node.find(f".//*[@RefBaseSystemUnitPath='MTPHMISUCLib/Picture'][@Name='{pea.name}']")
    if pic is None:
        return
    hmi = HMI()
    hmi.type = "RI_Fliessbild"
    parseHMIChildren(pic, hmi, pea)
    pea.hmis.append(hmi)


# ──────────────────────────────────────────────────────────────────────────────
# Öffentliche API
# ──────────────────────────────────────────────────────────────────────────────
def parseMtp(amlPath: Union[str, Path], pea: Pea) -> None:
    """
    MTP-Datei (.aml / .mtp) parsen und Ergebnisse direkt in *pea* schreiben.
 
    Befüllt: pea.name, pea.url, pea.ns, pea.instances, pea.services,
             pea.procedures, pea.hmis, pea.sensorsActuators.
 
    Args:
        amlPath:  Pfad zur .aml- oder .mtp-Datei
        pea:      Ziel-Pea-Objekt (wird in-place verändert)
    """
    amlPath = Path(amlPath)
 
    if zipfile.is_zipfile(amlPath):
        with zipfile.ZipFile(amlPath) as z:
            names     = z.namelist()
            aml_entry = next((n for n in names if n.lower() == "manifest.aml"), None) \
                     or next((n for n in names if n.lower().endswith(".aml")), None)
            if aml_entry is None:
                raise FileNotFoundError(f"Keine .aml-Datei in {amlPath} gefunden. Inhalt: {names}")
            raw  = z.read(aml_entry).lstrip(b'\xef\xbb\xbf')  # UTF-8 BOM entfernen
            root = fromstring(raw)
    else:
        root = parse(amlPath).getroot()
 
    SECTION_PARSERS = {
        "ModuleTypePackage": parseModuleTypePackage,
        "Services": parseServices,
        "HMI": parseHMI,
        "Pictures": parsePictures,
    }
 
    for child in root:
        if child.tag != f"{NAMESPACE}InstanceHierarchy":
            continue
        name = child.get("Name")
        if name in SECTION_PARSERS:
            SECTION_PARSERS[name](child, pea)
 
    # Sensoren und Aktoren ableiten
    for inst in pea.instances:
        if not (pea.hasParameter(inst.id) or pea.hasProcedure(inst.id)
                or pea.hasService(inst.id) or inst.name == "PeaInformationLabel"):
            pea.sensorsActuators.append(inst)
 
 
# ──────────────────────────────────────────────────────────────────────────────
# JSON-Export
# ──────────────────────────────────────────────────────────────────────────────
 
def exportJson(pea: Pea, outPath: Union[str, Path]) -> None:
    """
    Geparste MTP-Daten aus *pea* als JSON-Datei speichern.
 
    Exportiert: Name, URL, Namespace, Instanzen, Services, Prozeduren, HMIs.
 
    Args:
        pea:     Befülltes Pea-Objekt (nach parseMtp)
        outPath: Zieldatei (.json)
    """
    data = {
        "name": pea.name,
        "url": pea.url,
        "namespace": pea.namespace,
        "instances": [
            {
                "name": inst.name,
                "id": inst.id,
                "refId": inst.refId,
                "min": inst.min,
                "max": inst.max,
                "default": inst.default,
                "unit": inst.unit,
                "unitval": inst.unitval,
            }
            for inst in pea.instances
        ],
        "services": [
            {
                "name": serv.name,
                "id": serv.id,
                "refId": serv.refId,
                "procedures": [
                    {
                        "name": proc.name,
                        "id": proc.id,
                        "selfCompleting": proc.complFlag,
                        "parameters": [p.name for p in proc.parameters],
                    }
                    for proc in serv.procedures
                ],
            }
            for serv in pea.services
        ],
        "sensorsActuators": [
            {"name": i.name, "id": i.id, "unit": i.unit}
            for i in pea.sensorsActuators
        ],
        "hmis": [
            {
                "type": hmi.type,
                "width": hmi.width,
                "height": hmi.height,
                "hierarchy": hmi.hierarchy,
                "visuals": len(hmi.visuals),
                "junctions": len(hmi.junctions),
                "pipes": len(hmi.pipes),
                "lines": len(hmi.lines),
                "sinks": len(hmi.sinks),
                "sources": len(hmi.sources),
            }
            for hmi in pea.hmis
        ],
    }
 
    outPath = Path(outPath)
    outPath.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"JSON gespeichert: {outPath}")
 
 
# ──────────────────────────────────────────────────────────────────────────────
# Zusammenfassung
# ──────────────────────────────────────────────────────────────────────────────
 
def getSummary(pea: Pea) -> str:
    """
    Lesbare Zusammenfassung der geparsten MTP-Daten als String.
 
    Args:
        pea: Befülltes Pea-Objekt (nach parseMtp)
 
    Returns:
        Mehrzeiliger String zur Ausgabe im Terminal.
    """
    lines = [
        "=" * TERMINAL_WIDTH,
        f"  MTP-Zusammenfassung: {pea.name}",
        "=" * TERMINAL_WIDTH,
        f"  OPC-UA Endpoint  : {pea.url}",
        f"  Namespace        : {pea.namespace}",
        "",
        f"  Instanzen        : {len(pea.instances)}",
        f"  Services         : {len(pea.services)}",
        f"  Prozeduren       : {len(pea.procedures)}",
        f"  Sensoren/Aktoren : {len(pea.sensorsActuators)}",
        f"  HMI-Layouts      : {len(pea.hmis)}",
        "",
    ]
 
    if pea.services:
        lines.append("  Services & Prozeduren:")
        for serv in pea.services:
            lines.append(f"    |- {serv.name}")
            for i, proc in enumerate(serv.procedures):
                branch = "|_" if i == len(serv.procedures) - 1 else "|-"
                sc = " [self-completing]" if proc.complFlag == "true" else " [not self-completing]"
                lines.append(f"    │   {branch} {proc.name}{sc}  ({len(proc.parameters)} Parameter)")
        lines.append("")
 
    if pea.sensorsActuators:
        lines.append("  Sensoren & Aktoren:")
        for inst in pea.sensorsActuators:
            unit = f"  [{inst.unit}]" if inst.unit else ""
            rng  = f"  {inst.min}...{inst.max}" if inst.min is not None and inst.max is not None else ""
            lines.append(f"    |- {inst.name}{unit}{rng}")
        lines.append("")
 
    if pea.hmis:
        lines.append("  HMI-Layouts:")
        for hmi in pea.hmis:
            lines.append(
                f"    |- [{hmi.type}]  {hmi.width}x{hmi.height}px  "
                f"VisualObjects: {len(hmi.visuals)}  Pipes: {len(hmi.pipes)}  Junctions: {len(hmi.junctions)}"
            )
        lines.append("")
 
    # lines.append("=" * TERMINAL_WIDTH)
    return "\n".join(lines)
 
 
# ──────────────────────────────────────────────────────────────────────────────
# Hauptmethode
# ──────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    import argparse
    import textwrap
 
    ap = argparse.ArgumentParser(description=textwrap.dedent('''\
        MTP Parser for parsing data from an MTP file (.aml / .mtp)
        Usage: python %(prog)s [-h] [-s <Name of the output file>.json] [-n] <Path to the MTP file>
        '''), usage='python %(prog)s --help for more information', formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument('amlPath', help='<Path to the MTP file>')
    ap.add_argument('-s', '--json', defaul='MTP_File.json', help='Save results as JSON')
    ap.add_argument('-n', '--no-summary', action='store_true', help='Hide Summary')
    args = ap.parse_args()
 
    pea = Pea()
    try:
        parseMtp(args.amlPath, pea)
    except FileNotFoundError as e:
        print(f"\n[Aborting] {e}")
        sys.exit(1)

    if not args.no_summary:
        print(getSummary(pea))
 
    if args.json:
        exportJson(pea, args.json)
