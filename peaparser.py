"""
peaparser.py
===============
    Parser zur automatisierten Erfassung, Strukturierung und Versionierung der technischen Dokumentation einer Process Equipment Assembly (PEA).
    
    Datenquellen
    ------------
    - AML-Datei (.aml, AutomationML):
        MTP-Informationen der Anlage: OPC-UA Serveradresse, Instanzen, Services, Prozeduren und HMI-Layouts.
    - Excel-Dateien:
        - HC10_Komponenten.xlsx             Elektrische Komponenten (Schutzschalter, Netzteile, Relais, Sicherungen, etc)
        - HC10_Feldgeräte.xlsx              Feldgeräte (Sensoren, Aktuatoren, Motoren)
        - HC10_Busklemmen_Kanäle.xlsx       Busklemmen mit Signalkanälen
        - HC10_Klemmenplan.xlsx             Klemmenplan und Verdrahtung
    - DEXPI-Datei(.xml, Extensible ML):
        Aspekte der Anlagenplanung: Rohrleitungstopologie und deren grafische Darstellung, die Instrumentierungsstruktur sowie die Tag-Namen    

    Versionierung
    -------------
    Bei jedem Lauf werden die SHA-256-Prüfsummen der Excel-Dateien mit dem letzten gespeicherten Stand verglichen. 
    Bei Änderungen wird automatisch eine NEWe Version nach Semantic Versioning erstellt (Major / Minor / Patch) und 
    als JSON-Snapshot unter {PEA-Name}_versions/pea_v{Version}.json gespeichert. 
    Metadaten und Versionshistorie werden in metadaten.json bzw. historie.json abgelegt.

    Abhängigkeiten
    --------------
        pip install openpyxl defusedxml
    """

from defusedxml.ElementTree import parse
from aas_exporter import AasExporter
from pathlib import Path
from peamodel import *
import openpyxl
import hashlib
import shutil
import json
import re


### Statische Variablen
TESTPATH = r"Artefakte"
# TESTDEXPI = ""
TESTMTP = 'HC10_manifest_new.aml'
TESTDOC1 = 'HC10_Komponenten.xlsx'
TESTDOC2 = 'HC10_Feldgeräte.xlsx'
TESTDOC3 = 'HC10_Busklemmen_Kanäle.xlsx'
TESTDOC4 = 'HC10_Klemmenplan.xlsx'
NAMESPACE = "{http://www.dke.de/CAEX}"
from unit_map import UNIT_MAP
TERMINAL_WIDTH = shutil.get_terminal_size().columns


class PeaParser:
    """Die technische Dokumentation einer PEA erfassen und versionieren"""
    def __init__(self, basepath: str):
        self.basepath = Path(basepath) # Artefakte
        self.pea = Pea() # PEA, dessen Daten geparst werden sollen
        self.workbooks: Dict[str, openpyxl.Workbook] = {} # Arbeitsmappen
        self.peaDir: Path = None # Verzeichnis, in dem alle versions der PEA gespeichert werden

        self.metadataFile = self.basepath / "metadata.json"
        self.historyFile = self.basepath / "history.json"
        self.metadata = self.loadMetadata() # Metadaten laden
        self.history = self.loadHistory() # Versionshistorie laden
        self.fileHashes: Dict[str, str] = {} # Cache für SHA-256-Prüfsummen
        self.excelFiles = {
            'components': TESTDOC1,
            'fielddevices': TESTDOC2,  
            'busterminals': TESTDOC3,
            'terminals': TESTDOC4#,
            #'apparatus': TESTDEXPI
        }

    def parse(self) -> Pea:
        """Hauptmethode zum Parsen aller Dateien"""
        self.parseMtp()                 # MTP-Informationen

        self.loadWorkbooks()
        self.parseComponents()          # Komponenten der PEA
        self.parseFieldDevices()        # Feldgeräte der PEA
        self.parseBusTerminals()        # Busklemmen und Kanälen
        self.parseTerminalPlan()        # Klemmen und Verdrahtung
        # self.parseDexpi()               # RI-Fließbild

        self.peaDir = self.basepath / f"{self.pea.name}_versions"
        self.peaDir.mkdir(exist_ok=True)
        
        return self.pea

    def parseMtp(self):
        """MTP-Datei parsen"""
        tree = parse(self.basepath / TESTMTP)
        root = tree.getroot()
        mtp = self.pea

        # MTP parsen
        for child in root: 
            if child.tag == f"{NAMESPACE}InstanceHierarchy" and child.get("Name") == "ModuleTypePackage":
                # Name der PEA
                mtp.nameMtp(name=child.find(f"{NAMESPACE}InternalElement").get("Name"))

                for gchild in child.iter(f"{NAMESPACE}InternalElement"):
                    if gchild.get("Name") in ["CommunicationSet", "Communication"]:
                        interfaceLookup = {}
                        for extInt in gchild.findall(f".//{NAMESPACE}ExternalInterface"):
                            id = extInt.get("ID")
                            val = extInt.findtext(f"{NAMESPACE}Attribute[@Name='Identifier']/{NAMESPACE}Value")
                            if id:
                                interfaceLookup[id] = val
                        for node in gchild:
                            if node.get("Name") in ["InstanceList", "Instances"]:
                                # Instanzen parsen
                                for instNode in node.iter(f"{NAMESPACE}InternalElement"):
                                    if (instNode.get("Name") == "InstanceList" or 
                                        instNode.get("Name") == "Instances" or
                                        instNode.get("RefBaseSystemUnitPath") == "MTPDataObjectSUCLib/DataAssembly/PeaElement/PeaInformationLabel" or
                                        instNode.get("RefBaseSystemUnitPath") == "MTPDataObjectSUCLib/DataAssembly/PeaElement/WebServerUrlInfo" or
                                        instNode.get("RefBaseSystemUnitPath") == "MTPDataObjectSUCLib/DataAssembly/ServiceElement/ProcedureHealthView"):
                                        continue
                                    inst = Instance(name=instNode.get("Name"), id=instNode.get("ID"))

                                    attributes = [
                                        "WQC", "OSLevel", "CommandInfo", "CommandOp", "CommandInt", "CommandExt", "ProcedureOp","ProcedureInt",
                                        "ProcedureExt", "StateCur", "CommandEn", "ProcedureCur", "ProcedureReq", "PosTextID", "InteractQuestionID",
                                        "InteractAnswerID", "InteractAddInfo", "StateChannel", "StateOffAut", "StateOpAut", "StateAutAut", "StateOffOp",
                                        "StateOpOp", "StateAutOp", "StateOpAct", "StateAutAct", "StateOffAct", "SrcChannel", "SrcExtAut", "SrcIntAut",
                                        "SrcExtOp", "SrcIntOp","SrcIntAct", "SrcExtAct", "ProcParamApplyEn", "ProcParamApplyExt", "ProcParamApplyOp",
                                        "ProcParamApplyInt", "ConfigParamApplyEn", "ConfigParamApplyExt", "ConfigParamApplyOp", "ConfigParamApplyInt",
                                        "ReportValueFreeze", "ApplyEn", "ApplyExt", "ApplyOp", "ApplyInt", "Sync", "VExt", "VInt", "VOp", "VReq", "VFbk",
                                        "VOut", "V", "Pos", "Ctrl", "FwdCtrl", "RevCtrl", "VSclMin", "VSclMax", "VMin", "VMax", "VUnit"
                                    ]
                                    for attrNode in instNode.iter(f"{NAMESPACE}Attribute"):
                                        attrName = attrNode.get("Name")
                                        val = attrNode.findtext(f"{NAMESPACE}Value")
                                        defaultVal = attrNode.findtext(f"{NAMESPACE}DefaultValue")

                                        if attrName == "RefID":
                                            inst.addRefId(val) 
                                        elif attrName in attributes:
                                            inst.paramElem[attrName]['ID'] = interfaceLookup.get(val)
                                            inst.paramElem[attrName]['Default'] = defaultVal
                                            if attrName == "VReq":
                                                if defaultVal is not None:
                                                    inst.default = float(defaultVal) 
                                            elif attrName == "VMin":
                                                if defaultVal is not None:
                                                    inst.addMin(float(defaultVal))
                                            elif attrName == "VMax":
                                                if defaultVal is not None:
                                                    inst.addMax(float(defaultVal))
                                            elif attrName == "VUnit":
                                                if defaultVal is not None:
                                                    unitId = int(defaultVal)
                                                    inst.unitval = unitId
                                                    inst.addUnit(self.getUnit(unitId)) 

                                    # Eine Instanz zur MTP hinzufügen
                                    mtp.addInstance(inst)
                            elif node.get("Name") == "SourceList" or node.get("Name") == "Sources":
                                # URL parsen
                                mtp.addUrl(url=node.findtext(f".//*[@Name='Endpoint']/{NAMESPACE}Value")) 
                                # Namespace parsen
                                mtp.ns = node.findtext(f".//*[@Name='Namespace']/{NAMESPACE}Value") 
            elif child.tag == f"{NAMESPACE}InstanceHierarchy" and child.get("Name") == "Services":
                for gchild in child:
                    if gchild.tag == f"{NAMESPACE}InternalElement":
                        keys = ['CommandEn',
                                'CommandExt',
                                'CommandInt',
                                'CommandOp',
                                'ConfigParamApplyEn',
                                'ConfigParamApplyExt',
                                'ConfigParamApplyInt',
                                'ConfigParamApplyOp',
                                'InteractAddInfo',
                                'InteractAnswerID',
                                'InteractQuestionID',
                                'OSLevel',
                                'PosTextID',
                                'ProcParamApplyEn',
                                'ProcParamApplyExt',
                                'ProcParamApplyInt',
                                'ProcParamApplyOp',
                                'ProcedureCur',
                                'ProcedureExt',
                                'ProcedureInt',
                                'ProcedureOp',
                                'ProcedureReq',
                                'ReportValueFreeze',
                                'SrcChannel',
                                'SrcExtAct',
                                'SrcExtAut',
                                'SrcExtOp',
                                'SrcIntAct',
                                'SrcIntAut',
                                'SrcIntOp',
                                'StateAutAct',
                                'StateAutAut',
                                'StateAutOp',
                                'StateChannel',
                                'StateCur',
                                'StateOffAct',
                                'StateOffAut',
                                'StateOffOp',
                                'StateOpAct',
                                'StateOpAut',
                                'StateOpOp']

                        inst = mtp.getInstance(instId=gchild.findtext(f"./{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")) 
                        serv = Service()
                        serv.name = gchild.get("Name")  # Name vom Service
                        serv.id = gchild.get("ID")  # ID vom Service
                        serv.refid = gchild.findtext(f"./{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value") 
                        for key in keys:
                            serv.paramElem[key] = inst.paramElem[key]
                        mtp.addService(serv)

                        # Prozeduren finden
                        for ggchild in gchild:
                            if ggchild.tag == f"{NAMESPACE}InternalElement":
                                procName = ggchild.get("Name") # Name der Prozedur
                                procId = ggchild.findtext(f"./{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value") # ID der Prozedur
                                proc = Procedure(name=procName, id=procId)
                                serv.procs.append(proc)
                                mtp.procs.append(proc)
                                proc.serviceId = serv.id

                                for paramNode in ggchild:
                                    if paramNode.tag == f"{NAMESPACE}InternalElement":
                                        for refNode in paramNode.iter(f"{NAMESPACE}Attribute"):
                                            if refNode.get("Name") == "RefID" and mtp.hasInstance(refNode.findtext(f"{NAMESPACE}Value")):
                                                # Die Instanz abrufen, auf die sich die Prozedur bezieht
                                                procParam = mtp.getInstance(refNode.findtext(f"{NAMESPACE}Value"))

                                                # Die Instanz zu den Parametern der Prozedur hinzufügen
                                                proc.addParameter(procParam)
                                    elif paramNode.tag == f"{NAMESPACE}Attribute" and paramNode.get("Name") == "IsSelfCompleting":
                                        proc.setSelfCompleting(paramNode.findtext(f"{NAMESPACE}Value"))
                                    elif paramNode.tag == f"{NAMESPACE}Attribute" and paramNode.get("Name") == "ProcedureID":
                                        proc.procId = int(paramNode.findtext(f"{NAMESPACE}Value"))
            elif child.tag == f"{NAMESPACE}InstanceHierarchy" and child.get("Name") == "HMI":
                # HMI Information für PEA/HC2040 parsen
                children = child.findall(".//*[@RefBaseSystemUnitPath='MTPHMISUCLib/Picture']")
                if len(children) == 1:
                    # HC2040
                    # HMI Instanz erstellen
                    hmi = HMI()
                    # Der Typ muss auf RI gesetzt werden, da HC2040 keine Services unterstützt.
                    hmi.type = "RI"
                    # Breite, Höhe und Hierarchie-Level setzen
                    for gchild in children[0]:
                        if gchild.tag == f"{NAMESPACE}Attribute":
                            # Breite
                            if gchild.get("Name") == "Width":
                                v = gchild.findtext(f"{NAMESPACE}Value")
                                d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                if v is not None:
                                    hmi.width = int(v)
                                elif d is not None:
                                    hmi.width = int(d)
                            # Höhe
                            elif gchild.get("Name") == "Height":
                                v = gchild.findtext(f"{NAMESPACE}Value")
                                d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                if v is not None:
                                    hmi.height = int(v)
                                elif d is not None:
                                    hmi.height = int(d)
                            # Hierarchie-Level
                            elif gchild.get("Name") == "HierarchyLevel":
                                if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                    hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                                elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                    hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/VisualObject":
                            # Visuelle Objekte hinzufügen
                            visObj = VisualObject()
                            visObj.name = gchild.get("Name")
                            # Breite
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value") is not None:
                                visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue") is not None:
                                visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue")
                            # Höhe
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value") is not None:
                                visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue") is not None:
                                visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue")
                            # x-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            # z-Index
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                                visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                                visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                            # Rotation
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value") is not None:
                                visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue") is not None:
                                visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue")
                            # eClass Version
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value") is not None:
                                visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue") is not None:
                                visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue")
                            # eClass Classification Class
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value") is not None:
                                visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue") is not None:
                                visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue")
                            # eClass IRDI
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value") is not None:
                                visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue") is not None:
                                visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue")
                            # refId
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value") is not None:
                                visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue") is not None:
                                visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue")
                            # refInstance
                            visObj.refInst = mtp.getInstance(instId=visObj.refId)

                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")

                                visObj.ports.append(port)
                            hmi.visuals.append(visObj)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Junction":
                            # Topologie Objekte hinzufügen
                            junc = Junction()
                            junc.name = gchild.get("Name")
                            # x-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")

                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                junc.ports.append(port)
                            hmi.juncts.append(junc)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Termination/Sink":
                            # Source Objekte hinzufügen
                            sinkObj = Sink()
                            sinkObj.name = gchild.get("Name")
                            # x-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            # term ID
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value") is not None:
                                sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue") is not None:
                                sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue")
                            
                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                sinkObj.ports.append(port)
                            hmi.sinks.append(sinkObj)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Termination/Source":
                            # Source Objekte hinzufügen
                            sourceObj = Source()
                            sourceObj.name = gchild.get("Name")
                            # x-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                sourceObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                sourceObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                sourceObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                sourceObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            # term ID
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value") is not None:
                                sourceObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue") is not None:
                                sourceObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue")
                            
                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                sourceObj.ports.append(port)
                            hmi.srcs.append(sourceObj)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/Pipe":
                            # Pipe Objekte hinzufügen
                            pipeObj = Pipe()
                            pipeObj.name = gchild.get("Name")
                            # directed flag
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value") is not None:
                                pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue") is not None:
                                pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue")
                            # edge path
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                            
                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                pipeObj.ports.append(port)
                            hmi.pipes.append(pipeObj)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/FunctionLine":
                            # FunctionLine Objekte hinzufügen
                            functlinObj = Line()
                            functlinObj.type = "Function Line"
                            functlinObj.name = gchild.get("Name")
                            # edge path
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                functlinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                functlinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                            
                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/LogicalPort']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                functlinObj.ports.append(port)
                            hmi.lines.append(functlinObj)
                        elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/MeasurementLine":
                            # MeasurementLine Objekte hinzufügen
                            measLinObj = Line()
                            measLinObj.type = "Measurement Line"
                            measLinObj.name = gchild.get("Name")
                            # edge path
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                            
                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/MeasurementPoint']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                measLinObj.ports.append(port)
                            hmi.lines.append(measLinObj)
                        elif gchild.tag == f"{NAMESPACE}InternalLink":
                            # side A
                            sideA = gchild.get("RefPartnerSideA")
                            # side B
                            sideB = gchild.get("RefPartnerSideB")
                            hmi.links.append((sideA, sideB))

                    mtp.hmis.append(hmi)
                else:
                    # PEA
                    for hminode in children:
                        # HMI Instanz erstellen
                        hmi = HMI()
                        if hminode.get("Name") == "Services":
                            # Type auf "Service" setzen
                            hmi.type = "Service"
                            for gchild in hminode:
                                if gchild.tag == f"{NAMESPACE}Attribute":
                                    if gchild.get("Name") == "Width":
                                        v = gchild.findtext(f"{NAMESPACE}Value")
                                        d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                        if v is not None:
                                            hmi.width = int(v)
                                        elif d is not None:
                                            hmi.width = int(d)
                                    elif gchild.get("Name") == "Height":
                                        v = gchild.findtext(f"{NAMESPACE}Value")
                                        d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                        if v is not None:
                                            hmi.height = int(v)
                                        elif d is not None:
                                            hmi.height = int(d)
                                    elif gchild.get("Name") == "HierarchyLevel":
                                        if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                                        elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                elif gchild.tag == f"{NAMESPACE}InternalElement":
                                    # Visual Objekt hinzufügen
                                    visObj = VisualObject()
                                    visObj.name = gchild.get("Name")
                                    visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")
                                    visObj.refInst = mtp.getInstance(visObj.refId)
                                    visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value")
                                    visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value")
                                    visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                    visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                    visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                                    visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value")
                                    visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value")
                                    visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value")
                                    visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value")
                                    hmi.visuals.append(visObj)

                            mtp.hmis.append(hmi)
                        elif hminode.get("Name") == "RI_Fliessbild":
                            # Typ zu RI setzen
                            hmi.type = "RI"
                            for gchild in hminode:
                                if gchild.tag == f"{NAMESPACE}Attribute":
                                    if gchild.get("Name") == "Width":
                                        v = gchild.findtext(f"{NAMESPACE}Value")
                                        d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                        if v is not None:
                                            hmi.width = int(v)
                                        elif d is not None:
                                            hmi.width = int(d)
                                    elif gchild.get("Name") == "Height":
                                        v = gchild.findtext(f"{NAMESPACE}Value")
                                        d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                        if v is not None:
                                            hmi.height = int(v)
                                        elif d is not None:
                                            hmi.height = int(d)
                                    elif gchild.get("Name") == "HierarchyLevel":
                                        if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                                        elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Termination/Sink":
                                    # Sink Objekte hinzufügen
                                    sinkObj = Sink()
                                    sinkObj.name = gchild.get("Name")
                                    # x-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                        sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                        sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                    # y-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                        sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                        sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                    # term ID
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value") is not None:
                                        sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue") is not None:
                                        sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue")
                                    
                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        sinkObj.ports.append(port)
                                    hmi.sinks.append(sinkObj)
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Junction":
                                    # Topologie Objekte hinzufügen
                                    junc = Junction()
                                    junc.name = gchild.get("Name")
                                    # x-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                        junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                        junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                    # y-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                        junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                        junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")

                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        junc.ports.append(port)
                                    hmi.juncts.append(junc)
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/MeasurementLine":
                                    # MeasurementLine Objekte hinzufügen
                                    measLinObj = Line()
                                    measLinObj.type = "Measurement Line"
                                    measLinObj.name = gchild.get("Name")
                                    # edge path
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                        measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                        measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                                    
                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/MeasurementPoint']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        measLinObj.ports.append(port)
                                    hmi.lines.append(measLinObj)
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/FunctionLine":
                                    # FunctionLine Objekte hinzufügen
                                    functlinObj = Line()
                                    functlinObj.type = "Function Line"
                                    functlinObj.name = gchild.get("Name")
                                    # edge path
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                        functlinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                        functlinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                                    
                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/LogicalPort']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        functlinObj.ports.append(port)
                                    hmi.lines.append(functlinObj)
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/Pipe":
                                    # Pipe Objekte hinzufügen
                                    pipeObj = Pipe()
                                    pipeObj.name = gchild.get("Name")
                                    # directed flag
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value") is not None:
                                        pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue") is not None:
                                        pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue")
                                    # edge path
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                                        pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                                        pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                                    
                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        pipeObj.ports.append(port)
                                    hmi.pipes.append(pipeObj)
                                elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/VisualObject":
                                    # Visuelle Objekte hinzufügen
                                    visObj = VisualObject()
                                    visObj.name = gchild.get("Name")
                                    # Breite
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value") is not None:
                                        visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue")
                                    # Höhe
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value") is not None:
                                        visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue")
                                    # x-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                        visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                    # y-Koordinate
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                        visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                    # z-Index
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                                        visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                                    # Rotation
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value") is not None:
                                        visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue")
                                    # eClass Version
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value") is not None:
                                        visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue")
                                    # eClass Classification Class
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value") is not None:
                                        visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue")
                                    # eClass IRDI
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value") is not None:
                                        visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue")
                                    # refId
                                    if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value") is not None:
                                        visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")
                                    elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue") is not None:
                                        visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue")
                                    # refInstance
                                    visObj.refInst = mtp.getInstance(instId=visObj.refId)
                                    
                                    # Nodes mit Port Information finden
                                    portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                                    for pn in portNodes:
                                        # Port erstellen
                                        port = Port()
                                        port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                        port.name = pn.get("Name")
                                        # x-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                            port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                        # y-Koordinate
                                        if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                        elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                            port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                        
                                        visObj.ports.append(port)
                                    hmi.visuals.append(visObj)
                                elif gchild.tag == f"{NAMESPACE}InternalLink":
                                    sideA = gchild.get("RefPartnerSideA")
                                    sideB = gchild.get("RefPartnerSideB")
                                    hmi.links.append((sideA, sideB))

                            mtp.hmis.append(hmi)
            elif child.tag == f"{NAMESPACE}InstanceHierarchy" and child.get("Name") == "Pictures":
                # HMI Information für HC30 parsen
                hminode = child.find(f".//*[@RefBaseSystemUnitPath='MTPHMISUCLib/Picture'][@Name='{mtp.name}']")
                # HMI erstellen
                hmi = HMI()
                # Typ zu RI setzen, weil HC30 unterstützt keine Services
                hmi.type = "RI"
                for gchild in hminode:
                    if gchild.tag == f"{NAMESPACE}Attribute":
                        if gchild.get("Name") == "Width":
                            v = gchild.findtext(f"{NAMESPACE}Value")
                            d = gchild.findtext(f"{NAMESPACE}DefaultValue")
                            if v is not None:
                                hmi.width = int(v)
                            elif d is not None:
                                hmi.width = int(d)
                        elif gchild.get("Name") == "Height":
                            if v is not None:
                                hmi.height = int(v)
                            elif d is not None:
                                hmi.height = int(d)
                        elif gchild.get("Name") == "HierarchyLevel":
                            if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                            elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/MeasurementLine":
                        # MeasurementLine Objekte hinzufügen
                        measLinObj = Line()
                        measLinObj.type = "Measurement Line"
                        measLinObj.name = gchild.get("Name")
                        # edge path
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                            measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                            measLinObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                        # z-Index
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                            measLinObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                            measLinObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                        
                        # Nodes mit Port Information finden
                        portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/MeasurementPoint']")
                        for pn in portNodes:
                            # Port erstellen
                            port = Port()
                            port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                            port.name = pn.get("Name")
                            # x-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            
                            measLinObj.ports.append(port)
                        hmi.lines.append(measLinObj)
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/Pipe":
                        # Pipe Objekte hinzufügen
                        pipeObj = Pipe()
                        pipeObj.name = gchild.get("Name")
                        # directed flag
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value") is not None:
                            pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue") is not None:
                            pipeObj.direct = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Directed']/{NAMESPACE}DefaultValue")
                        # edge path
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value") is not None:
                            pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue") is not None:
                            pipeObj.ep = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Edgepath']/{NAMESPACE}DefaultValue")
                        # z-Index
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                            pipeObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                            pipeObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                        
                        # Nodes mit Port Information finden
                        portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                        for pn in portNodes:
                            # Port erstellen
                            port = Port()
                            port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                            port.name = pn.get("Name")
                            # x-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            
                            pipeObj.ports.append(port)
                        hmi.pipes.append(pipeObj)
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/VisualObject":
                        # Visuelle Objekte hinzufügen
                        visObj = VisualObject()
                        visObj.name = gchild.get("Name")
                        # Breite
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value") is not None:
                            visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue") is not None:
                            visObj.width = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Width']/{NAMESPACE}DefaultValue")
                        # Höhe
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value") is not None:
                            visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue") is not None:
                            visObj.height = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Height']/{NAMESPACE}DefaultValue")
                        # x-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                            visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                            visObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                        # y-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                            visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                            visObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                        # z-Index
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                            visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                            visObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                        # Rotation
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value") is not None:
                            visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue") is not None:
                            visObj.rotation = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Rotation']/{NAMESPACE}DefaultValue")
                        # eClass Version
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value") is not None:
                            visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue") is not None:
                            visObj.eClassVer = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassVersion']/{NAMESPACE}DefaultValue")
                        # eClass Classification Class
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value") is not None:
                            visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue") is not None:
                            visObj.eClassClass = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassClassificationClass']/{NAMESPACE}DefaultValue")
                        # eClass IRDI
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value") is not None:
                            visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue") is not None:
                            visObj.eClassIRDI = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='eClassIRDI']/{NAMESPACE}DefaultValue")
                        # refId
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value") is not None:
                            visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue") is not None:
                            visObj.refId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='RefID']/{NAMESPACE}DefaultValue")
                        # refInstance
                        visObj.refInst = mtp.getInstance(instId=visObj.refId)

                        # Nodes mit Port Information finden
                        portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                        for pn in portNodes:
                            # Port erstellen
                            port = Port()
                            port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                            port.name = pn.get("Name")
                            # x-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")

                            visObj.ports.append(port)
                        hmi.visuals.append(visObj)
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Termination/Source":
                        # Source Objekte hinzufügen
                        sourceObj = Source()
                        sourceObj.name = gchild.get("Name")
                        # x-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                            sourceObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                            sourceObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                        # y-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                            sourceObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                            sourceObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                        # z-Index
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                            sourceObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                            sourceObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                        # term ID
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value") is not None:
                            sourceObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue") is not None:
                            sourceObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue")
                        
                        # Nodes mit Port Information finden
                        portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                        for pn in portNodes:
                            # Port erstellen
                            port = Port()
                            port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                            port.name = pn.get("Name")
                            # x-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            
                            sourceObj.ports.append(port)
                        hmi.srcs.append(sourceObj)
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Termination/Sink":
                        # add sink objects
                        sinkObj = Sink()
                        sinkObj.name = gchild.get("Name")
                        # x-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                            sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                            sinkObj.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                        # y-Koordinate
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                            sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                            sinkObj.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                        # z-Index
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                            sinkObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                            sinkObj.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")
                        # term ID
                        if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value") is not None:
                            sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}Value")
                        elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue") is not None:
                            sinkObj.termId = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='TermID']/{NAMESPACE}DefaultValue")
                        
                        # Nodes mit Port Information finden
                        portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                        for pn in portNodes:
                            # Port erstellen
                            port = Port()
                            port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                            port.name = pn.get("Name")
                            # x-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            
                            sinkObj.ports.append(port)
                        hmi.sinks.append(sinkObj)
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/TopologyObject/Junction":
                            # Topologie-Objekte hinzufügen
                            junc = Junction()
                            junc.name = gchild.get("Name")
                            # x-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                junc.x = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                            # y-Koordinate
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                junc.y = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                            # z-Index
                            if gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value") is not None:
                                junc.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}Value")
                            elif gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue") is not None:
                                junc.zindex = gchild.findtext(f".//{NAMESPACE}Attribute[@Name='ZIndex']/{NAMESPACE}DefaultValue")

                            # Nodes mit Port Information finden
                            portNodes = gchild.findall(f".//{NAMESPACE}InternalElement[@RefBaseSystemUnitPath='MTPHMISUCLib/PortObject/Nozzle']")
                            for pn in portNodes:
                                # Port erstellen
                                port = Port()
                                port.connectId = pn.find(f".//{NAMESPACE}ExternalInterface[@Name='Connector']").get("ID")
                                port.name = pn.get("Name")
                                # x-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue") is not None:
                                    port.x = pn.findtext(f".//{NAMESPACE}Attribute[@Name='X']/{NAMESPACE}DefaultValue")
                                # y-Koordinate
                                if pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}Value")
                                elif pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue") is not None:
                                    port.y = pn.findtext(f".//{NAMESPACE}Attribute[@Name='Y']/{NAMESPACE}DefaultValue")
                                
                                junc.ports.append(port)
                            hmi.juncts.append(junc)

                mtp.hmis.append(hmi)
        
        # Sensoren und Aktoren parsen
        for i in mtp.insts:
            if not (mtp.hasParameter(i.id) or mtp.hasProcedure(i.id) or mtp.hasService(i.id) or i.name == "PeaInformationLabel"):
                mtp.sensacts.append(i)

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
            
            if not tag and not componentType:
                continue

            manufacturer = self.getCellValue(ws, row, header, 'Hersteller')
            deviceType_model = self.getCellValue(ws, row, header, 'Gerätetyp / Modell')
            articleNr = self.getCellValue(ws, row, header, 'Artikelnummer')
            inputVoltage = self.getCellValue(ws, row, header, 'Eingangsspannung (Wert | Einheit | Phase)')
            outputVoltage = self.getCellValue(ws, row, header, 'Ausgangsspannung (Wert | Einheit | Phase)')
            current_power = self.getCellValue(ws, row, header, 'Nennstrom / Leistung')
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
            current = self.getCellValue(ws, row, header, 'Feinsicherung / Sicherung')

            comp = self.pea.getComponent(tag)
            if comp and isinstance(comp, FieldDevice):
                comp.function = function
                comp.manufacturer = manufacturer or comp.manufacturer
                comp.deviceType = deviceType or comp.deviceType
                comp.model = model or comp.model
                comp.articleNumber = articleNr or comp.articleNumber
                comp.signalType = signalType or comp.signalType
                comp.measRange = measRange
                comp.procPressure = procPressure
                comp.procConnection = procConnection
                comp.inputVoltage = VoltageInfo.fromString(auxPower) or comp.inputVoltage
                if comp.inputVoltage:
                    comp.inputVoltage.ratedCurrent = self.extractRatedCurrentIn(current) if current else None
                comp.currentConsumption = self.extractRatedCurrentIn(current_power) or comp.currentConsumption
                comp.power = self.extractPower(current_power) or comp.power
               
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
                busterminal.slot = slot or busterminal.slot
                busterminal.channelType = channelType or busterminal.channelType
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

    # def parseDexpi(self):
    #     tree = parse(self.basepath / TESTDEXPI)
    #         root = tree.getroot()
    # ToDo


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

    def normalizeText(self, text: str) -> str:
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
        # Nennspannungen und ggf. Nennströme parsen
        inputVoltage = VoltageInfo.fromString(inputVoltage) if inputVoltage else None
        if inputVoltage:
            inputVoltage.ratedCurrent = self.extractRatedCurrentIn(current_power) if current_power else None

        outputVoltage = VoltageInfo.fromString(outputVoltage) if outputVoltage else None
        if outputVoltage:
            outputVoltage.ratedCurrent = self.extractRatedCurrentOut(current_power) if current_power else None

        # Komponententyp mit 'compType' bestimmen
        try:
            typ = ComponentType[self.normalizeText(compType)]
        except (KeyError, ValueError):
            print(f"Warning: Unknown Componenttype '{compType}' for TAG '{tag}'")
            typ = None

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
                channelType=self.getChannelType(remark)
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
        if not text:
            return None
        match = re.search(r'\d+', text)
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
        return 1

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
        if "|" in str(text):
            parts = str(text).split("|")
            return parts[1].strip() if len(parts) > 1 else None
        return str(text).strip()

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
        return str(text).strip() if "A" in str(text) else None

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
            return parts[1].strip() if len(parts) > 1 else None 
        return str(text).strip() if "W" in str(text) else None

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

    def getUnit(self, unitNr: int) -> str: 
        """Einheit zurückgeben, die der Kennung entspricht"""
        return UNIT_MAP.get(unitNr, f"Unbekannte Einheit ({unitNr})")


    ### Hilfsmethoden für die Versionsverwaltung
    def getFileHash(self, filename: str) -> str:
        """SHA-256 Hash einer Datei zur Verfolgung von Änderungen berechnen"""
        if filename in self.fileHashes:
            return self.fileHashes[filename]

        filepath = self.basepath / filename
        if not filepath.exists():
            return ""

        hash = hashlib.sha256()
        with open(filepath, 'rb') as file:
            for chunk in iter(lambda: file.read(4096), b""):
                hash.update(chunk)
        result = hash.hexdigest()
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
        major, minor, patch = map(int, actual.split('.'))
        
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
            with open(self.historyFile, 'r', encoding='utf-8') as f:
                return json.load(f)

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
                changes.append(f"NEW: Component {tag} ({comp.compType.value if comp.compType else "Unknown"})")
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
                                if k in oldChannel and str(val).strip() != str(oldChannel[k]).strip():
                                    changes.append(f"CHANGED: {tag} - Channel '{name or idx + 1}' - {k}: '{oldChannel[k]}' -> '{val}'")

                        for name in oldChannelMap:
                            if name not in currentKeys:
                                changes.append(f"DELETED: {tag} - Channel '{name}'")
                        
                    elif str(value).strip() != str(oldComp[key]).strip():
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
        AasExporter(self.pea).export(aasx_path, mtp_path=mtp_path if mtp_path.exists() else None)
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
                for change in vers.get("changes", []):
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
        
        changeText = "".join(changes)
        if changeText.count("NEW:") > 10 or changeText.count("DELETED:") > 10:
            releaseType = "major"
        elif "NEW:" in changeText or "DELETED:" in changeText:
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