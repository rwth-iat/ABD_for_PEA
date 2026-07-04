"""
mtpmodel.py
===============
    Datenklassen für MTP-Informationen (Module Type Package, VDI/VDE/NAMUR 2658).
    Alle Klassen hier entstehen ausschließlich aus dem Parsen einer AML-Datei durch mtpparser.py.

    Klassen
    -------
        Instance        OPC-UA-Datenpunkt (Messwert, Stellgröße, Prozessparameter)
        Procedure       Prozedur eines MTP-Services
        Service         MTP-Service (Steuerung einer Anlagenfunktion)
        Port            Verbindungspunkt eines HMI-Objekts
        VisualObject    Grafisches Symbol im HMI-Bild
        Junction        Rohrverbindungspunkt (T-Stück, Kreuzung) im HMI
        Source          Flussquelle (Eingang) im HMI-Fließbild
        Sink            Flusssenke (Ausgang) im HMI-Fließbild
        Pipe            Rohrleitung im HMI-Fließbild
        Line            Mess- oder Funktionslinie im HMI
        HMI             Vollständiges HMI-Layout (Bild mit allen grafischen Objekten)
"""

from typing import List, Dict, Any

class Instance:
    def __init__(self, name, id):
        self.name = name # Name der Instanz
        self.id = id # ID der Instanz
        self.refId = None # refID der Instanz
        self.min = None # Minimaler Grenzwert der Instanz
        self.max = None # Maximaler Grenzwert der Instanz
        self.default = None # Standardwert der Instanz
        self.unit = None # Einheit der Instanz
        self.unitval: int = None # Numerische Kennung der Einheit der Instanz
        self.paramElem = {'WQC': {'Type': 'BYTE', 'ID': None, 'Default': None},
                          'OSLevel': {'Type': 'BYTE', 'ID': None, 'Default': None},
                          'CommandInfo': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'CommandOp': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'CommandInt': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'CommandExt': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'ProcedureOp': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'ProcedureInt': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'ProcedureExt': {'Type': 'BYTE', 'ID': None, 'Default': None},
                          'StateCur': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'CommandEn': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'ProcedureCur': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'ProcedureReq': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'Pos': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'PosTextID': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'InteractQuestionID': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'InteractAnswerID': {'Type': 'DWORD', 'ID': None, 'Default': None},
                          'InteractAddInfo': {'Type': 'STRING', 'ID': None, 'Default': None},
                          'ApplyEn': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ApplyExt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ApplyOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ApplyInt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'Sync': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateChannel': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOffAut': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOpAut': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateAutAut': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOffOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOpOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateAutOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOpAct': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateAutAct': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'StateOffAct': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcChannel': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcExtAut': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcIntAut': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcIntOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcExtOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcIntAct': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'SrcExtAct': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ProcParamApplyEn': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ProcParamApplyExt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ProcParamApplyOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ProcParamApplyInt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ConfigParamApplyEn': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ConfigParamApplyExt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ConfigParamApplyOp': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ConfigParamApplyInt': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'ReportValueFreeze': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'Ctrl': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'FwdCtrl': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'RevCtrl': {'Type': 'BOOL', 'ID': None, 'Default': None},
                          'V': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VExt': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VOp': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VInt': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VReq': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VOut': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VFbk': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VSclMin': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VSclMax': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VUnit': {'Type': 'INT', 'ID': None, 'Default': None},
                          'VMin': {'Type': 'REAL', 'ID': None, 'Default': None},
                          'VMax': {'Type': 'REAL', 'ID': None, 'Default': None}
                          }

    def __str__(self) -> str:
        """Beschreibung der Instanz"""
        descr = f"NAME: {self.name}, ID={self.id}"
        descr += f"\n    Min: {self.min}, Max: {self.max}, Unit: {self.unit}"
        return descr

    def addRefId(self, refId: str) -> None:
        """refID zur Instanz hinzufügen"""
        self.refId = refId

    def addMin(self, minVal:float) -> None:
        """Einen unteren Grenzwert hinzufügen"""
        self.min = minVal

    def addMax(self, maxVal:float) -> None:
        """Einen oberen Grenzwert hinzufügen"""
        self.max = maxVal

    def addUnit(self, unit:str) -> None:
        """Einheit hinzufügen"""
        self.unit = unit

    def getName(self) -> str:
        """Name der Instanz zurückgeben"""
        return self.name

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "id": self.id,
            "refId": self.refId,
            "min": self.min,
            "max": self.max,
            "default": self.default,
            "unit": self.unit,
            "unitval": self.unitval,
            "paramElem": self.paramElem
        }

class Procedure:
    def __init__(self, name:str, id:str):
        self.name = name # Name der Prozedur
        self.id = id # ID der Prozedur
        self.parameters = [] # ParameterListe der Prozedur
        self.complFlag = None # Flag, das angibt, ob die Prozedur selbstständig abgeschlossen wird oder nicht
        self.serviceId = None # ID vom Service, zu dem die Prozedur gehört

    def __str__(self) -> str:
        """Beschreibung der Prozedur"""
        descr = f"NAME: {self.name}, ID: {self.id}"
        descr += f"\n   Parameter: {self.parameters}"
        descr += f"\n   Self Completing: {self.complFlag}"
        return descr

    def addParameter(self, param:Instance) -> None:
        """Parameter zur Prozedur hinzufügen"""
        self.parameters.append(param)

    def getParameter(self, id:str) -> Instance:
        """Den angegebenen Parameter zurückgeben"""
        return next((p for p in self.parameters if p.id == id), None)

    def setSelfCompleting(self, complFlag:bool) -> None:
        """Das Flag für die automatische Vervollständigung der Prozedur setzen"""
        self.complFlag = complFlag
    
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "id": self.id,
            "serviceId": self.serviceId,
            "selfCompleting": self.complFlag,
            "parameters": [p.toDict() for p in self.parameters]
        }

class Service:
    def __init__(self):
        self.name = "" # Name vom Service
        self.id = "" # ID vom Service
        self.refId = "" # refID vom Service
        self.paramElem = {} # paramElem vom Service
        self.procedures = [] # Prozeduren unter dem Service

    def __str__(self) -> str:
        """Beschreibung vom Service"""
        descr = f"Name: {self.name}, ID: {self.id}, RefID: {self.refId}"
        descr += f"\n   paramElem: {self.paramElem}"
        descr += f"\n   Procedures: {self.procedures}"
        return descr

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "id": self.id,
            "refId": self.refId,
            "paramElem": self.paramElem,
            "procedures": [p.toDict() for p in self.procedures]
        }

class Port:
    def __init__(self):
        self.name:str = "" # Name des Ports
        self.x:int = 0 # x-Koordinate des Ports
        self.y:int = 0 # y-Koordinate des Ports
        self.connectId = "" # ID des Connectors
    
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "connectorID": self.connectId
        }

class VisualObject:
    def __init__(self):
        self.name:str = "" # Name des visuellen Objekts
        self.refId:str = "" # refID des visuellen Objekts
        self.refInst:Instance = None # die Instanz, die das visuelle Objekt darstellt
        self.width:int = 0 # Breite des visuellen Objekts
        self.height:int = 0 # Höhe des visuellen Objekts
        self.x:int = 0 # x-Koordinate des visuellen Objekts
        self.y:int = 0 # y-Koordinate des visuellen Objekts
        self.zIndex:int = 0 # z Index des visuellen Objekts
        self.rotation:int = 0 # rotation des visuellen Objekts
        self.eClassVers:str = "" # eClass Version des visuellen Objekts
        self.eClassClass:str = "" # eClass Classification Class des visuellen Objekts
        self.eClassIRDI:str = "" # eClass IRDI des visuellen Objekts
        self.ports:List[Port] = [] # Liste der Ports, über die das visuelle Objekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "refID": self.refId,
            "refInstance": self.refInst.toDict() if self.refInst else None,
            "width": self.width,
            "height": self.height,
            "x": self.x,
            "y": self.y,
            "zIndex": self.zIndex,
            "rotation": self.rotation,
            "eClassVerssion": self.eClassVers,
            "eClassClass": self.eClassClass,
            "eClassIRDI": self.eClassIRDI,
            "ports": [p.toDict() for p in self.ports]
        }

class Junction:
    def __init__(self):
        self.name:str = "" # Name des Topologieobjekts
        self.x:int = 0 # x-Koordinate des Topologieobjekts
        self.y:int = 0 # y-Koordinate des Topologieobjekts
        self.zIndex:int = 0 # z Index des Topologieobjekts
        self.ports:List[Port] = [] # Liste der Ports, über die das Topologieobjekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "zIndex": self.zIndex,
            "ports": [p.toDict() for p in self.ports]
        }

class Source:
    def __init__(self):
        self.name:str = "" # Name des Quelle-Objekts
        self.x:int = 0 # x-Koordinate des Quelle-Objekts
        self.y:int = 0 # y-Koordinate des Quelle-Objekts
        self.termId:str = "" # termID des Quelle-Objekts
        self.zIndex:int = 0 # z Index des Quelle-Objekts
        self.ports:List[Port] = [] # Liste der Ports, über die das Quelle-Objekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "termID": self.termId,
            "zIndex": self.zIndex,
            "ports": [p.toDict() for p in self.ports]
        }

class Sink:
    def __init__(self):
        self.name:str = "" # Name des Senke-Objekts
        self.x:int = 0 # x-Koordinate des Senke-Objekts
        self.y:int = 0 # y-Koordinate des Senke-Objekts
        self.termId:str = "" # termID des Senke-Objekts
        self.zIndex:int = 0 # z Index des Senke-Objekts
        self.ports:List[Port] = [] # Liste der Ports, über die das Senke-Objekt verfügt
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "termID": self.termId,
            "zIndex": self.zIndex,
            "ports": [p.toDict() for p in self.ports]
        }

class Pipe:
    def __init__(self):
        self.name:str = "" # Name der Rohrleitung
        self.direct:bool = False # ob die Rohrleitung ausgerichtet ist oder nicht
        self.edgePath:str = "" # Edge-Pfad der Rohrleitung
        self.zIndex:int = 0 # the z Index der Rohrleitung
        self.ports:List[Port] = [] # Liste aller Ports der Rohrleitung
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "direct": self.direct,
            "edge path": self.edgePath,
            "zIndex": self.zIndex,
            "ports": [p.toDict() for p in self.ports]
        }

class Line:
    def __init__(self):
        self.type:str = "" # Typ der Linie, entweder function oder Messung
        self.name:str = "" # Name der Linie
        self.edgePath:str = "" # Edge-Pfad der Linie
        self.zIndex:int = 0 # z Index der Linie
        self.ports:List[Port] = [] # Liste aller Ports der Linie
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "name": self.name,
            "edge path": self.edgePath,
            "zIndex": self.zIndex,
            "ports": [p.toDict() for p in self.ports]
        }

class HMI:
    def __init__(self):
        self.type:str = "" # Typ der HMI Instanz, entweder 'Service' or 'RI'
        self.width:int = 0 # Breite der HMI Instanz
        self.height:int = 0 # Höhe der HMI Instanz
        self.hierarchy:str = "" # Hierarchie-Level der HMI Instanz
        self.visuals:List[VisualObject] = [] # Liste aller visuellen Objekte der HMI Instanz
        self.junctions:List[Junction] = [] # Liste aller Topologieobjekte der HMI Instanz
        self.sources:List[Source] = [] # Liste aller Quelle Objekte der HMI Instanz
        self.sinks:List[Sink] = [] # Liste aller Senke-Objekte der HMI Instanz
        self.pipes:List[Pipe] = [] # Liste aller Pipe der HMI Instanz
        self.lines:List[Line] = [] # Liste aller Funktionslinien der HMI Instanz
        self.links:List[tuple[str,str]] = [] # Liste interner Verknüpfungen, bestehend aus den refIDs beider Verbindungsseiten

    def toDict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "width": self.width,
            "height": self.height,
            "hierarchy": self.hierarchy,
            "visuals": [v.toDict() for v in self.visuals],
            "junctions": [j.toDict() for j in self.junctions],
            "sources": [s.toDict() for s in self.sources],
            "sinks": [s.toDict() for s in self.sinks],
            "pipes": [p.toDict() for p in self.pipes],
            "lines": [l.toDict() for l in self.lines],
            "links": self.links
        }
