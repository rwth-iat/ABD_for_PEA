from typing import Optional, List, Dict, Any
from dataclasses import dataclass, field
from datetime import datetime, date
from collections import Counter
from enum import Enum


### Klassen für die MTP-Informationen
class Instance:
    def __init__(self, name, id):
        self.name = name # Name der Instanz
        self.id = id # ID der Instanz
        self.refid = None # refID der Instanz
        self.min = None # Minimaler Grenzwert der Instanz
        self.max = None # Maximaler Grenzwert der Instanz
        self.default = None # Standardwert der Instanz
        self.unit = None # Einheit der Instanz
        self.unitval: int = None # Numerische Kennung der Einheit der Instanz
        self.myType: str = "" # MTP-Klasse aus dem AML-Pfad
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
        descr += f"\n    Min: {self.min}, Max: {self.max}, Einheit: {self.unit}"
        return descr

    def addRefId(self, refId: str) -> None:
        """refID zur Instanz hinzufügen"""
        self.refid = refId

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
            "refId": self.refid,
            "min": self.min,
            "max": self.max,
            "default": self.default,
            "unit": self.unit,
            "unitval": self.unitval,
            "type": self.myType,
            "paramElem": self.paramElem
        }

class Procedure:
    def __init__(self, name:str, id:str):
        self.name = name # Name der Prozedur
        self.id = id # ID der Prozedur
        self.params = [] # Parameterliste der Prozedur
        self.compl = None # Flag, das angibt, ob die Prozedur selbstständig abgeschlossen wird oder nicht
        self.serviceId = None # ID vom Service, zu dem die Prozedur gehört

    def __str__(self) -> str:
        """Beschreibung der Prozedur"""
        descr = f"NAME: {self.name}, ID: {self.id}"
        descr += f"\n   Parameter: {self.params}"
        descr += f"\n   Self Completing: {self.compl}"
        return descr

    def addParameter(self, param:Instance) -> None:
        """Parameter zur Prozedur hinzufügen"""
        self.params.append(param)

    def getParameter(self, id:str) -> Instance:
        """Den angegebenen Parameter zurückgeben"""
        return next((p for p in self.params if p.procId == id), None)

    def setSelfCompleting(self, complFlag:bool) -> None:
        """Das Flag für die automatische Vervollständigung der Prozedur setzen"""
        self.compl = complFlag
    
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "id": self.id,
            "serviceId": self.serviceId,
            "selfCompleting": self.compl,
            "params": [p.toDict() for p in self.params]
        }

class Service:
    def __init__(self):
        self.name = "" # Name vom Service
        self.id = "" # ID vom Service
        self.refid = "" # refID vom Service
        self.paramElem = {} # paramElem vom Service
        self.procs = [] # Prozeduren unter dem Service

    def __str__(self) -> str:
        """Beschreibung vom Service"""
        descr = f"Name: {self.name}, ID: {self.id}, RefID: {self.refid}"
        descr += f"\n   paramElem: {self.paramElem}"
        descr += f"\n   Prozeduren: {self.procs}"
        return descr

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "id": self.id,
            "refid": self.refid,
            "paramElem": self.paramElem,
            "procs": [p.toDict() for p in self.procs]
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
        self.zindex:int = 0 # z Index des visuellen Objekts
        self.rotation:int = 0 # rotation des visuellen Objekts
        self.eClassVer:str = "" # eClass Version des visuellen Objekts
        self.eClassClass:str = "" # eClass Classification Class des visuellen Objekts
        self.eClassIRDI:str = "" # eClass IRDI des visuellen Objekts
        self.ports:list[Port] = [] # Liste der Ports, über die das visuelle Objekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "refID": self.refId,
            "refInstance": self.refInst.toDict() if self.refInst else None,
            "width": self.width,
            "height": self.height,
            "x": self.x,
            "y": self.y,
            "zIndex": self.zindex,
            "rotation": self.rotation,
            "eClassVersion": self.eClassVer,
            "eClassClass": self.eClassClass,
            "eClassIRDI": self.eClassIRDI,
            "ports": [p.toDict() for p in self.ports]
        }

class Junction:
    def __init__(self):
        self.name:str = "" # Name des Topologieobjekts
        self.x:int = 0 # x-Koordinate des Topologieobjekts
        self.y:int = 0 # y-Koordinate des Topologieobjekts
        self.zindex:int = 0 # z Index des Topologieobjekts
        self.ports:list[Port] = [] # Liste der Ports, über die das Topologieobjekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "zIndex": self.zindex,
            "ports": [p.toDict() for p in self.ports]
        }

class Source:
    def __init__(self):
        self.name:str = "" # Name des Quelle-Objekts
        self.x:int = 0 # x-Koordinate des Quelle-Objekts
        self.y:int = 0 # y-Koordinate des Quelle-Objekts
        self.termId:str = "" # termID des Quelle-Objekts
        self.zindex:int = 0 # z Index des Quelle-Objekts
        self.ports:list[Port] = [] # Liste der Ports, über die das Quelle-Objekt verfügt

    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "termID": self.termId,
            "zIndex": self.zindex,
            "ports": [p.toDict() for p in self.ports]
        }

class Sink:
    def __init__(self):
        self.name:str = "" # Name des Senke-Objekts
        self.x:int = 0 # x-Koordinate des Senke-Objekts
        self.y:int = 0 # y-Koordinate des Senke-Objekts
        self.termId:str = "" # termID des Senke-Objekts
        self.zindex:int = 0 # z Index des Senke-Objekts
        self.ports:list[Port] = [] # Liste der Ports, über die das Senke-Objekt verfügt
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "x": self.x,
            "y": self.y,
            "termID": self.termId,
            "zIndex": self.zindex,
            "ports": [p.toDict() for p in self.ports]
        }

class Pipe:
    def __init__(self):
        self.name:str = "" # Name der Rohrleitung
        self.direct:bool = False # ob die Rohrleitung ausgerichtet ist oder nicht
        self.ep:str = "" # Edge-Pfad der Rohrleitung
        self.zindex:int = 0 # the z Index der Rohrleitung
        self.ports:list[Port] = [] # Liste aller Ports der Rohrleitung
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "direct": self.direct,
            "edge path": self.ep,
            "zIndex": self.zindex,
            "ports": [p.toDict() for p in self.ports]
        }

class Line:
    def __init__(self):
        self.type:str = "" # Typ der Linie, entweder function oder Messung
        self.name:str = "" # Name der Linie
        self.ep:str = "" # Edge-Pfad der Linie
        self.zindex:int = 0 # z Index der Linie
        self.ports:list[Port] = [] # Liste aller Ports der Linie
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "name": self.name,
            "edge path": self.ep,
            "zIndex": self.zindex,
            "ports": [p.toDict() for p in self.ports]
        }

class HMI:
    def __init__(self):
        self.type:str = "" # Typ der HMI Instanz, entweder 'Service' or 'RI'
        self.width:int = 0 # Breite der HMI Instanz
        self.height:int = 0 # Höhe der HMI Instanz
        self.hierarchy:str = "" # Hierarchie-Level der HMI Instanz
        self.visuals:list[VisualObject] = [] # Liste aller visuellen Objekte der HMI Instanz
        self.juncts:list[Junction] = [] # Liste aller Topologieobjekte der HMI Instanz
        self.srcs:list[Source] = [] # Liste aller Quelle Objekte der HMI Instanz
        self.sinks:list[Sink] = [] # Liste aller Senke-Objekte der HMI Instanz
        self.pipes:list[Pipe] = [] # Liste aller Pipe der HMI Instanz
        self.lines:list[Line] = [] # Liste aller functionlinien der HMI Instanz
        self.links:list[tuple[str,str]] = [] # Liste interner Verknüpfungen, bestehend aus den refIDs beider Verbindungsseiten

    def toDict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "width": self.width,
            "height": self.height,
            "hierarchy": self.hierarchy,
            "visuals": [v.toDict() for v in self.visuals],
            "junctions": [j.toDict() for j in self.juncts],
            "sources": [s.toDict() for s in self.srcs],
            "sinks": [s.toDict() for s in self.sinks],
            "pipes": [p.toDict() for p in self.pipes],
            "lines": [l.toDict() for l in self.lines],
            "links": self.links
        }


### Enum-Sets und Klassen für die Echtzeitsdaten
class ComponentType(Enum):
    """Enum für die ComponentTypeen der PEA"""
    HAUPTSCHALTER = "MainSwitch"
    SCHUTZSCHALTER = "CircuitBreaker"
    SICHERUNG = "Fuse"
    RELAIS = "Relay"
    NETZTEIL = "PowerSupply"
    BUSKOPPLER = "BusCoupler"
    BUSKLEMME = "BusTerminal"
    FELDGERAET = "FieldDevice"
    KLEMME = "Terminal"

class ChannelType(Enum):
    """Enum für die Kanaltypen einer Busklemme"""
    ANALOG_INPUT = "Analog Input"
    ANALOG_OUTPUT = "Analog Output"
    DIGITAL_INPUT = "Digital Input"
    DIGITAL_OUTPUT = "Digital Output"

@dataclass
class VoltageInfo:
    """VoltageInfo mit Wert, Einheit, Phase und optionalem Nennstrom"""
    value: int # Wert der Spannung
    unit: str = "" # Einheit z.B. "V AC" oder "V DC"
    phase: Optional[str] = None # Phase z.B. "L1", "L1/L2/L3", "-"
    ratedCurrent: Optional[str] = None # Nennstrom
    
    def __str__(self):
        base = f"{self.value} {self.unit}"
        if self.phase and self.phase != "-":
            base += f" | {self.phase}"
        if self.ratedCurrent:
            base += f" / {self.ratedCurrent}"
        return base

    @staticmethod
    def fromString(text: str) -> Optional['VoltageInfo']:
        """VoltageInfo aus einem Text wie '230 | V AC | L1' parsen"""
        if not text or text == "-":
            return None
        parts = [part.strip() for part in str(text).split("|")]
        if len(parts) >= 2:
            try:
                value = int(parts[0])
                unit = parts[1]
                phase = parts[2] if len(parts) > 2 else None
                return VoltageInfo(value=value, unit=unit, phase=phase)
            except (ValueError, IndexError):
                return None
        return None

@dataclass
class Channel:
    """Klasse für einen Kanal"""
    name: Optional[str] = None # Klemmen-Nr./Port
    target: Optional[str] = None # TAG des verbundenen Geräts
    protocol: Optional[str] = None # Protokoll
    wireColor: Optional[str] = None # Leiterfarbe des Kanals
    signal: Optional[str] = None # Signal
    terminal: Optional[str] = None # Anschlussklemme
    function: Optional[str] = None # Funktion

    def toDict(self) -> Dict[str, Any]:
        return {
            'name': self.name,
            'target': self.target,
            'protocol': self.protocol,
            'wireColor': self.wireColor,
            'signal': self.signal,
            'terminal': self.terminal,
            'function': self.function
        }

@dataclass
class Component:
    """Basisklasse für alle Komponenten der PEA"""
    tag: str # Betriebsmittelkennzeichen der Komponente
    compType: ComponentType = None # KomponentenTyp
    manufacturer: Optional[str] = None # Hersteller
    articleNumber: Optional[str] = None # Artikelnummer
    inputVoltage: Optional[VoltageInfo] = None # Hilfsenergie (Feldgeräte) oder Eingangsspannung (andere Komponenten)

    def __str__(self):
        return f"{self.tag} ({self.manufacturer})" if self.manufacturer else f"{self.tag}"

    def toDict(self) -> Dict[str, Any]:
        d = vars(self).copy()
        for key, val in d.items():
            if isinstance(val, Enum):
                d[key] = val.value
            elif isinstance(val, VoltageInfo):
                d[key] = str(val)
        
        if 'channels' in d and isinstance(d['channels'], list):
            d['channels'] = [k.toDict() for k in d['channels']]
        return d
    
@dataclass
class MainSwitch(Component):
    """Klasse für eineb Hauptschalter"""
    model: Optional[str] = None # Modell des Hauptschalters
    poleNumber: Optional[int] = None # Polzahl
    ipRating: Optional[str] = None # Schutzart (Ingress Protection, IP)

    def __post_init__(self):
        self.compType = ComponentType.HAUPTSCHALTER

@dataclass
class CircuitBreaker(Component):
    """Klasse für einen Schutzschalter"""
    model: Optional[str] = None # Modell des Schutzschalters
    deviceType: Optional[str] = None # Schaltertyp
    poleNumber: Optional[int] = None # Polzahl
    
    def __post_init__(self):
        self.compType = ComponentType.SCHUTZSCHALTER

@dataclass
class Fuse(Component):
    """Klasse für eine Sicherung"""
    # ratedCurrent: Optional[int] = None # Nennstromstärke in A
    relay: Optional[str] = None # TAG des zugehörigen Relais
    target: Optional[str] = None # Wohin die Sicherung führt

    def __post_init__(self):
        self.compType = ComponentType.SICHERUNG

    # def __str__(self):
    #     return f"{self.tag} ({self.ratedCurrent}A)" if self.ratedCurrent else f"self.ratedCurrent"

@dataclass
class Relay(Component):
    """Klasse für ein Relais"""
    function: Optional[str] = None # Funktion des Relais
    fuse: Optional[str] = None # TAG der zugehörigen Sicherung
    target: Optional[str] = None # Zu schaltendes Betriebsmittel

    def __post_init__(self):
        self.compType = ComponentType.RELAIS

@dataclass
class PowerSupply(Component):
    """Klasse für ein Netzteil"""
    outputVoltage: Optional[VoltageInfo] = None # Ausgangsspannung des Netzteils
    
    def __post_init__(self):
        self.compType = ComponentType.NETZTEIL

@dataclass
class BusCoupler(Component):
    """Klasse für einen Buskoppler"""
    model: Optional[str] = None # Modell des Buskopplers
    outputVoltage: Optional[VoltageInfo] = None # Ausgangsspannung
    inrushCurrent: Optional[str] = None # Einschaltstrom
    overloadCurrent: Optional[str] = None # Ueberlaststrom

    def __post_init__(self):
        self.compType = ComponentType.BUSKOPPLER

@dataclass
class BusTerminal(Component):
    """Klasse für eine Busklemme"""
    model: Optional[str] = None # Modell der Busklemme
    slot: int = 0 # Steckplatz
    channelType: Optional[ChannelType] = None # KanalTyp
    channels: List[Channel] = field(default_factory=list) # Kanäle der Busklemme

    def __post_init__(self):
        self.compType = ComponentType.BUSKLEMME

@dataclass
class FieldDevice(Component):
    """Klasse für ein Feldgerät (Sensoren, Aktoren, Motoren, usw.)"""
    function: Optional[str] =  None # Funktion des Feldgeräts
    deviceType: Optional[str] = None # Geraetetyp
    model: Optional[str] = None # Modell
    signalType: Optional[str] = None # Signalart
    measRange: Optional[str] = None # Messbereich
    procPressure: Optional[str] = None # Prozessdruck
    procConnection: Optional[str] = None # Prozessanschluss
    currentConsumption: Optional[str] = None # Stromaufnahme in A
    power: Optional[str] = None # Leistung in W
    fuse: Optional[str] = None # Zugehörige Sicherung
    relay: Optional[str] = None # Zugehöriges Relais
    
    def __post_init__(self):
        self.compType = ComponentType.FELDGERAET

@dataclass
class Terminal(Component):
    """Klasse für eine Klemme"""
    group: str = "" # Gruppe der Klemme
    compIn: str = "" # Betriebsmittel/Zugang
    compOut: str = "" # Betriebsmittel/Abgang
    wireColorIn: Optional[str] = None # Leiterfarbe der Zuleitung
    wireColorOut: Optional[str] = None # Leiterfarbe der Ableitung

    def __post_init__(self):
        self.compType = ComponentType.KLEMME


@dataclass
class Pea:
    """Klasse für eine modulare Anlage (Process Equipment Assembly - PEA) mit MTP-Informationen sowie elektrischen Komponenten"""
    name: str = "" # Name der PEA
    insts: List[Instance] = field(default_factory=list) # List aller Instanzen der PEA
    sensacts: list = field(default_factory=list) # Liste aller Sensoren und Aktuatoren der PEA
    procs: list = field(default_factory=list) # Liste aller Prozeduren der PEA
    servs: list = field(default_factory=list) # Liste aller Dienste der PEA
    url: str  = "" # Adresse des OPC UA Servers
    ns: str = "" # Namespace des OPC UA Servers
    nsid: Optional[int] = None # Index der OPC Namespace
    hmis: List[HMI] = field(default_factory=list) # Liste aller HMIs der PEA
    comps: List[Component] = field(default_factory=list) # Liste aller Komponenten der PEA

    def __str__(self):
        """Beschreibung der modularen Anlage (PEA)"""
        descr = f"{self.name}"
        if len(self.comps) > 0:
            counts = Counter(comp.compType for comp in self.comps)
            descr += f"\n   Komponenten: {len(self.comps)} " + "".join([f"\n       - {typ.value}: {count}" for typ, count in sorted(counts.items(), key=lambda x: str(x[0]))])
        if len(self.insts) > 0:
            descr += f"\n\n   Instanzen: {len(self.insts)}" + "".join([f"\n     - {i.name}" for i in self.insts])
        if len(self.servs) > 0:
            descr += f"\n\n   Services: {len(self.servs)}" + "".join([f"\n      - {s.name}" for s in self.servs])
        if len(self.procs) > 0:
            descr += f"\n\n   Prozeduren: {len(self.procs)}" + "".join([f"\n      - {p.name}" for p in self.procs])
        return descr

    def addService(self, serv:Service) -> None:
        """Einen Service zur PEA hinzufügen"""
        self.servs.append(serv)

    def hasService(self, servId:str) -> bool:
        """Überprüfe ob der Service mit dem angegebenen ID existiert"""
        for s in self.servs:
            if s.id == servId or s.refid == servId:
                return True
        return False

    def addUrl(self, url:str) -> None:
        """Eine OPC UA Server-URL zur PEA hinzufügen"""
        self.url = url

    def getUrl(self) -> str:
        """URL des OPC UA Servers zurückgeben"""
        return self.url

    def getService(self, id:str) -> Service:
        """Service mit dem angegebenen ID zurückgeben"""
        for s in self.servs:
            if s.id == id:
                return s
        return None

    def getProcedure(self, procId:str) -> Procedure:
        """Prozedur mit dem angegebenen ID zurückgeben"""
        return next((p for p in self.procs if p.id == procId), None) 

    def hasProcedure(self, procId:str) -> bool:
        """Überprüfe ob die Prozedur mit dem angegebenen ID existiert"""
        for p in self.procs:
            if p.id == procId:
                return True
        return False

    def hasParameter(self, paramId:str) -> bool:
        """Überprüfe ob der Parameter mit dem angegebenen ID existiert"""
        for p in self.procs:
            for param in p.params:
                if param.id == paramId:
                    return True
        return False
        
    def nameMtp(self, name:str) -> None:
        """Einen Namen zur PEA hinzufügen"""
        self.name = name

    def addInstance(self, inst:Instance) -> None:
        """Eine Instanz zur PEA hinzufügen"""
        self.insts.append(inst)

    def hasInstance(self, instId:str) -> bool:
        """Überprüfe ob eine Instanz mit dem angegebenen ID existiert"""
        for i in self.insts:
            if i.id == instId or i.refid == instId:
                return True
        return False

    def getInstance(self, instId:str) -> Instance:
        """Instanz mit dem angegebenen ID zurückgeben"""
        for i in self.insts:
            if i.id == instId or i.refid == instId:
                return i
        return None 

    def getInstanceByName(self, instName:str) -> Instance:
        """Instanz mit dem angegebenen Namen zurückgeben"""
        for i in self.insts:
            if i.name == instName:
                return i
        return None 

    def addComponent(self, comp: Component):
        """Einfügen einer Komponente zur PEA"""
        existing = self.getComponent(comp.tag)
        if existing:
            for key, value in vars(comp).items():
                if key == 'compType':
                    continue
                if value is not None and value != []:
                    setattr(existing, key, value)
        else:
            self.comps.append(comp)

    def getComponent(self, tag: str) -> Optional[Component]:
        """Eine Komponente anhand des TAGs suchen"""
        return next((comp for comp in self.comps if comp.tag == tag), None)

    def getComponentsByType(self, t: ComponentType) -> List[Component]:
        """Filtern der Komponenten nach Typ"""
        return list(filter(lambda comp: comp.compType == t, self.comps))
