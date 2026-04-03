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
            "refInstance": self.refInst,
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
        self.name:str = "" # Name der Pipe
        self.direct:bool = False # ob die Pipe ausgerichtet ist oder nicht
        self.ep:str = "" # Edge-Pfad der Pipe
        self.zindex:int = 0 # the z Index der Pipe
        self.ports:list[Port] = [] # Liste aller Ports der Pipe
        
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
        self.type:str = "" # Typ der Linie, entweder Funktion oder Messung
        self.name:str = "" # Name der Linie
        self.ep:str = "" # Edge-Pfad der Linie
        self.zindex:int = 0 # z Index der Linie
        self.ports:list[Port] = [] # Liste aller Ports der Linie
        
    def toDict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "name": self.name,
            "edege path": self.ep,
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
        self.lines:list[Line] = [] # Liste aller Funktionlinien der HMI Instanz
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
class KomponentenTyp(Enum):
    """Enum für die Komponententypen der PEA"""
    HAUPTSCHALTER = "Hauptschalter"
    SCHUTZSCHALTER = "Schutzschalter"
    SICHERUNG = "Sicherung"
    RELAIS = "Relais"
    NETZTEIL = "Netzteil"
    BUSKOPPLER = "Buskoppler"
    BUSKLEMME = "Busklemme"
    FELDGERAET = "Feldgeraet"
    KLEMME = "Klemme"

class KanalTyp(Enum):
    """Enum für die Kanaltypen einer Busklemme"""
    ANALOG_INPUT = "Analog Input"
    ANALOG_OUTPUT = "Analog Output"
    DIGITAL_INPUT = "Digital Input"
    DIGITAL_OUTPUT = "Digital Output"

@dataclass
class SpannungsAngabe:
    """Spannungsangabe mit Wert, Einheit, Phase und optionalem Nennstrom"""
    wert: int
    einheit: str = ""       # z.B. "V AC" oder "V DC"
    phase: Optional[str] = None     # z.B. "L1", "L1/L2/L3", "-"
    nennstrom: Optional[str] = None
    
    def __str__(self):
        base = f"{self.wert} {self.einheit}"
        if self.phase and self.phase != "-":
            base += f" | {self.phase}"
        if self.nennstrom:
            base += f" / {self.nennstrom}"
        return base

    @staticmethod
    def fromString(text: str) -> Optional['SpannungsAngabe']:
        """Spannungsangabe aus einem Text wie '230 | V AC | L1' parsen"""
        if not text or text == "-":
            return None
        parts = [part.strip() for part in str(text).split("|")]
        if len(parts) >= 2:
            try:
                wert = int(parts[0])
                einheit = parts[1]
                phase = parts[2] if len(parts) > 2 else None
                return SpannungsAngabe(wert=wert, einheit=einheit, phase=phase)
            except (ValueError, IndexError):
                return None
        return None

@dataclass
class Kanal:
    """Klasse für einen Kanal"""
    bezeichnung: Optional[str] = None       # Klemmen-Nr./Port
    ziel: Optional[str] = None              # TAG des verbundenen Geräts
    protokoll: Optional[str] = None
    leiterfarbe: Optional[str] = None
    signal: Optional[str] = None
    klemme: Optional[str] = None            # Anschlussklemme
    funktion: Optional[str] = None

    def toDict(self) -> Dict[str, Any]:
        return {
            'bezeichnung': self.bezeichnung,
            'ziel': self.ziel,
            'protokoll': self.protokoll,
            'leiterfarbe': self.leiterfarbe,
            'signal': self.signal,
            'klemme': self.klemme,
            'funktion': self.funktion
        }

@dataclass
class Komponente:
    """Basisklasse für alle Komponenten der PEA"""
    tag: str        # Betriebsmittelkennzeichen
    typ: KomponentenTyp
    hersteller: Optional[str] = None
    artikelNummer: Optional[str] = None
    nennspannungEingang: Optional[SpannungsAngabe] = None      # Hilfsenergie (Feldgeräte) oder Nennspannung (andere Komponenten)

    def __str__(self):
        return f"{self.tag} ({self.hersteller})" if self.hersteller else f"{self.tag}"

    def toDict(self) -> Dict[str, Any]:
        d = vars(self).copy()
        for key, val in d.items():
            if isinstance(val, Enum):
                d[key] = val.value
            elif isinstance(val, SpannungsAngabe):
                d[key] = str(val)
        
        if 'kanaele' in d and isinstance(d['kanaele'], list):
            d['kanaele'] = [k.toDict() for k in d['kanaele']]
        return d
    
@dataclass
class Hauptschalter(Komponente):
    """Klasse für eineb Hauptschalter"""
    modell: Optional[str] = None
    polzahl: Optional[int] = None
    schutzart: Optional[str] = None

    def __post_init__(self):
        self.typ = KomponentenTyp.HAUPTSCHALTER

@dataclass
class Schutzschalter(Komponente):
    """Klasse für einen Schutzschalter"""
    modell: Optional[str] = None
    schalterTyp: Optional[str] = None
    polzahl: Optional[int] = None
    
    def __post_init__(self):
        self.typ = KomponentenTyp.SCHUTZSCHALTER

@dataclass
class Sicherung(Komponente):
    """Klasse für eine Sicherung"""
    relais: Optional[str] = None        # TAG des zugehörigen Relais
    ziel: Optional[str] = None        # Wohin die Sicherung führt

    def __post_init__(self):
        self.typ = KomponentenTyp.SICHERUNG

@dataclass
class Relais(Komponente):
    """Klasse für ein Relais"""
    funktion: Optional[str] = None
    sicherung: Optional[str] = None     # TAG der zugehörigen Sicherung
    ziel: Optional[str] = None      # Zu schaltendes Betriebsmittel

    def __post_init__(self):
        self.typ = KomponentenTyp.RELAIS

@dataclass
class Netzteil(Komponente):
    """Klasse für ein Netzteil"""
    nennspannungAusgang: Optional[SpannungsAngabe] = None
    
    def __post_init__(self):
        self.typ = KomponentenTyp.NETZTEIL

@dataclass
class Buskoppler(Komponente):
    """Klasse für einen Buskoppler"""
    modell: Optional[str] = None
    nennspannungAusgang: Optional[SpannungsAngabe] = None
    einschaltstrom: Optional[str] = None
    ueberlaststrom: Optional[str] = None

    def __post_init__(self):
        self.typ = KomponentenTyp.BUSKOPPLER

@dataclass
class Busklemme(Komponente):
    """Klasse für eine Busklemme"""
    modell: Optional[str] = None
    steckplatz: int = 0
    kanalTyp: Optional[KanalTyp] = None
    kanaele: List[Kanal] = field(default_factory=list)

    def __post_init__(self):
        self.typ = KomponentenTyp.BUSKLEMME

@dataclass
class Feldgeraet(Komponente):
    """Klasse für ein Feldgerät (Sensoren, Aktoren, Motoren, usw.)"""
    funktion: Optional[str] =  None         # Funktion des Feldgeräts
    geraeteTyp: Optional[str] = None
    modell: Optional[str] = None
    signalart: Optional[str] = None
    messbereich: Optional[str] = None
    prozessdruck: Optional[str] = None
    prozessanschluss: Optional[str] = None
    stromaufnahme: Optional[str] = None     # Stromaufnahme in A
    leistung: Optional[str] = None          # Leistung in W
    feinsicherung: Optional[str] = None     # Feinsicherung
    sicherung: Optional[str] = None         # Zugehörige Sicherung
    relais: Optional[str] = None            # Zugehöriges Relais
    
    def __post_init__(self):
        if self.typ != KomponentenTyp.FELDGERAET:
            self.typ = KomponentenTyp.FELDGERAET

@dataclass
class Klemme(Komponente):
    """Klasse für eine Klemme"""
    eingang: str = ""       # Betriebsmittel/Zugang
    ausgang: str = ""       # Betriebsmittel/Abgang
    leiterfarbeEingang: Optional[str] = None        # Leiterfarbe der Zuleitung
    leiterfarbeAusgang: Optional[str] = None        # Leiterfarbe der Ableitung

    def __post_init__(self):
        self.typ = KomponentenTyp.KLEMME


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
    
    komponenten: List[Komponente] = field(default_factory=list) # Liste aller Komponenten der PEA

    def __str__(self):
        """Beschreibung der modularen Anlage (PEA)"""
        descr = f"{self.name}"
        if len(self.komponenten) > 0:
            counts = Counter(k.typ for k in self.komponenten)
            descr += f"\n   Komponenten: {len(self.komponenten)} " + "".join([f"\n       - {typ.value}: {count}" for typ, count in sorted(counts.items(), key=lambda x: str(x[0]))])
        if len(self.insts) > 0:
            descr += f"\n\n   Instanzen: {len(self.insts)}" + "".join([f"\n     - {i.name}" for i in self.insts])
        if len(self.servs) > 0:
            descr += f"\n\n   Services: {len(self.servs)}" + "".join([f"\n      - {s.name}" for s in self.servs])
        if len(self.procs) > 0:
            descr += f"\n\n   Prozeduren: {len(self.procs)}" + "".join([f"\n      - {p.name}" for p in self.procs])
        return descr

    def addService(self, serv:Service) -> None:
        """Ein Service zur PEA hinzufügen"""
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

    def addComponent(self, komponente: Komponente):
        """Einfügen einer Komponente zur PEA"""
        existing = self.getComponent(komponente.tag)
        if existing:
            for key, value in vars(komponente).items():
                if value is not None and value != []:
                    setattr(existing, key, value)
        else:
            self.komponenten.append(komponente)

    def getComponent(self, tag: str) -> Optional[Komponente]:
        """Suche einer Komponente anhand des TAGs"""
        return next((komponente for komponente in self.komponenten if komponente.tag == tag), None)

    def getComponentsByType(self, typ: KomponentenTyp) -> List[Komponente]:
        """Filtern der Komponenten nach Typ"""
        return list(filter(lambda k: k.typ == typ, self.komponenten))
