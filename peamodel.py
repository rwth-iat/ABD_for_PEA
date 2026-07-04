"""
peamodel.py
===============
    Datenmodell einer modularen Anlage (Process Equipment Assembly, PEA).
    Enthält alle Klassen, die beim Parsen der verschiedenen Datenquellen
    befüllt und anschließend in die AAS exportiert werden.

    Struktur
    --------
    Elektrische Dokumentation (aus Excel-Dateien, befüllt durch peaparser.py):
        ComponentType   Enum der unterstützten Komponententypen
        ChannelType     Enum der Busklemmen-Kanaltypen
        VoltageInfo     Spannungsangabe mit Wert, Einheit, Phase und ggf. Nennstrom
        Channel         Signalkanal einer Busklemme
        Component       Basisklasse aller elektrischen Komponenten
        MainSwitch      Hauptschalter
        CircuitBreaker  Schutzschalter
        Fuse            Sicherung
        Relay           Relais
        PowerSupply     Netzteil
        BusCoupler      Buskoppler
        BusTerminal     Busklemme
        FieldDevice     Feldgerät (Sensor, Aktor, Motor)
        Terminal        Reihen-/Durchgangsklemme im Klemmenplan

    Container:
        Pea             Die modulare Anlage - hält alle obigen Objekte
"""

from typing import Optional, List, Dict, Any
from dataclasses import dataclass, field
from datetime import datetime, date
from collections import Counter
from enum import Enum
from mtpmodel import (Instance, Service, Procedure, HMI, VisualObject, Junction, Sink, Source, Pipe, Line, Port)
from dexpimodel import (PlantInfo, Drawing, Equipment, ILF, PIF, PNSystem, PNSegment)


class ComponentType(Enum):
    """Enum für die Komponententypen der PEA"""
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
    unit: str = "" # Einheit: "V AC" oder "V DC"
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
    """Klasse für einen Hauptschalter"""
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
    microFuse: Optional[str] = None # Feinsicherung
    fuse: Optional[str] = None # Zugehörige Sicherung
    relay: Optional[str] = None # Zugehöriges Relais
    persistentId: Optional[str] = field(default=None)  # COMOS-interne UID
    fullName: Optional[str] = field(default=None)  # z.B. "=A10.A10.HC10.HC10F16"
    pifIds: Optional[list[str]] = field(default_factory=list)  # verknüpfte MSR-Funktionen-IDs
    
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
    instances: List[Instance] = field(default_factory=list) # List aller Instanzen der PEA
    sensorsActuators: list = field(default_factory=list) # Liste aller Sensoren und Aktuatoren der PEA
    procedures: list = field(default_factory=list) # Liste aller Prozeduren der PEA
    services: list = field(default_factory=list) # Liste aller Dienste der PEA
    url: str  = "" # Adresse des OPC UA Servers
    namespace: str = "" # Namespace des OPC UA Servers
    namespaceId: Optional[int] = None # Index der OPC Namespace
    hmis: List[HMI] = field(default_factory=list) # Liste aller HMI-Objekte der PEA
    components: List[Component] = field(default_factory=list) # Liste aller Komponenten der PEA
    # dexpi: Optional["Dexpi"] = None # Geparstes DEXPI-Teilmodell
    # DEXPI-Daten direkt im PEA-Modell (wie MTP/Excel); kein separates Dexpi-Objekt
    plantInfo: PlantInfo = field(default_factory=PlantInfo) # Anlagen-Metadaten (PlantMetadata)
    drawing: Drawing = field(default_factory=Drawing)       # Zeichnungs-Metadaten (ModelMetadata)
    equipments: List[Equipment] = field(default_factory=list)
    ilfs: List[ILF] = field(default_factory=list)
    pifs: List[PIF] = field(default_factory=list)
    pnSystems: List[PNSystem] = field(default_factory=list)
    pnSegments: List[PNSegment] = field(default_factory=list)

    def __str__(self):
        """Beschreibung der modularen Anlage (PEA)"""
        descr = f"{self.name}"
        if len(self.components) > 0:
            counts = Counter(comp.compType for comp in self.components)
        #     descr += f"\n   Components: {len(self.components)} " + "".join([f"\n     - {t.value if t else 'Unknown'}: {c}" for t, c in sorted(counts.items(), key=lambda x: str(x[0]))])
        # if len(self.instances) > 0:
        #     descr += f"\n\n   Instances: {len(self.instances)}" + "".join([f"\n     - {i.name}" for i in self.instances])
        if len(self.services) > 0:
            # descr += f"\n\n   Services: {len(self.services)}" + "".join([f"\n      - {s.name}" for s in self.services])
            descr += f", {len(self.services)} Services: " + "".join([f" - {s.name}" for s in self.services])
        # if len(self.procedures) > 0:
        #     descr += f"\n\n   Procedures: {len(self.procedures)}" + "".join([f"\n        - {p.name}" for p in self.procedures])
        return descr

    def addService(self, serv:Service) -> None:
        """Einen Service zur PEA hinzufügen"""
        self.services.append(serv)

    def hasService(self, servId:str) -> bool:
        """Überprüfe ob der Service mit dem angegebenen ID existiert"""
        for s in self.services:
            if s.id == servId or s.refId == servId:
                return True
        return False

    def addUrl(self, url:str) -> None:
        """Eine OPC UA Server-URL zur PEA hinzufügen"""
        self.url = url

    def getUrl(self) -> str:
        """URL des OPC UA Servers zurückgeben"""
        return self.url

    def getService(self, servId:str) -> Service:
        """Service mit dem angegebenen ID zurückgeben"""
        for s in self.services:
            if s.id == servId:
                return s
        return None

    def getProcedure(self, procId:str) -> Procedure:
        """Prozedur mit dem angegebenen ID zurückgeben"""
        return next((p for p in self.procedures if p.id == procId), None) 

    def hasProcedure(self, procId:str) -> bool:
        """Überprüfe ob die Prozedur mit dem angegebenen ID existiert"""
        for p in self.procedures:
            if p.id == procId:
                return True
        return False

    def hasParameter(self, paramId:str) -> bool:
        """Überprüfe ob der Parameter mit dem angegebenen ID existiert"""
        for p in self.procedures:
            for param in p.parameters:
                if param.id == paramId:
                    return True
        return False
        
    def nameMtp(self, name:str) -> None:
        """Einen Namen zur PEA hinzufügen"""
        self.name = name

    def addInstance(self, inst:Instance) -> None:
        """Eine Instanz zur PEA hinzufügen"""
        self.instances.append(inst)

    def hasInstance(self, instId:str) -> bool:
        """Überprüfe ob eine Instanz mit dem angegebenen ID existiert"""
        for i in self.instances:
            if i.id == instId or i.refId == instId:
                return True
        return False

    def getInstance(self, instId:str) -> Instance:
        """Instanz mit dem angegebenen ID zurückgeben"""
        for i in self.instances:
            if i.id == instId or i.refId == instId:
                return i
        return None 

    def getInstanceByName(self, instName:str) -> Instance:
        """Instanz mit dem angegebenen Namen zurückgeben"""
        for i in self.instances:
            if i.name == instName:
                return i
        return None 

    def addComponent(self, comp: Component):
        """Einfügen einer Komponente zur PEA"""
        existing = self.getComponent(comp.tag)
        # Überprüfe vor dem Einfügen, ob die Komponente bereits existiert 
        if existing:
            for key, value in vars(comp).items():
                if key == 'compType':
                    continue
                if value is not None and value != []:
                    setattr(existing, key, value)
        else:
            self.components.append(comp)

    def getComponent(self, tag: str) -> Optional[Component]:
        """Eine Komponente anhand des TAGs suchen"""
        return next((comp for comp in self.components if comp.tag == tag), None)

    def getComponentsByType(self, typ: ComponentType) -> List[Component]:
        """Filtern der Komponenten nach Typ"""
        return [comp for comp in self.components if comp.compType == typ]
        # return list(filter(lambda comp: comp.compType == typ, self.components))
