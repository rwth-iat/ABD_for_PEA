"""
dexpimodel.py
=============
Datenmodell des DEXPI/Proteus-Parsers (aus dexpiparser.py ausgegliedert, A+B2).
Enthaelt die Dataclasses (PlantInfo, Label, Drawing, Line, Nozzle, Equipment,
ILF, PIF, PNSystem, PNSegment, Dexpi) inkl. getSummary() und toJson().
"""
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Optional
from pathlib import Path
import dataclasses
import json
import shutil

TERMINAL_WIDTH = 65 # shutil.get_terminal_size().columns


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
    systemVendor: str = ""
    originSystem: str = "" # z.B. "COMOS"
    originVersion: str = "" # z.B. "10.5.0.0.0"
    date: str = ""
    time: str = ""
    is3D: str = ""
    discipline: str = ""
    units: dict = field(default_factory=dict) # Distance, Pressure, etc.

@dataclass
class Label:
    """Label-Element innerhalb von Drawing"""
    labelId: str
    componentClass: str = ""
    classUri: str = ""
    componentName: str = ""
    position: Optional[tuple] = (0,0,0)

@dataclass
class Drawing:
    """Drawing-Element: Name und Titel der R&I-Zeichnung"""
    name: str = "" # z.B. "FB.001"
    drawingType: str = "" # z.B. "PID"
    title: str = "" # z.B. "R&I-Fließschema …"
    labels: list[Label] = field(default_factory=list)

@dataclass
class Line:
    """Grafisches Line-Element
    Eine Linie hat zwei Koordinaten: Start und Ende
    """
    lineId: str = ""
    presentation: dict = field(default_factory=dict) # (LineType, LineWeight, Farbe R/G/B, Layer)
    coordinates: list = field(default_factory=list) # [(x,y,z), ...]
    attributes: dict = field(default_factory=dict)

@dataclass
class Nozzle:
    """Stutzen eines Equipment-Objekts"""
    nozzleId: str
    tagName: str
    componentName: str = ""
    componentClass: str = ""
    classUri: str = ""
    description: str = ""
    componentType: str = ""
    status: str = ""
    isVirtual: str = ""
    attributes: dict = field(default_factory=dict)
    lines: list[Line] = field(default_factory=list) # grafische <Line>-Elemente des Stutzens

@dataclass
class Equipment:
    """Equipment-Objekt (Pumpe, Behälter, Wärmetauscher, etc.)"""
    eqId: str
    tagName: str 
    componentClass: str
    classUri: str = ""
    componentName: str = ""
    componentType: str = ""
    status: str = ""
    position: Optional[tuple] = (0,0,0)
    connections: list[str] = field(default_factory=list)
    nozzles: list[Nozzle] = field(default_factory=list)
    attributes: dict = field(default_factory=dict)
    lines: list[Line] = field(default_factory=list) # grafische <Line>-Elemente des Equipments
    subEquipments: list["Equipment"] = field(default_factory=list) # enthaltene Equipments
    parentId: Optional[str] = None

@dataclass
class ILF:
    """InstrumentationLoopFunction (z.B. HC10F16, HC10T10)"""
    ilfId: str
    tagName: str
    componentClass: str = ""
    classUri: str = ""
    status: str = ""
    pifIds: list[str] = field(default_factory=list) # verknüpfte PIF-IDs (via Association)
    attributes: dict = field(default_factory=dict)

@dataclass
class PIF:
    """ProcessInstrumentationFunction - grafischer MSR-Block (Kreissymbol)"""
    pifId: str
    tagName: str
    componentClass: str = ""
    componentName: str = ""
    classUri: str = ""
    componentType: str = ""
    status: str = ""
    position: Optional[tuple] = (0,0,0)
    attributes: dict = field(default_factory=dict)

@dataclass
class PNSegment:
    """PipingNetworkSegment innerhalb PipingNetworkSystem"""
    segId: str
    tagName: str
    componentClass: str = ""
    classUri: str = ""
    status: str = ""
    fromEquipment: str = ""
    toEquipment: str = ""
    medium: str = ""
    attributes: dict = field(default_factory=dict)

@dataclass
class PNSystem:
    """PipingNetworkSystem + enthaltenes PipingNetworkSegment"""
    pnsId: str
    tagName: str
    componentClass: str = ""
    classUri: str = ""
    status: str = ""
    segments: list[PNSegment] = field(default_factory=list)
    attributes: dict = field(default_factory=dict)


@dataclass
class Dexpi:
    """Gesamtergebnis eines parseDexpi()-Aufrufs"""
    plantInfo: PlantInfo = field(default_factory=PlantInfo)
    drawing: Drawing = field(default_factory=Drawing)
    equipments: list[Equipment] = field(default_factory=list)
    ilfs: list[ILF] = field(default_factory=list)
    pifs: list[PIF] = field(default_factory=list)
    pnSystems: list[PNSystem] = field(default_factory=list)
    pnSegments: list[PNSegment] = field(default_factory=list)
    # errors: list[str] = field(default_factory=list)

    # Schnellzugriff-Indizes (werden nach dem Parsen aufgebaut)
    eqByTag: dict = field(default_factory=dict, repr=False)
    ilfByTag: dict = field(default_factory=dict, repr=False)
    pnsByTag: dict = field(default_factory=dict, repr=False)

    def __post_init__(self):
        # Indizes erst nach vollständigem Parsen sinnvoll
        pass

    def buildIndices(self):
        """Interne Tag -> Objekt-Indizes aufbauen (nach dem Parsen aufrufen)"""
        self.eqByTag = {e.tagName: e for e in self.equipments}
        self.ilfByTag = {l.tagName: l for l in self.ilfs}
        self.pnsByTag = {p.tagName: p for p in self.pnSystems}

    def getEquipmentByTag(self, tag: str) -> Optional[Equipment]:
        return self.eqByTag.get(tag)

    def getIlfByTag(self, tag: str) -> Optional[ILF]:
        return self.ilfByTag.get(tag)

    def getPNSystemByTag(self, tag: str) -> Optional[PNSystem]:
        return self.pnsByTag.get(tag)

    def getSummary(self) -> str:
        """
        Lesbare Zusammenfassung der geparsten DEXPI-Daten als String.
 
        Returns:
            Mehrzeiliger String zur Ausgabe im Terminal.
        """
        totalNozzles = sum(len(e.nozzles) for e in self.equipments)
        totalEqLines = sum(len(e.lines) for e in self.equipments)
        totalNzLines = sum(len(n.lines) for e in self.equipments for n in e.nozzles)
        nestedEquip = sum(1 for e in self.equipments if e.parentId)
 
        lines = [
            "=" * TERMINAL_WIDTH,
            f"  DEXPI-Zusammenfassung: {self.drawing.name}",
            "=" * TERMINAL_WIDTH,
            f"  Zeichnung        : {self.drawing.title or self.drawing.name}",
            f"  Typ              : {self.drawing.drawingType}",
            f"  Schema-Version   : {self.plantInfo.schemaVersion}",
            f"  Ursprungssystem  : {self.plantInfo.originSystem} {self.plantInfo.originVersion}".replace("COMOS COMOS", "COMOS"),
            f"  Datum            : {self.plantInfo.date}",
            "",
            f"  Equipment        : {len(self.equipments)}   (davon {totalNozzles} Nozzles, {nestedEquip} verschachtelt)",
            f"  Linien           : {totalEqLines} an Equipments, {totalNzLines} an Nozzles",
            f"  Messkreise (ILF) : {len(self.ilfs)}",
            f"  MSR-Funktionen   : {len(self.pifs)}",
            f"  Rohrsysteme      : {len(self.pnSystems)}    (davon {sum(len(p.segments) for p in self.pnSystems)} Segmente)",
            f"  Labels           : {len(self.drawing.labels)}",
            "",
        ]
 
        # Equipment mit Nozzles
        if self.equipments:
            # COMOS-Templatepfade (@30|...) herausfiltern - keine menschenlesbaren TAGs
            realEq = [e for e in self.equipments if e.tagName and not e.tagName.startswith("@")]
            if realEq:
                lines.append("  Equipment:")
                idToTag = {e.eqId: e.tagName for e in self.equipments}
                for eq in realEq:
                    nozzleStr = f"  [{len(eq.nozzles)} Nozzles: {', '.join(n.tagName for n in eq.nozzles)}]" if eq.nozzles else ""
                    lineStr = f"    ({len(eq.lines)} Linien)" if eq.lines else ""
                    if eq.subEquipments:
                        subStr = f" -> enthält: {', '.join(s.tagName or s.eqId for s in eq.subEquipments)}"
                    elif eq.parentId:
                        subStr = f" -> Teil von: {idToTag.get(eq.parentId, eq.parentId)}"
                    else:
                        subStr = ""
                    lines.append(f"    |- {eq.tagName:10s}  {eq.componentClass}{nozzleStr}{lineStr}{subStr}")
                lines.append("")
 
        # Messkreise (ILF)
        if self.ilfs:
            lines.append("  Messkreise (ILF):")
            for ilf in self.ilfs:
                function    = ilf.attributes.get("Komplette Funktion", "")
                description = ilf.attributes.get("Description", "")
                pifStr = f"  -> {len(ilf.pifIds)} PIF" if ilf.pifIds else ""
                lines.append(f"    |- {ilf.tagName:10s}  [{function}]  {description}{pifStr}")
            lines.append("")
 
        # Rohrsysteme (inkl. enthaltener Segmente)
        if self.pnSystems:
            totalSeg = sum(len(p.segments) for p in self.pnSystems)
            lines.append(f"  Rohrsysteme ({len(self.pnSystems)} Systeme, {totalSeg} Segmente):")
            for pns in self.pnSystems:
                tag = pns.tagName or "-"
                lines.append(f"    |- {tag:10s}  ({len(pns.segments)} Segment(e))")
                for seg in pns.segments:
                    medium = seg.medium or "-"
                    route  = f"{seg.fromEquipment or '?'} -> {seg.toEquipment or '?'}"
                    segTag = seg.tagName or "-"
                    lines.append(f"        {segTag:6s}  {route:20s}  Medium: {medium}")
            lines.append("")
 
        # Fehler
        # if self.errors:
        #     lines.append(f"  FEHLER: {len(self.errors)}")
        #     for err in self.errors:
        #         lines.append(f"    |- {err}")
        #     lines.append("")
 
        lines.append("=" * TERMINAL_WIDTH)
        return "\n".join(lines)

    
    def toJson(self) -> str:
        """
        Gesamtes Ergebnis als JSON-String serialisieren.
        Tuples (z.B. Position) werden als Liste exportiert.
        Interne Index-Dicts (eqByTag, ilfByTag, pnsByTag) werden ausgeschlossen.
        """
        excluded = {"eqByTag", "ilfByTag", "pnsByTag"}
 
        def asDict(obj):
            """Dataclass rekursiv in dict umwandeln, ausgeschlossene Felder überspringen.
            
            'subEquipments' wird kompakt als Liste der eqIds exportiert - 
            die vollständigen Sub-Equipment-Objekte stehen ohnehin in der flachen Liste
            'equipments', sodass eine doppelte Serialisierung vermieden wird
            """
            if dataclasses.is_dataclass(obj) and not isinstance(obj, type):
                out = {}
                for f in dataclasses.fields(obj):
                    if f.name in excluded:
                        continue
                    value = getattr(obj, f.name)
                    if f.name == "subEquipments":
                        out[f.name] = [se.eqId for se in value]
                    elif f.name == "segments":
                        out[f.name] = [s.segId for s in value]
                    else:
                        out[f.name] = asDict(value)

                return out
            if isinstance(obj, dict):
                return {k: asDict(v) for k, v in obj.items()}
            if isinstance(obj, (list, tuple)):
                return [asDict(i) for i in obj]
            if obj is None or isinstance(obj, (str, int, float, bool)):
                return obj
            # return f"<Not JSON serializable: {type(obj).__name__}>"
 
        return json.dumps(
            asDict(self),
            ensure_ascii=False,
            indent=2,
        )
 
    def exportJson(self, outputPath: str) -> None:
        """
        Ergebnis als JSON-Datei speichern.
 
        Args:
            outputPath: Zielpfad, z.B. "output/dexpi_result.json"
        """
        path = Path(outputPath)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(self.toJson(), encoding="utf-8")
        print(f"  DEXPI JSON exportiert: {path.resolve()}")
