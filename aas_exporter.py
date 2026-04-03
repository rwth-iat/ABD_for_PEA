"""
aas_exporter.py
===============
Konvertiert ein Pea-Objekt in eine standardkonforme Verwaltungsschale (AAS)
und exportiert sie als AASX-Paketdatei.

Die AAS wird in vier Submodelle aufgeteilt:

    1. Identifikation       Basisinformationen der PEA (Name, OPC-UA-URL, Namespace)
    2. Komponenten          Elektrische Komponenten mit typspezifischen Attributen
    3. MTP                  Services, Prozeduren und MTP-Instanzen
    4. Klemmenplan          Klemmen und Busklemmen mit Kanälen

Verwendung
----------
    from peaparser import PeaParser
    from aas_exporter import AasExporter

    parser = PeaParser("Artefakte")
    pea = parser.parse()

    exporter = AasExporter(pea)
    exporter.export("HC10.aasx")

Abhängigkeiten
--------------
    pip install basyx-python-sdk
"""

from __future__ import annotations
import basyx.aas.adapter.aasx as aasx
import basyx.aas.model as aas
from typing import Optional
from pathlib import Path
from peamodel import *
import re


### Hilfsfunktionen
def property(id_short: str, value: Optional[object], value_type=aas.datatypes.String) -> Optional[aas.Property]:
    """Eine AAS-Property erstellen, None zurückgeben wenn der Wert leer ist"""
    if value is None or str(value).strip() in (None, "", "None", "-"):
        return None
    
    if value_type == aas.datatypes.Int:
        val = int(value)
    elif value_type == aas.datatypes.Float:
        val = float(value)
    elif value_type == aas.datatypes.Boolean:
        val = bool(value)
    else:
        val = str(value)

    return aas.Property(
        id_short=cleanStr(id_short),
        value_type=value_type,
        value=val
    )

def cleanStr(text: str) -> str:
    """Einen String für die Verwendung als AAS id_short bereinigen.
    AAS id_short darf nur Buchstaben, Ziffern und Unterstriche enthalten und muss mit einem Buchstaben beginnen"""
    cleaned = re.sub(r'[^a-zA-Z0-9_]', '_', str(text))
    if cleaned and cleaned[0].isdigit():
        cleaned = "ID_" + cleaned
    return cleaned or "Unbekannt"

def collection(id_short: str, *elements) -> aas.SubmodelElementCollection:
    """Eine SubmodelElementCollection mit den angegebenen Elementen erstellen"""
    col = aas.SubmodelElementCollection(id_short=cleanStr(id_short))
    for elem in elements:
        if elem is not None:
            col.value.add(elem)
    return col


class AasExporter:
    """Ein Pea-Objekt in eine AAS konvertieren und sie als AASX exportieren"""
    def __init__(self, pea: Pea):
        self.pea = pea
        self.store = aas.DictObjectStore()
        self.baseIRI = f"urn:pea:{cleanStr(pea.name).lower()}"

    def export(self, filepath: str | Path) -> None:
        """Die AAS erzeugen und sie als AASX-Datei speichern"""
        filepath = Path(filepath)

        # Submodelle erzeugen
        sm_identifikation = self.submodelIdentification()
        sm_komponenten = self.submodelComponents()
        sm_mtp = self.submodelMtp()
        sm_klemmen = self.submodelTerminalPlan()

        # AAS erzeugen
        shell = aas.AssetAdministrationShell(
            id_=f"{self.baseIRI}:aas",
            asset_information=aas.AssetInformation(
                global_asset_id=f"{self.baseIRI}:asset",
                asset_kind=aas.AssetKind.INSTANCE
            ),
            submodel={
                aas.ModelReference.from_referable(sm_identifikation),
                aas.ModelReference.from_referable(sm_komponenten),
                aas.ModelReference.from_referable(sm_mtp),
                aas.ModelReference.from_referable(sm_klemmen),
            }
        )

        # Alle Objekte im Store ablegen
        for obj in [shell, sm_identifikation, sm_komponenten, sm_mtp, sm_klemmen]:
            self.store.add(obj)

        # Als AASX exportieren
        object_ids = {shell.id, sm_identifikation.id, sm_komponenten.id, sm_mtp.id, sm_klemmen.id}
        file_store = aasx.DictSupplementaryFileContainer()
        with aasx.AASXWriter(str(filepath)) as writer:
            writer.write_aas_objects(
                part_name=f"/aasx/{cleanStr(self.pea.name)}.json",
                object_ids=object_ids,
                object_store=self.store,
                file_store=file_store
            )

        print(f"AASX exportiert: {filepath}")

    ### Submodell 1: Identifikation
    def submodelIdentification(self) -> aas.Submodel:
        """Basisinformationen der PEA"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:identifikation")
        sm.id_short = "Identifikation"

        for elem in [property("Name", self.pea.name), property("OpcUaUrl", self.pea.url), property("Namespace", self.pea.ns)]:
            if elem is not None:
                sm.submodel_element.add(elem)

        return sm

    ### Submodell 2: Komponenten
    def submodelComponents(self) -> aas.Submodel:
        """Alle elektrischen Komponenten der PEA"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:komponenten")
        sm.id_short = "Komponenten"

        for k in self.pea.comps:
            col = self.componentToCollection(k)
            if col is not None:
                sm.submodel_element.add(col)

        return sm

    def componentToCollection(self, k: Komponente) -> aas.SubmodelElementCollection:
        """Eine Komponente in eine SubmodelElementCollection umwandeln"""
        col = aas.SubmodelElementCollection(id_short=cleanStr(k.tag))

        # Gemeinsame Basisattribute
        for elem in [
            property("TAG",            k.tag),
            property("Typ",            k.typ.value),
            property("Hersteller",     k.hersteller),
            property("Artikelnummer",  k.artikelNummer),
            property("Eingangsspannung",   k.nennspannungEingang)
        ]:
            if elem is not None:
                col.value.add(elem)

        # Typspezifische Attribute
        if isinstance(k, Feldgeraet):
            for elem in [
                property("Funktion",           k.funktion),
                property("Geraetetyp",         k.geraeteTyp),
                property("Modell",             k.modell),
                property("Signalart",          k.signalart),
                property("Messbereich",        k.messbereich),
                property("Prozessdruck",       k.prozessdruck),
                property("Prozessanschluss",   k.prozessanschluss),
                property("Stromaufnahme",      k.stromaufnahme),
                property("Leistung",           k.leistung),
                property("Feinsicherung",      k.feinsicherung)
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Busklemme):
            for elem in [
                property("Modell",     k.modell),
                property("Steckplatz", k.steckplatz, aas.datatypes.Int),
                property("Kanaltyp",   k.kanalTyp.value if k.kanalTyp else None)
            ]:
                if elem is not None:
                    col.value.add(elem)
            if k.kanaele:
                col.value.add(self.channelsToCollection(k.kanaele))

        elif isinstance(k, Buskoppler):
            for elem in [
                property("Modell",             k.modell),
                property("Ausgangsspannung",    k.nennspannungAusgang),
                property("Einschaltstrom",     k.einschaltstrom),
                property("Ueberlaststrom",     k.ueberlaststrom),
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Hauptschalter):
            for elem in [
                property("Modell",     k.modell),
                property("Polzahl",    k.polzahl, aas.datatypes.Int),
                property("Schutzart",  k.schutzart),
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Schutzschalter):
            for elem in [
                property("Modell",         k.modell),
                property("Schaltertyp",    k.schalterTyp),
                property("Polzahl",        k.polzahl, aas.datatypes.Int),
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Netzteil):
            p = property("Ausgangsspannung", k.nennspannungAusgang)
            if p:
                col.value.add(p)

        elif isinstance(k, Sicherung):
            for elem in [
                property("Relais", k.relais),
                property("Ziel",   k.ziel),
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Relais):
            for elem in [
                property("Funktion",   k.funktion),
                property("Sicherung",  k.sicherung),
                property("Ziel",       k.ziel),
            ]:
                if elem is not None:
                    col.value.add(elem)

        elif isinstance(k, Klemme):
            for elem in [
                property("Eingang",            k.eingang),
                property("Ausgang",            k.ausgang),
                property("LeiterfarbeEingang", k.leiterfarbeEingang),
                property("LeiterfarbeAusgang", k.leiterfarbeAusgang),
            ]:
                if elem is not None:
                    col.value.add(elem)

        return col

    def channelsToCollection(self, kanaele: list[Kanal]) -> aas.SubmodelElementCollection:
        """Eine Liste von Kanälen in eine verschachtelte Collection umwandeln"""
        channelsCol = aas.SubmodelElementCollection(id_short="Kanaele")
        for i, kanal in enumerate(kanaele):
            label = cleanStr(kanal.bezeichnung) if kanal.bezeichnung else f"Kanal_{i+1}"
            channelCol = aas.SubmodelElementCollection(id_short=label)
            for elem in [
                property("Bezeichnung",    kanal.bezeichnung),
                property("Ziel",           kanal.ziel),
                property("Protokoll",      kanal.protokoll),
                property("Leiterfarbe",    kanal.leiterfarbe),
                property("Signal",         kanal.signal),
                property("Klemme",         kanal.klemme),
                property("Funktion",       kanal.funktion)
            ]:
                if elem is not None:
                    channelCol.value.add(elem)
            channelsCol.value.add(channelCol)
        return channelsCol

    ### Submodell 3: MTP
    def submodelMtp(self) -> aas.Submodel:
        """MTP-Informationen: Services, Prozeduren und Instanzen"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:mtp")
        sm.id_short = "MTP"

        # Services
        if self.pea.servs:
            servicesCol = aas.SubmodelElementCollection(id_short="Services")
            for serv in self.pea.servs:
                servicesCol.value.add(self.serviceToCollection(serv))
            sm.submodel_element.add(servicesCol)

        # Sensoren und Aktuatoren
        if self.pea.sensacts:
            sensactsCol = aas.SubmodelElementCollection(id_short="SensorenAktuatoren")
            for inst in self.pea.sensacts:
                sensactsCol.value.add(self.instanceToCollection(inst))
            sm.submodel_element.add(sensactsCol)

        return sm

    def serviceToCollection(self, serv: Service) -> aas.SubmodelElementCollection:
        """Einen Service in eine Collection umwandeln"""
        col = aas.SubmodelElementCollection(id_short=cleanStr(serv.name))
        for elem in [
            property("Name",   serv.name),
            property("ID",     serv.id),
            property("RefID",  serv.refid)
        ]:
            if elem is not None:
                col.value.add(elem)

        if serv.procs:
            procs_col = aas.SubmodelElementCollection(id_short="Prozeduren")
            for proc in serv.procs:
                procs_col.value.add(self.procedureToCollection(proc))
            col.value.add(procs_col)

        return col

    def procedureToCollection(self, proc: Procedure) -> aas.SubmodelElementCollection:
        """Eine Prozedur in eine Collection umwandeln"""
        col = aas.SubmodelElementCollection(id_short=cleanStr(proc.name))
        for elem in [
            property("Name",           proc.name),
            property("ID",             proc.id),
            property("SelfCompleting", proc.compl)
        ]:
            if elem is not None:
                col.value.add(elem)

        if proc.params:
            params_col = aas.SubmodelElementCollection(id_short="Parameter")
            for param in proc.params:
                params_col.value.add(self.instanceToCollection(param))
            col.value.add(params_col)

        return col

    def instanceToCollection(self, inst: Instance) -> aas.SubmodelElementCollection:
        """Eine MTP-Instanz in eine Collection umwandeln"""
        col = aas.SubmodelElementCollection(id_short=cleanStr(inst.name))
        for elem in [
            property("Name",       inst.name),
            property("ID",         inst.id),
            property("RefID",      inst.refid),
            property("Einheit",    inst.unit),
            property("Min",        inst.min),
            property("Max",        inst.max),
            property("Default",    inst.default)
        ]:
            if elem is not None:
                col.value.add(elem)
        return col

    ### Submodell 4: Klemmenplan
    def submodelTerminalPlan(self) -> aas.Submodel:
        """Klemmen und Busklemmen mit vollständiger Verdrahtung"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:klemmenplan")
        sm.id_short = "Klemmenplan"

        klemmen = self.pea.getComponentsByType(KomponentenTyp.KLEMME)
        for k in klemmen:
            sm.submodel_element.add(self.componentToCollection(k))

        busklemmen = self.pea.getComponentsByType(KomponentenTyp.BUSKLEMME)
        if busklemmen:
            busCol = aas.SubmodelElementCollection(id_short="Busklemmen")
            for bk in busklemmen:
                busCol.value.add(self.componentToCollection(bk))
            sm.submodel_element.add(busCol)

        return sm


### Hauptmethode
if __name__ == "__main__":
    from peaparser import PeaParser, TESTPATH

    parser = PeaParser(TESTPATH)
    pea = parser.parse()

    exporter = AasExporter(pea)
    exporter.export(f"{TESTPATH}/{pea.name}.aasx")