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
def semanticId(iri: str) -> aas.ExternalReference:
    """Externe semantische Referenz (IRI) erstellen"""
    return aas.ExternalReference((aas.Key(type_=aas.KeyTypes.GLOBAL_REFERENCE, value=iri),))

def property(idShort: str, value: Optional[object], valueType=aas.datatypes.String, semanticIRI: str = None) -> Optional[aas.Property]:
    """Eine AAS-Property erstellen, None zurückgeben wenn der Wert leer ist"""
    if value is None or str(value).strip() in (None, "", "-"):
        return None
    
    if valueType == aas.datatypes.Int:
        val = int(value)
    elif valueType == aas.datatypes.Float:
        val = float(value)
    elif valueType == aas.datatypes.Boolean:
        val = bool(value)
    elif valueType == aas.datatypes.Date:
        val = value
    elif valueType == aas.datatypes.AnyURI:
        val = str(value)
    else:
        val = str(value)

    prop = aas.Property(id_short=cleanStr(idShort), value_type=valueType, value=val)
    if semanticIRI:
        prop.semantic_id = semanticId(semanticIRI)
    return prop

def mlProperty(idShort: str, value: Optional[str], semanticIRI: str = None) -> Optional[aas.MultiLanguageProperty]:
    """Eine mehrsprachige Property (MultiLanguageProperty) erstellen"""
    if not value or str(value).strip() in (None, "", "-"):
        return None
    
    mlp = aas.MultiLanguageProperty(
        id_short=cleanStr(idShort), 
        value=aas.MultiLanguageTextType({"de": str(value)})
        )
    if semanticIRI:
        mlp.semantic_id = semanticId(semanticIRI)
    return mlp

def smc(idShort: str, semanticIRI: str = None) -> aas.SubmodelElementCollection:
    """Eine leere SubmodelElementCollection erstellen"""
    col = aas.SubmodelElementCollection(id_short=cleanStr(idShort))
    if semanticIRI:
        col.semantic_id = semanticId(semanticIRI)
    return col

def cleanStr(text: str) -> str:
    """Einen String für die Verwendung als AAS idShort bereinigen.
    AAS idShort darf nur Buchstaben, Ziffern und Unterstriche enthalten und muss mit einem Buchstaben beginnen"""
    cleaned = re.sub(r'[^a-zA-Z0-9_]', '_', str(text))
    if cleaned and cleaned[0].isdigit():
        cleaned = "ID_" + cleaned
    return cleaned or "Unbekannt"

def addToCollection(col, elements):
    """Alle nicht-None Elemente zu einer Collection hinzufügen"""
    for elem in elements:
        if elem is not None:
            col.add(elem)

def addToSubmodel(sm: aas.Submodel, elements):
    """Alle nicht-None Elemente direkt zu einem Submodell hinzufügen"""
    for elem in elements:
        if elem is not None:
            sm.submodel_element.add(elem)


class AasExporter:
    """Ein Pea-Objekt in eine IDTA-konforme AAS konvertieren und sie als AASX exportieren"""
    def __init__(self, pea: Pea):
        self.pea = pea
        self.store = aas.DictObjectStore()
        self.baseIRI = f"urn:pea:{cleanStr(pea.name).lower()}"  # 

    def export(self, filepath: str | Path) -> None:
        """Die AAS erzeugen und sie als AASX-Datei speichern"""
        filepath = Path(filepath)

        ### Submodelle erzeugen
        Nameplate = self.submodelNameplate()
        TechnicalData = self.submodelTechnicalData()
        ProcessEquipmentAssembly = self.submodelPea()
        TerminalPlan = self.submodelTerminalPlan()

        ### AAS erzeugen
        shell = aas.AssetAdministrationShell(
            id_=f"{self.baseIRI}:aas",
            asset_information=aas.AssetInformation(
                global_asset_id=f"{self.baseIRI}:asset",
                asset_kind=aas.AssetKind.INSTANCE
            ),
            submodel={
                aas.ModelReference.from_referable(Nameplate),
                aas.ModelReference.from_referable(TechnicalData),
                aas.ModelReference.from_referable(ProcessEquipmentAssembly),
                aas.ModelReference.from_referable(TerminalPlan),
            }
        )

        ### Alle Objekte im Store ablegen
        for obj in [shell, Nameplate, TechnicalData, ProcessEquipmentAssembly, TerminalPlan]:
            self.store.add(obj)

        ### Als AASX exportieren
        object_ids = {shell.id, Nameplate.id, TechnicalData.id, ProcessEquipmentAssembly.id, TerminalPlan.id}
        file_store = aasx.DictSupplementaryFileContainer()
        with aasx.AASXWriter(str(filepath)) as writer:
            writer.write_aas_objects(
                part_name=f"/aasx/{cleanStr(self.pea.name)}.json",
                object_ids=object_ids,
                object_store=self.store,
                file_store=file_store
            )

    # ──────────────────────────────────────────────────────────────────────────
    # Submodell 1: Digital Nameplate — IDTA 02006-3-0-1
    # idShort: Nameplate
    # semanticId: https://admin-shell.io/idta/nameplate/3/0/Nameplate
    #
    # Pflichtfelder:
    #   URIOfTheProduct                     AnyURI
    #   ManufacturerName                    MLP
    #   ManufacturerProductDesignation      MLP
    #   AddressInformation                  SMC
    #   OrderCodeOfManufacturer             String
    # ──────────────────────────────────────────────────────────────────────────
    def submodelNameplate(self) -> aas.Submodel:
        """Typenschild der PEA nach IDTA 02006-3-0-1  Digital Nameplate"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:nameplate")
        sm.id_short = "Nameplate"
        sm.semantic_id = semanticId("https://admin-shell.io/idta/nameplate/3/0/Nameplate")

        addToSubmodel(sm, [
            property("URIOfTheProduct", f"{self.baseIRI}:asset", valueType=aas.datatypes.AnyURI, semanticIRI="0112/2///61987#ABN590#002"),
            mlProperty("ManufacturerName", "RWTH Aachen University - IAT", "0112/2///61987#ABA565#009"),
            mlProperty("ManufacturerProductDesignation", self.pea.name, "0112/2///61987#ABA567#009"),
            property("OrderCodeOfManufacturer", self.pea.name, semanticIRI="0112/2///61987#ABA950#008"),
            property("HardwareVersion", "1.0", semanticIRI="0112/2///61987#ABA926#008"),
            property("SoftwareVersion", self.pea.ns or "1.0", semanticIRI="0112/2///61987#ABA601#008"),
        ])

        addrInfo = smc("AddressInformation", "https://admin-shell.io/zvei/nameplate/1/0/ContactInformations/AddressInformation")
        addToCollection(addrInfo.value, [
            mlProperty("Street", "Turmstraße 46", "0173-1#02-AAO128#002"),
            mlProperty("Zipcode", "52064", "0173-1#02-AAO129#002"),
            mlProperty("CityTown", "Aachen", "0173-1#02-AAO132#002"),
            mlProperty("NationalCode","DE", "0173-1#02-AAO134#002"),
        ])
        sm.submodel_element.add(addrInfo)
        return sm

    # ──────────────────────────────────────────────────────────────────────────
    # Submodell 2: Technical Data — IDTA 02003-1-2
    # idShort: TechnicalData
    # semanticId: https://admin-shell.io/ZVEI/TechnicalData/Submodel/1/2
    #
    # Struktur:
    #   GeneralInformation      (Pflicht, SMC)
    #   TechnicalProperties     (Pflicht, SMC)
    #   FurtherInformation      (Optional,  SMC)
    # ──────────────────────────────────────────────────────────────────────────
    def submodelTechnicalData(self) -> aas.Submodel:
        """Technische Daten aller Komponenten der PEA nach IDTA 02003-1-2"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:technicaldata")
        sm.id_short = "TechnicalData"
        sm.semantic_id = semanticId("https://admin-shell.io/ZVEI/TechnicalData/Submodel/1/2")

        ### GeneralInformation
        generalInfo = smc("GeneralInformation", "https://admin-shell.io/ZVEI/TechnicalData/GeneralInformation/1/1")
        addToCollection(generalInfo.value, [
            property("ManufacturerName", "RWTH Aachen University - IAT", semanticIRI="0173-1#02-AAO677#002"),
            mlProperty("ManufacturerProductDesignation", self.pea.name, "0173-1#02-AAW338#001"),
            property("ManufacturerArticleNumber", self.pea.name, semanticIRI="0173-1#02-AAO676#003"),
            property("ManufacturerOrderCode", self.pea.name, semanticIRI="0173-1#02-AAO227#002"),
        ])
        sm.submodel_element.add(generalInfo)

        ### TechnicalProperties - Eine MainSection pro Komponententyp
        technicalProps = smc("TechnicalProperties", "https://admin-shell.io/ZVEI/TechnicalData/TechnicalProperties/1/1")

        typen = {}
        for k in self.pea.comps:
            typen.setdefault(k.typ.value, []).append(k)
 
        for i, (typName, comps) in enumerate(sorted(typen.items())):
            mainSection = smc(f"MainSection{i+1:02d}", "https://admin-shell.io/ZVEI/TechnicalData/MainSection/1/1")
            mainSection.display_name = aas.MultiLanguageNameType({"de": typName})
            for k in comps:
                mainSection.value.add(self.componentToCollection(k))
            technicalProps.value.add(mainSection)
        sm.submodel_element.add(technicalProps)

        ### FurtherInformation (Optional)
        furtherInfo = smc("FurtherInformation", "https://admin-shell.io/ZVEI/TechnicalData/FurtherInformation/1/1")
        addToCollection(furtherInfo.value, [
            mlProperty("TextStatement01", f"As-Built-Dokumentation der PEA {self.pea.name}", "https://admin-shell.io/ZVEI/TechnicalData/TextStatement/1/1"),
            property("ValidDate", date.today().isoformat(), semanticIRI="https://admin-shell.io/ZVEI/TechnicalData/ValidDate/1/1"),
        ])
        sm.submodel_element.add(furtherInfo)

        return sm

    def componentToCollection(self, k: Komponente) -> aas.SubmodelElementCollection:
        """Eine Komponente in eine SubmodelElementCollection umwandeln"""
        col = smc(k.tag)

        addToCollection(col.value, [
            property("TAG", k.tag),
            property("Typ", k.typ.value),
            property("Hersteller", k.hersteller, semanticIRI="0173-1#02-AAO677#002"),
            property("Artikelnummer", k.artikelNummer, semanticIRI="0173-1#02-AAO676#003"),
            property("Eingangsspannung", k.nennspannungEingang)
        ])
        
        ### Typspezifische Attribute
        if isinstance(k, Feldgeraet):
            addToCollection(col.value, [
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
            ])
        elif isinstance(k, Busklemme):
            addToCollection(col.value, [
                property("Modell",     k.modell),
                property("Steckplatz", k.steckplatz, aas.datatypes.Int),
                property("Kanaltyp",   k.kanalTyp.value if k.kanalTyp else None)
            ])
            if k.kanaele:
                col.value.add(self.channelsToCollection(k.kanaele))
        elif isinstance(k, Buskoppler):
            addToCollection(col.value, [
                property("Modell",             k.modell),
                property("Ausgangsspannung",    k.nennspannungAusgang),
                property("Einschaltstrom",     k.einschaltstrom),
                property("Ueberlaststrom",     k.ueberlaststrom),
            ])
        elif isinstance(k, Hauptschalter):
            addToCollection(col.value, [
                property("Modell",     k.modell),
                property("Polzahl",    k.polzahl, aas.datatypes.Int),
                property("Schutzart",  k.schutzart),
            ])
        elif isinstance(k, Schutzschalter):
            addToCollection(col.value, [
                property("Modell",         k.modell),
                property("Schaltertyp",    k.schalterTyp),
                property("Polzahl",        k.polzahl, aas.datatypes.Int),
            ])
        elif isinstance(k, Netzteil):
            addToCollection(col.value, [property("Ausgangsspannung", k.nennspannungAusgang)])
        elif isinstance(k, Sicherung):
            addToCollection(col.value, [
                property("Relais", k.relais),
                property("Ziel",   k.ziel),
            ])
        elif isinstance(k, Relais):
            addToCollection(col.value, [
                property("Funktion",   k.funktion),
                property("Sicherung",  k.sicherung),
                property("Ziel",       k.ziel),
            ])
        elif isinstance(k, Klemme):
            addToCollection(col.value, [
                property("Eingang",            k.eingang),
                property("Ausgang",            k.ausgang),
                property("LeiterfarbeEingang", k.leiterfarbeEingang),
                property("LeiterfarbeAusgang", k.leiterfarbeAusgang),
            ])

        return col

    def channelsToCollection(self, kanaele: list[Kanal]) -> aas.SubmodelElementCollection:
        """Eine Liste von Kanälen in eine verschachtelte Collection umwandeln"""
        channelsCol = smc("Kanaele")
        for i, kanal in enumerate(kanaele):
            label = cleanStr(kanal.bezeichnung) if kanal.bezeichnung else f"Kanal_{i+1}"
            channelCol = smc(label)
            addToCollection(channelCol.value, [
                property("Bezeichnung",    kanal.bezeichnung),
                property("Ziel",           kanal.ziel),
                property("Protokoll",      kanal.protokoll),
                property("Leiterfarbe",    kanal.leiterfarbe),
                property("Signal",         kanal.signal),
                property("Klemme",         kanal.klemme),
                property("Funktion",       kanal.funktion)
            ])
            channelsCol.value.add(channelCol)
        return channelsCol

    # ──────────────────────────────────────────────────────────────────────────
    # Submodell 3: ProcessEquipmentAssembly — IDTA 02001-1-0
    # idShort:    ProcessEquipmentAssembly
    # semanticId: https://admin-shell.io/vdi/2658/1/0/PEASubmodel
    #
    # Struktur:
    #   DisplayName     (optional, MLP)
    #   Description     (optional, MLP)
    #   SourceList      (optional, SMC)
    #     |__ OpcUaServer01 (SMC)
    #           |-- DiscoveryUrl01
    #           |__ ApplicationUri01
    #   Services            (PEA-spezifische Erweiterung)
    #   SensorenAktuatoren  (PEA-spezifische Erweiterung)
    # ──────────────────────────────────────────────────────────────────────────
    def submodelPea(self) -> aas.Submodel:
        """PEA-Instanzdaten nach IDTA 002001-1-0 ProcessEquipmentAssembly"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:pea")
        sm.id_short = "ProcessEquipmentAssembly"
        sm.semantic_id = semanticId("https://admin-shell.io/vdi/2658/1/0/PEASubmodel")

        addToSubmodel(sm, [
            mlProperty("DisplayName", self.pea.name, "https://admin-shell.io/vdi/2658/1/0/peaSubmodel/DisplayName"),
            mlProperty("Description", f"Process Equipment Assembly {self.pea.name}", "https://admin-shell.io/vdi/2658/1/0/PEASubmodel/Description")
        ])

        ### SourceList -> OpcUaServer -> DiscoveryUrl + ApplicationUri
        if self.pea.url or self.pea.ns:
            sourceList = smc("SourceList", "https://admin-shell.io/vdi/2658/1/0/MTPSUCLib/CommunicationSet/SourceList")
            opcuaServer = smc("OpcUaServer01", "https://admin-shell.io/vdi/2658/1/0/MTPCommunicationSUCLib/ServerAssembly/OPCUAServer")
            addToCollection(opcuaServer.value, [
                property("DiscoveryUrl01", self.pea.url, semanticIRI="https://admin-shell.io/idta/opcua-serverdatasheet/1/0/discovery-url"),
                property("ApplicationUri01", self.pea.ns, semanticIRI="https://admin-shell.io/idta/opcua-serverdatasheet/1/0/application-uri"),
            ])
            sourceList.value.add(opcuaServer)
            sm.submodel_element.add(sourceList)

        ### Services (PEA-spezifische Erweiterung)
        if self.pea.servs:
            servicesCol = smc("Services")
            for serv in self.pea.servs:
                servicesCol.value.add(self.serviceToCollection(serv))
            sm.submodel_element.add(servicesCol)

        # Sensoren und Aktuatoren (PEA-spezifische Erweiterung)
        if self.pea.sensacts:
            sensactsCol = smc("SensorenAktuatoren")
            for inst in self.pea.sensacts:
                sensactsCol.value.add(self.instanceToCollection(inst))
            sm.submodel_element.add(sensactsCol)

        return sm

    def serviceToCollection(self, serv: Service) -> aas.SubmodelElementCollection:
        """Einen Service in eine Collection umwandeln"""
        col = smc(serv.name)
        addToCollection(col.value, [
            property("Name",   serv.name),
            property("ID",     serv.id),
            property("RefID",  serv.refid)
        ])

        if serv.procs:
            procs_col = smc("Prozeduren")
            for proc in serv.procs:
                procs_col.value.add(self.procedureToCollection(proc))
            col.value.add(procs_col)

        return col

    def procedureToCollection(self, proc: Procedure) -> aas.SubmodelElementCollection:
        """Eine Prozedur in eine Collection umwandeln"""
        col = smc(proc.name)
        addToCollection(col.value, [
            property("Name",           proc.name),
            property("ID",             proc.id),
            property("SelfCompleting", proc.compl)
        ])

        if proc.params:
            paramsCol = smc("Parameter")
            for param in proc.params:
                paramsCol.value.add(self.instanceToCollection(param))
            col.value.add(paramsCol)

        return col

    def instanceToCollection(self, inst: Instance) -> aas.SubmodelElementCollection:
        """Eine MTP-Instanz in eine Collection umwandeln"""
        col = smc(inst.name)
        addToCollection(col.value, [
            property("Name",       inst.name),
            property("ID",         inst.id),
            property("RefID",      inst.refid),
            property("Einheit",    inst.unit),
            property("Min",        inst.min),
            property("Max",        inst.max),
            property("Default",    inst.default)
        ])
        return col

    # ──────────────────────────────────────────────────────────────────────────
    # Submodell 4: Klemmenplan (PEA-spezifisch)
    # ──────────────────────────────────────────────────────────────────────────
    def submodelTerminalPlan(self) -> aas.Submodel:
        """Klemmen und Busklemmen mit vollständiger Verdrahtung (PEA-spezifisch)"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:terminalplan")
        sm.id_short = "TerminalPlan"

        klemmen = self.pea.getComponentsByType(KomponentenTyp.KLEMME)
        for k in klemmen:
            sm.submodel_element.add(self.componentToCollection(k))

        busklemmen = self.pea.getComponentsByType(KomponentenTyp.BUSKLEMME)
        if busklemmen:
            busCol = smc("Busklemmen")
            for bk in busklemmen:
                busCol.value.add(self.componentToCollection(bk))
            sm.submodel_element.add(busCol)

        return sm