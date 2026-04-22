"""
aas_exporter.py
===============
Konvertiert ein Pea-Objekt in eine standardkonforme Verwaltungsschale (AAS)
und exportiert sie als AASX-Paketdatei.

Die AAS wird in vier Submodelle aufgeteilt:

    1. Nameplate                    Digitales Typenschild nach IDTA 02006-3-0-1
    2. TechnicalData                Technische Daten nach IDTA 02003-1-2
    3. ModuleTypePackage            MTP-Datei-Referenz nach IDTA 02001-1-0 Abschnitt 2
    4. ProcessEquipmentAssembly     PEA-Instanzdaten nach IDTA 02001-1-0 Abschnitt 3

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

def prop(idShort: str, value: Optional[object], valueType=aas.datatypes.String, semanticIRI: str = None) -> Optional[aas.Property]:
    """Eine AAS-Property erstellen, None zurückgeben wenn der Wert leer ist"""
    if value is None or str(value).strip() in ("None", "", "-"):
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

    result = aas.Property(id_short=cleanStr(idShort), value_type=valueType, value=val)
    if semanticIRI:
        result.semantic_id = semanticId(semanticIRI)
    return result

def mlp(idShort: str, value: Optional[str], semanticIRI: str = None) -> Optional[aas.MultiLanguageProperty]:
    """Eine mehrsprachige Property (MultiLanguageProperty) erstellen"""
    if value is None or str(value).strip() in ("None", "", "-"):
        return None
    
    result = aas.MultiLanguageProperty(
        id_short=cleanStr(idShort), 
        value=aas.MultiLanguageTextType({"en": str(value)})
        )
    if semanticIRI:
        result.semantic_id = semanticId(semanticIRI)
    return result

def smc(idShort: str, semanticIRI: str = None) -> aas.SubmodelElementCollection:
    """Eine leere SubmodelElementCollection erstellen"""
    col = aas.SubmodelElementCollection(id_short=cleanStr(idShort))
    if semanticIRI:
        col.semantic_id = semanticId(semanticIRI)
    return col

def cleanStr(text: str) -> str:
    """Einen String für AAS idShort bereinigen (Start mit Buchstabe, nur Alphanumerisch"""
    if not text:
        return "Unknown"

    ### Alle ungültige Zeichen durch Unterstriche ersetzen
    cleaned = re.sub(r'[^a-zA-Z0-9_]', '_', str(text))
    ### Sicherstellen, dass es mit einem Buchstaben beginnt
    if not cleaned[0].isalpha():
        cleaned = "ID_" + cleaned
    return cleaned

def addToCollection(col, elements):
    """Alle nicht-None Elemente zu einer Collection hinzufügen"""
    for elem in elements:
        if elem is not None:
            col.add(elem)

def addToSubmodel(sm: aas.Submodel, elements):
    """Alle nicht-None Elemente direkt zu einem Submodel hinzufügen"""
    for elem in elements:
        if elem is not None:
            sm.submodel_element.add(elem)


class AasExporter:
    """Ein Pea-Objekt in eine IDTA-konforme AAS konvertieren und sie als AASX exportieren"""
    def __init__(self, pea: Pea):
        self.pea = pea
        self.store = aas.DictIdentifiableStore()
        self.baseIRI = f"urn:pea:{cleanStr(pea.name).lower()}"
    
    ### Hilfsfunktionen
    def export(self, filepath: str | Path, mtp_path: Path = None, dexpi: "Dexpi" = None, dexpi_xml_path: "Path | None" = None) -> None:
        """Die AAS erzeugen und sie als AASX-Datei speichern"""
        filepath = Path(filepath)
        self.pending_mtp = None
        self.pending_dexpi_files = []   # Reset vor jedem Export

        ### Submodelle erzeugen
        TechnicalData = self.submodelTechnicalData()
        ModuleTypePackage = self.submodelModuleTypePackage(mtp_path)
        ProcessEquipmentAssembly = self.submodelProcessEquipmentAssembly()
        DEXPI = self.submodelDexpi(dexpi, dexpi_xml_path) if dexpi is not None else None

        ### AAS erzeugen
        submodel_refs = {
            aas.ModelReference.from_referable(ModuleTypePackage),
            aas.ModelReference.from_referable(ProcessEquipmentAssembly),
            aas.ModelReference.from_referable(TechnicalData),
        }
        if DEXPI is not None:
            submodel_refs.add(aas.ModelReference.from_referable(DEXPI))

        shell = aas.AssetAdministrationShell(
            id_=f"{self.baseIRI}:Aas",
            asset_information=aas.AssetInformation(
                global_asset_id=f"{self.baseIRI}:Asset",
                asset_kind=aas.AssetKind.INSTANCE
            ),
            submodel=submodel_refs
        )

        ### Alle Objekte im Store ablegen
        core_objects = [shell, ModuleTypePackage, ProcessEquipmentAssembly, TechnicalData]
        if DEXPI is not None:
            core_objects.append(DEXPI)
        for obj in core_objects:
            self.store.add(obj)

        ### Als AASX exportieren
        object_ids = {shell.id, ModuleTypePackage.id, ProcessEquipmentAssembly.id, TechnicalData.id}
        if DEXPI is not None:
            object_ids.add(DEXPI.id)
        file_store = aasx.DictSupplementaryFileContainer()

        if self.pending_mtp:
            src_path, internal_path = self.pending_mtp
            with open(src_path, "rb") as f:
                file_store.add_file(internal_path, f, "application/mtp")

        for src_path, internal_path in self.pending_dexpi_files:
            with open(src_path, "rb") as f:
                file_store.add_file(internal_path, f, "application/xml")
                
        with aasx.AASXWriter(str(filepath)) as writer:
            writer.write_aas_objects(
                part_name=f"/aasx/{cleanStr(self.pea.name)}.json",
                object_ids=object_ids,
                object_store=self.store,
                file_store=file_store
            )
    
    def componentToCollection(self, k: Component) -> aas.SubmodelElementCollection:
        """Eine Komponente in eine SubmodelElementCollection umwandeln"""
        col = smc(k.tag, semanticIRI=f"{self.baseIRI}:Component:{cleanStr(k.tag)}")

        addToCollection(col.value, [
            prop("TAG", k.tag),
            prop("ComponentType", k.compType.value if k.compType else None),
            prop("Manufacturer", k.manufacturer, semanticIRI="0173-1#02-AAO677#002"),
            prop("ArticleNumber", k.articleNumber, semanticIRI="0173-1#02-AAO676#003"),
            prop("InputVoltage", k.inputVoltage)
        ])
        
        ### Typspezifische Attribute
        if isinstance(k, FieldDevice):
            addToCollection(col.value, [
                prop("Function", k.function),
                prop("DeviceType", k.deviceType),
                prop("Model", k.model),
                prop("SignalType", k.signalType),
                prop("MeasurementRange", k.measRange),
                prop("ProcessPressure", k.procPressure),
                prop("ProcessConnection", k.procConnection),
                prop("CurrentConsumption", k.currentConsumption),
                prop("Power", k.power),
                prop("MicroFuse", k.microFuse),
                prop("Fuse", k.fuse),
                prop("Relay", k.relay),
            ])
        elif isinstance(k, BusTerminal):
            addToCollection(col.value, [
                prop("Model", k.model),
                prop("Slot", k.slot, aas.datatypes.Int),
                prop("ChannelType", k.channelType.value if k.channelType else None)
            ])
            if k.channels:
                col.value.add(self.channelsToCollection(k.channels))
        elif isinstance(k, BusCoupler):
            addToCollection(col.value, [
                prop("Model", k.model),
                prop("OutputVoltage", k.outputVoltage),
                prop("InrushCurrent", k.inrushCurrent),
                prop("OverloadCurrent", k.overloadCurrent),
            ])
        elif isinstance(k, MainSwitch):
            addToCollection(col.value, [
                prop("Model", k.model),
                prop("PoleNumber", k.poleNumber, aas.datatypes.Int),
                prop("IpRating", k.ipRating),
            ])
        elif isinstance(k, CircuitBreaker):
            addToCollection(col.value, [
                prop("Model", k.model),
                prop("DeviceType", k.deviceType),
                prop("PoleNumber", k.poleNumber, aas.datatypes.Int),
            ])
        elif isinstance(k, PowerSupply):
            addToCollection(col.value, [prop("OutputVoltage", k.outputVoltage)])
        elif isinstance(k, Fuse):
            addToCollection(col.value, [
                prop("Relay", k.relay),
                prop("Target", k.target),
            ])
        elif isinstance(k, Relay):
            addToCollection(col.value, [
                prop("Function", k.function),
                prop("Fuse", k.fuse),
                prop("Target", k.target),
            ])
        elif isinstance(k, Terminal):
            addToCollection(col.value, [
                prop("Group", k.group),
                prop("Input", k.compIn),
                prop("Output", k.compOut),
                prop("WireColorInput", k.wireColorIn),
                prop("WireColorOutput", k.wireColorOut),
            ])

        return col

    def channelsToCollection(self, channels: list[Channel]) -> aas.SubmodelElementCollection:
        """Eine Liste von Kanälen in eine verschachtelte Collection umwandeln"""
        channelsCol = smc("Channels")
        for i, channel in enumerate(channels):
            label = cleanStr(channel.name) if channel.name else f"channel_{i+1}"
            channelCol = smc(label, semanticIRI=f"{self.baseIRI}:Channel:{label}")
            addToCollection(channelCol.value, [
                prop("Name", channel.name),
                prop("Target", channel.target),
                prop("Protocol", channel.protocol),
                prop("WireColor", channel.wireColor),
                prop("Signal", channel.signal),
                prop("Terminal", channel.terminal),
                prop("Function", channel.function)
            ])
            channelsCol.value.add(channelCol)
        return channelsCol
    
    def serviceToCollection(self, serv: Service) -> aas.SubmodelElementCollection:
        """Einen Service in eine Collection umwandeln"""
        col = smc(serv.name, semanticIRI=f"{self.baseIRI}:Service:{cleanStr(serv.name)}")
        addToCollection(col.value, [
            prop("Name",   serv.name),
            prop("ID",     serv.id),
            prop("RefID",  serv.refid)
        ])

        if serv.procs:
            procs_col = smc("Procedures")
            for proc in serv.procs:
                procs_col.value.add(self.procedureToCollection(proc))
            col.value.add(procs_col)

        return col

    def procedureToCollection(self, proc: Procedure) -> aas.SubmodelElementCollection:
        """Eine Prozedur in eine Collection umwandeln"""
        col = smc(proc.name, semanticIRI=f"{self.baseIRI}:Procedure:{cleanStr(proc.name)}")
        addToCollection(col.value, [
            prop("Name", proc.name),
            prop("ID", proc.id),
            prop("SelfCompleting", proc.compl)
        ])

        if proc.params:
            paramsCol = smc("Parameter")
            for param in proc.params:
                paramsCol.value.add(self.instanceToCollection(param))
            col.value.add(paramsCol)

        return col

    def instanceToCollection(self, inst: Instance) -> aas.SubmodelElementCollection:
        """Eine MTP-Instanz in eine Collection umwandeln"""
        col = smc(inst.name, semanticIRI=f"{self.baseIRI}:Instance:{cleanStr(inst.name)}")
        addToCollection(col.value, [
            prop("Name", inst.name),
            prop("ID", inst.id),
            prop("RefID", inst.refid),
            prop("Unit", inst.unit),
            prop("Min", inst.min),
            prop("Max", inst.max),
            prop("Default", inst.default)
        ])
        return col
     
    def buildTagToSectionMap(self) -> dict:
        """Ein Mapping zwischen bereinigten Tag-Namen und den idShort-Werten der entsprechenden MainSection-Elemente erstellen.
        Das resultierende Mapping wird verwendet, um innerhalb von MtpFieldDeviceLinks den korrekten Pfad zu einem Feldgerät zu erzeugen."""
        types = {}
        for comp in self.pea.comps:
            types.setdefault(comp.compType.value if comp.compType else "Unknown", []).append(comp)
        tagToSection = {}
        for typeName, comps in sorted(types.items()):
            sectionName = f"MainSection_{cleanStr(typeName)}"
            for comp in comps:
                tagToSection[cleanStr(comp.tag).lower().replace("_", "")] = sectionName
        return tagToSection
 

    # ──────────────────────────────────────────────────────────────────────────
    # Submodel 1: Module Type Package - IDTA 02001-1-0
    # idShort:    ModuleTypePackage
    # semanticId: https://admin-shell.io/vdi/2658/1/0/MTPSubmodel
    #
    # Dieses Submodel repraesentiert den MTP-Typ und bettet die .mtp-Datei ein.
    # Pfichtfeld:
    #   MTPFile                                 File (card. 1)
    # Optionales Feld:
    #   MTPReferences                           SMC (card. 0..*)       
    # ──────────────────────────────────────────────────────────────────────────
    def submodelModuleTypePackage(self, mtp_path: Path = None) -> aas.Submodel:
        """MTP-Typ-Submodell nach IDTA 02001-1-0 Abschnitt 2"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:Mtp")
        sm.id_short = "ModuleTypePackage"
        sm.semantic_id = semanticId("https://admin-shell.io/vdi/2658/1/0/MTPSubmodel")

        if mtp_path is not None and Path(mtp_path).exists():
            internal_path = f"/aasx/mtp/{Path(mtp_path).name}"
            self.pending_mtp = (Path(mtp_path), internal_path)
                
            mtpFile = aas.File(
                id_short="MTPFile",
                content_type="application/mtp",
                value=internal_path,
                semantic_id=semanticId("https://admin-shell.io/vdi/2658/1/0/MTPSUCLib/ModuleTypePackage")
            )
            sm.submodel_element.add(mtpFile)

        if self.pea.sensacts and self.pea.comps:
            tagToSection = self.buildTagToSectionMap()
            fieldDeviceTags = {cleanStr(comp.tag).lower().replace("_", ""): cleanStr(comp.tag) for comp in self.pea.comps if isinstance(comp, FieldDevice)}

            ### MTPReferences - MtpFieldDeviceLinks
            mtpReferences = smc("MtpFieldDeviceLinks", "https://admin-shell.io/vdi/2658/1/0/MTPReferences")

            for inst in self.pea.sensacts:
                instIdShort = cleanStr(inst.name)
                instKey = instIdShort.lower().replace("_", "")
                tagIdShort = fieldDeviceTags.get(instKey)
                sectionName = tagToSection.get(instKey)

                if tagIdShort is None or sectionName is None:
                    continue

                first = aas.ModelReference(
                    key=(
                        aas.Key(type_=aas.KeyTypes.SUBMODEL, value=f"{self.baseIRI}:Pea"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value="SensorsActuators"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value=instIdShort),
                    ),
                    type_=aas.SubmodelElementCollection
                )

                second = aas.ModelReference(
                    key=(
                        aas.Key(type_=aas.KeyTypes.SUBMODEL, value=f"{self.baseIRI}:TechnicalData"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value="TechnicalProperties"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value=sectionName),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value=tagIdShort),
                    ),
                    type_=aas.SubmodelElementCollection
                )

                ### RelationshipElement
                relationship = aas.RelationshipElement(
                    id_short=f"Link_{instIdShort}",
                    first=first,
                    second=second,
                    semantic_id=semanticId("https://admin-shell.io/vdi/2658/1/0/MTPReference")
                )
                mtpReferences.value.add(relationship)

            if mtpReferences.value:
                sm.submodel_element.add(mtpReferences)

        return sm


    # ──────────────────────────────────────────────────────────────────────────
    # Submodel 2: Process Equipment Assembly - IDTA 02001-1-0
    # idShort:    ProcessEquipmentAssembly
    # semanticId: https://admin-shell.io/vdi/2658/1/0/PEASubmodel
    #
    # Struktur:
    #   DisplayName                             MLP (Optional)
    #   Description                             MLP (Optional)
    #   SourceList                              SMC (Optional)
    #       OpcUaServer01                       SMC
    #           DiscoveryUrl01                  Property (card. 1)
    #           ApplicationUri01                Property (Optional)
    #   Services                                (PEA-spezifische Erweiterung)
    #   SensorsActuators                        (PEA-spezifische Erweiterung)
    # ──────────────────────────────────────────────────────────────────────────
    def submodelProcessEquipmentAssembly(self) -> aas.Submodel:
        """PEA-Instanzdaten nach IDTA 002001-1-0 ProcessEquipmentAssembly"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:Pea")
        sm.id_short = "ProcessEquipmentAssembly"
        sm.semantic_id = semanticId("https://admin-shell.io/vdi/2658/1/0/PEASubmodel")

        addToSubmodel(sm, [
            mlp("DisplayName", self.pea.name, "https://admin-shell.io/vdi/2658/1/0/peaSubmodel/DisplayName"),
            mlp("Description", f"Process Equipment Assembly {self.pea.name}", "https://admin-shell.io/vdi/2658/1/0/PEASubmodel/Description")
        ])

        ### SourceList -> OpcUaServer -> DiscoveryUrl + ApplicationUri
        if self.pea.url or self.pea.ns:
            sourceList = smc("SourceList", "https://admin-shell.io/vdi/2658/1/0/MTPSUCLib/CommunicationSet/SourceList")
            opcuaServer = smc("OpcUaServer01", "https://admin-shell.io/vdi/2658/1/0/MTPCommunicationSUCLib/ServerAssembly/OPCUAServer")
            addToCollection(opcuaServer.value, [
                prop("DiscoveryUrl01", self.pea.url, semanticIRI="https://admin-shell.io/idta/opcua-serverdatasheet/1/0/discovery-url"),
                prop("ApplicationUri01", self.pea.ns, semanticIRI="https://admin-shell.io/idta/opcua-serverdatasheet/1/0/application-uri"),
            ])
            sourceList.value.add(opcuaServer)
            sm.submodel_element.add(sourceList)

        ### Services (PEA-spezifische Erweiterung)
        if self.pea.servs:
            servicesCol = smc("Services")
            for serv in self.pea.servs:
                servicesCol.value.add(self.serviceToCollection(serv))
            sm.submodel_element.add(servicesCol)

        # Sensoren und Aktoren (PEA-spezifische Erweiterung)
        if self.pea.sensacts:
            sensactsCol = smc("SensorsActuators")
            for inst in self.pea.sensacts:
                sensactsCol.value.add(self.instanceToCollection(inst))
            sm.submodel_element.add(sensactsCol)

        return sm


    # ──────────────────────────────────────────────────────────────────────────
    # Submodel 3: Technical Data - IDTA 02003-1-2
    # idShort: TechnicalData
    # semanticId: https://admin-shell.io/ZVEI/TechnicalData/Submodel/1/2
    #
    # Plichtfelder: 
    #   GeneralInformation                      SMC (card. 1)
    #       ManufacturerName                    Property (card. 1)
    #       ManufacturerProductDesignation      MLP (card. 1)
    #       ManufacturerArticleNumber           Property (card. 1)
    #       ManufacturerOrderCode               Property (card. 1)
    #   TechnicalProperties                     SMC (card. 1)
    #       MainSection{00}                     SMC (Electrical, card. 0..*)
    # Optionales Feld:
    #   FurtherInformation                      SMC (card. 0..1)
    #       TextStatement01                     MLP (card. 0..*)
    #       ValidDate                           Property (card. 1)
    # ──────────────────────────────────────────────────────────────────────────
    def submodelTechnicalData(self) -> aas.Submodel:
        """Technische Daten aller Komponenten der PEA nach IDTA 02003-1-2"""
        sm = aas.Submodel(id_=f"{self.baseIRI}:TechnicalData")
        sm.id_short = "TechnicalData"
        sm.semantic_id = semanticId("https://admin-shell.io/ZVEI/TechnicalData/Submodel/1/2")

        ### GeneralInformation
        generalInfo = smc("GeneralInformation", "https://admin-shell.io/ZVEI/TechnicalData/GeneralInformation/1/1")
        addToCollection(generalInfo.value, [
            prop("ManufacturerName", "RWTH Aachen University - IAT", semanticIRI="0173-1#02-AAO677#002"),
            mlp("ManufacturerProductDesignation", self.pea.name, "0173-1#02-AAW338#001"),
            prop("ManufacturerArticleNumber", self.pea.name, semanticIRI="0173-1#02-AAO676#003"),
            prop("ManufacturerOrderCode", self.pea.name, semanticIRI="0173-1#02-AAO227#002"),
        ])
        sm.submodel_element.add(generalInfo)

        ### TechnicalProperties - Eine MainSection pro Komponententyp
        technicalProps = smc("TechnicalProperties", "https://admin-shell.io/ZVEI/TechnicalData/TechnicalProperties/1/1")

        types = {}
        for comp in self.pea.comps:
            types.setdefault(comp.compType.value if comp.compType else "Unknown", []).append(comp)
 
        for typeName, comps in sorted(types.items()):
            sectionIdShort = f"MainSection_{cleanStr(typeName)}"
            mainSection = smc(sectionIdShort, "https://admin-shell.io/ZVEI/TechnicalData/MainSection/1/1")
            mainSection.display_name = aas.MultiLanguageNameType({"en": typeName})
            for comp in comps:
                mainSection.value.add(self.componentToCollection(comp))
            technicalProps.value.add(mainSection)
        sm.submodel_element.add(technicalProps)

        ### FurtherInformation (Optional)
        furtherInfo = smc("FurtherInformation", "https://admin-shell.io/ZVEI/TechnicalData/FurtherInformation/1/1")
        addToCollection(furtherInfo.value, [
            mlp("TextStatement01", f"As-Built-Documentation of the PEA {self.pea.name}", "https://admin-shell.io/ZVEI/TechnicalData/TextStatement/1/1"),
            prop("ValidDate", date.today().isoformat(), semanticIRI="https://admin-shell.io/ZVEI/TechnicalData/ValidDate/1/1"),
        ])
        sm.submodel_element.add(furtherInfo)

        return sm
   

    # ──────────────────────────────────────────────────────────────────────────
    # Submodel 4: DEXPI - IDTA 02012-1-0
    # idShort:    DEXPI
    # semanticId: https://admin-shell.io/idta/DEXPI/1/0/Submodel
    #
    # Struktur:
    #   PlantMetadata                           SMC (card. 1)
    #      Optional properties - semanticIds aus http://sandbox.dexpi.org/rdl/
    #   Model01                                 SMC (card. 1..*)
    #       ModelMetadata                       SMC (card. 0..1)
    #       ModelFile                           File (card. 1)    mimeType=application/xml
    #       MappingDirectory                    SMC (card. 0..1)
    #           {LocalId}                       SMC (card. 0..*)
    #               TagMapping oder SubTagMapping
    # ──────────────────────────────────────────────────────────────────────────
    def submodelDexpi(self, dexpi: "Dexpi", dexpi_xml_path: "Path | None" = None) -> aas.Submodel:
        """
        DEXPI-Submodell nach IDTA 02012-1-0
 
        Args:
            dexpi:              Gefülltes Dexpi-Objekt aus dexpiparser.parseDexpi()
            dexpi_xml_path:     Optionaler Pfad zur ProteusXML-Datei (wird als ModelFile ins AASX eingebettet)
        Returns:
            aas.Submodel mit idShort="DEXPI"
        """
        sm = aas.Submodel(id_=f"{self.baseIRI}:Dexpi")
        sm.id_short = "DEXPI"
        sm.semantic_id = semanticId("https://admin-shell.io/idta/DEXPI/1/0/Submodel")
 
        plantMeta = smc("PlantMetadata", "https://admin-shell.io/idta/DEXPI/1/0/PlantMetadata")
        addToCollection(plantMeta.value, [
            prop("EnterpriseName",
                 dexpi.plantInfo.attributes.get("EnterpriseName") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/EnterpriseNameAssignmentClass"),
            prop("EnterpriseIdentificationCode",
                 dexpi.plantInfo.attributes.get("EnterpriseIdentificationCode") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/EnterpriseIdentificationCodeAssignmentClass"),
            prop("SiteName",
                 dexpi.plantInfo.attributes.get("SiteName") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/SiteNameAssignmentClass"),
            prop("SiteIdentificationCode",
                 dexpi.plantInfo.attributes.get("SiteIdentificationCode") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/SiteIdentificationCodeAssignmentClass"),
            prop("ProcessPlantName",
                 dexpi.plantInfo.attributes.get("ProcessPlantName") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/ProcessPlantNameAssignmentClass"),
            prop("ProcessPlantIdentificationCode",
                 dexpi.plantInfo.attributes.get("ProcessPlantIdentificationCode") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/ProcessPlantIdentificationCodeAssignmentClass"),
            prop("PlantSectionName",
                 dexpi.plantInfo.attributes.get("PlantSectionName") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/PlantSectionNameAssignmentClass"),
            prop("PlantSectionIdentificationCode",
                 dexpi.plantInfo.attributes.get("PlantSectionIdentificationCode") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/PlantSectionIdentificationCodeAssignmentClass"),
            prop("ProjectName",
                 dexpi.plantInfo.attributes.get("ProjectName") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/ProjectNameAssignmentClass"),
            prop("ProjectNumber",
                 dexpi.plantInfo.attributes.get("ProjectNumber") if hasattr(dexpi.plantInfo, "attributes") else None,
                 semanticIRI="http://sandbox.dexpi.org/rdl/ProjectNumberAssignmentClass"),
            prop("ManufacturerName", dexpi.plantInfo.originSystem or None, semanticIRI="0173-1#02-AAO677#002"),
            prop("DateOfManufacture", dexpi.plantInfo.date or None, semanticIRI="0173-1#02-AAR972#002"),
        ])
        sm.submodel_element.add(plantMeta)
 
        model01 = smc("Model01", "https://admin-shell.io/idta/DEXPI/1/0/Model")
        sm.submodel_element.add(model01)
 
        modelMetadata = smc("ModelMetadata", "https://admin-shell.io/idta/DEXPI/1/0/ModelMetadata")
        addToCollection(modelMetadata.value, [
            # CreationDate aus plantInfo.date (ProteusXML: PlantInformation/@Date)
            prop("CreationDate", dexpi.plantInfo.date or None, semanticIRI="http://sandbox.dexpi.org/rdl/CreationDateRepresentationAssignmentClass"),
            # CreatorName: Quellsystem z.B. "COMOS" aus originSystem
            prop("CreatorName", dexpi.plantInfo.originSystem or None, semanticIRI="http://sandbox.dexpi.org/rdl/CreatorNameAssignmentClass"),
            # DrawingNumber: Drawing.name
            prop("DrawingNumber", dexpi.drawing.name or None, semanticIRI="http://sandbox.dexpi.org/rdl/DrawingNumberAssignmentClass"),
            # DrawingSubTitle: Drawing.title als MLP
            mlp("DrawingSubTitle", dexpi.drawing.title or None, "http://sandbox.dexpi.org/rdl/DrawingSubTitleAssignmentClass"),
            # LastModificationDate: date aus plantInfo
            prop("LastModificationDate", dexpi.plantInfo.date or None, semanticIRI="http://sandbox.dexpi.org/rdl/LastModificationDateRepresentationAssignmentClass"),
        ])
        model01.value.add(modelMetadata)
 
        # Ohne dexpi_xml_path bleibt value=None (File-Element strukturell vorhanden)
        if dexpi_xml_path is not None and Path(dexpi_xml_path).exists():
            internal_xml_path = f"/aasx/dexpi/{Path(dexpi_xml_path).name}"
            self.pending_dexpi_files.append((Path(dexpi_xml_path), internal_xml_path))
            modelFile = aas.File(
                id_short="ModelFile",
                content_type="application/xml",
                value=internal_xml_path,
                semantic_id=semanticId("https://admin-shell.io/idta/DEXPI/1/0/ModelFile"),
            )
        else:
            modelFile = aas.File(
                id_short="ModelFile",
                content_type="application/xml",
                value=None,
                semantic_id=semanticId("https://admin-shell.io/idta/DEXPI/1/0/ModelFile"),
            )
        model01.value.add(modelFile)
 
        # Mapping lokaler ProteusXML-IDs auf globale Asset-IRIs
        mappingDir = smc("MappingDirectory", "https://admin-shell.io/idta/DEXPI/1/0/MappingDirectory")
 
        # Equipment -> TagMapping 
        for eq in dexpi.equipments:
            if not eq.id:
                continue
            # idShort = LocalId bereinigt: "-" wird durch "_" ersetzt
            idShort = cleanStr(eq.id.replace("-", "_"))
            tagMap = smc(idShort, "https://admin-shell.io/idta/DEXPI/1/0/TagMapping")
            addToCollection(tagMap.value, [
                prop("TagName", eq.tag, semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/TagName"),
                prop("Class", eq.componentClass, semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/Class"),
                prop("LocalId", eq.id, semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/LocalId"),
            ])

            # {LocalId}_rel – RelationshipElement
            # first: FragmentReference auf ModelFile-Eintrag in der ProteusXML
            # second: globale Asset-IRI
            first = aas.ModelReference(
                key=(
                    aas.Key(type_=aas.KeyTypes.SUBMODEL, value=f"{self.baseIRI}:Dexpi"),
                    aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value="Model01"),
                    aas.Key(type_=aas.KeyTypes.FILE, value="ModelFile"),
                    aas.Key(type_=aas.KeyTypes.FRAGMENT_REFERENCE, value=f"ProteusXML@ID={eq.id}"),
                ),
                type_=aas.File,
            )

            second = aas.ExternalReference(
                key=(aas.Key(type_=aas.KeyTypes.GLOBAL_REFERENCE, value=f"{self.baseIRI}:Asset"),
            ))
            tagMap.value.add(aas.RelationshipElement(
                id_short=f"{idShort}_rel",
                first=first,
                second=second,
                semantic_id=semanticId("https://admin-shell.io/idta/DEXPI/1/0/MappingRelationship"),
            ))
            mappingDir.value.add(tagMap)

        # Lookup-Indizes für ILF -> Feldgerät in TechnicalData
        tagToSection = self.buildTagToSectionMap()
        fieldDeviceTags = {
            cleanStr(comp.tag).lower().replace("_", ""): cleanStr(comp.tag)
            for comp in self.pea.comps if isinstance(comp, FieldDevice)
        }
 
        # ILF -> TagMapping (ProcessInstrumentationFunction-Variante)
        for loop in dexpi.ilfs:
            if not loop.id:
                continue
            idShort = cleanStr(loop.id.replace("-", "_"))
            tagMap = smc(idShort, "https://admin-shell.io/idta/DEXPI/1/0/TagMapping")
            addToCollection(tagMap.value, [
                prop("TagName", loop.tag, semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/TagName"),
                prop("Class", "InstrumentationLoopFunction", semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/Class"),
                prop("LocalId", loop.id, semanticIRI="https://admin-shell.io/idta/DEXPI/1/0/LocalId"),
            ])

            first = aas.ModelReference(
                key=(
                    aas.Key(type_=aas.KeyTypes.SUBMODEL, value=f"{self.baseIRI}:Dexpi"),
                    aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value="Model01"),
                    aas.Key(type_=aas.KeyTypes.FILE, value="ModelFile"),
                    aas.Key(type_=aas.KeyTypes.FRAGMENT_REFERENCE, value=f"ProteusXML@ID={loop.id}"),
                ),
                type_=aas.File,
            )

            # Passendes Feldgerät in TechnicalData suchen (ILF.tag -> Excel-TAG)
            loopKey = cleanStr(loop.tag).lower().replace("_", "")
            tagIdShort = fieldDeviceTags.get(loopKey)
            sectionName = tagToSection.get(loopKey)

            if tagIdShort and sectionName:
                # Verlinkung auf konkretes Feldgerät im TechnicalData-Submodell
                second = aas.ModelReference(
                    key=(
                        aas.Key(type_=aas.KeyTypes.SUBMODEL, value=f"{self.baseIRI}:TechnicalData"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value="TechnicalProperties"),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value=sectionName),
                        aas.Key(type_=aas.KeyTypes.SUBMODEL_ELEMENT_COLLECTION, value=tagIdShort),
                    ),
                    type_=aas.SubmodelElementCollection,
                )
            else:
                # Kein Feldgerät in Excel gefunden -> Fallback auf Asset-IRI
                second = aas.ExternalReference(
                    key=(aas.Key(type_=aas.KeyTypes.GLOBAL_REFERENCE, value=f"{self.baseIRI}:Asset"),),
                )
            tagMap.value.add(aas.RelationshipElement(
                id_short=f"{idShort}_rel",
                first=first,
                second=second,
                semantic_id=semanticId("https://admin-shell.io/idta/DEXPI/1/0/MappingRelationship"),
            ))
            mappingDir.value.add(tagMap)
 
        if mappingDir.value:
            model01.value.add(mappingDir)
 
        return sm
