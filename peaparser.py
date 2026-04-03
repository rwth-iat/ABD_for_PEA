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
        - HC10_Feldgeräte.xlsx              Feldgeräte (Sensoren, Aktoren, Motoren)
        - HC10_Busklemmen_Kanäle.xlsx       Busklemmen mit Signalkanälen
        - HC10_Klemmenplan.xlsx             Klemmenplan und Verdrahtung
    
    Versionierung
    -------------
    Bei jedem Lauf werden die SHA-256-Prüfsummen der Excel-Dateien mit dem letzten gespeicherten Stand verglichen. 
    Bei Änderungen wird automatisch eine neue Version nach Semantic Versioning erstellt (Major / Minor / Patch) und 
    als JSON-Snapshot unter {PEA-Name}_Versionen/pea_v{Version}.json gespeichert. 
    Metadaten und Versionshistorie werden in metadaten.json bzw. historie.json abgelegt.

    Abhängigkeiten
    --------------
        pip install openpyxl defusedxml
    """

from defusedxml.ElementTree import parse
from pathlib import Path
from peamodel import *
import openpyxl
import hashlib
import shutil
import json
import re


### Statische Variablen
TESTPATH = r"Artefakte"
TESTMTP = 'HC10_manifest_new.aml'
TESTDOC1 = 'HC10_Komponenten.xlsx'
TESTDOC2 = 'HC10_Feldgeräte.xlsx'
TESTDOC3 = 'HC10_Busklemmen_Kanäle.xlsx'
TESTDOC4 = 'HC10_Klemmenplan.xlsx'
NAMESPACE = "{http://www.dke.de/CAEX}"
UNIT_MAP: Dict[int, str] = {
    1000: "Kelvin",
    1001: "Grad Celsius",
    1002: "Grad Fahrenheit",
    1003: "Grad Rankine",
    1004: "Radiant",
    1005: "Grad",
    1006: "Minute",
    1007: "Sekunde",
    1008: "Gon",
    1009: "Umdrehung",
    1010: "Meter",
    1011: "Kilometer",
    1012: "Zentimeter",
    1013: "Millimeter",
    1014: "Mikrometer",
    1015: "Nanometer",
    1016: "Picometer",
    1017: "Angstrom",
    1018: "Fuß",
    1019: "Zoll",
    1020: "Yard",
    1021: "Meile",
    1022: "Nautische Meile",
    1023: "Quadratmeter",
    1024: "Quadratkilometer",
    1025: "Quadratzentimeter",
    1026: "Quadratdezimeter",
    1027: "Quadratmillimeter",
    1028: "Ar",
    1029: "Hektar",
    1030: "Quadratzoll",
    1031: "Quadratfuß",
    1032: "Quadratyard",
    1033: "Quadratmeile",
    1034: "Kubikmeter",
    1035: "Kubikdezimeter",
    1036: "Kubikzentimeter",
    1037: "Kubikmillimeter",
    1038: "Liter",
    1039: "Zentiliter",
    1040: "Milliliter",
    1041: "Hektoliter",
    1042: "Kubikzoll",
    1043: "Kubikfuß",
    1044: "Kubikyard",
    1045: "Kubikmeile",
    1046: "Pint",
    1047: "Quart",
    1048: "US-Gallonen",
    1049: "Imperial Gallonen",
    1050: "Bushel",
    1051: "Barrel",
    1052: "Barrel flüssig",
    1053: "Normkubikfuß",
    1054: "Sekunde",
    1055: "Kilosekunde",
    1056: "Millisekunde",
    1057: "Mikrosekunde",
    1058: "Minute",
    1059: "Stunde",
    1060: "Tag",
    1061: "Meter pro Sekunde",
    1062: "Millimeter pro Sekunde",
    1063: "Meter pro Stunde",
    1064: "Kilometer pro Stunde",
    1065: "Knoten",
    1066: "Zoll pro Sekunde",
    1067: "Fuß pro Sekunde",
    1068: "Yard pro Sekunde",
    1069: "Zoll pro Minute",
    1070: "Fuß pro Minute",
    1071: "Yard pro Minute",
    1072: "Zoll pro Stunde",
    1073: "Fuß pro Stunde",
    1074: "Yard pro Stunde",
    1075: "Meilen pro Stunde",
    1076: "Meter pro Quadratsekunde",
    1077: "Hertz",
    1078: "Terahertz",
    1079: "Gigahertz",
    1080: "Megahertz",
    1081: "Kilohertz",
    1082: "Pro Sekunde",
    1083: "Pro Minute",
    1084: "Umdrehungen pro Sekunde",
    1085: "Umdrehungen pro Minute",
    1086: "Radiant pro Sekunde",
    1087: "Pro Quadratsekunden",
    1088: "Kilogramm",
    1089: "Gramm",
    1090: "Milligramm",
    1091: "Megagramm",
    1092: "Metrische Tonne",
    1093: "Unze",
    1094: "Pfund",
    1095: "US-Tonne",
    1096: "Britische Tonne",
    1097: "Kilogramm pro Kubikmeter",
    1098: "Megagramm pro Kubikmeter",
    1099: "Kilogramm pro Kubikdezimeter",
    1100: "Gramm pro Kubikzentimeter",
    1101: "Gramm pro Kubikmeter",
    1102: "Metrische Tonne pro Kubikmeter",
    1103: "Kilogramm pro Liter",
    1104: "Gramm pro Milliliter",
    1105: "Gramm pro Liter",
    1106: "Pfund pro Kubikzoll",
    1107: "Pfund pro Kubikfuß",
    1108: "Pfund pro US-Gallonen",
    1109: "US-Tonnen pro Kubikyard",
    1110: "Grad Twaddell",
    1111: "Grad Baumé (schwer)",
    1112: "Grad Baumé (leicht)",
    1113: "Grad API",
    1114: "Specific gravity unit_MAP",
    1115: "Kilogramm pro Meter",
    1116: "Milligramm pro Meter",
    1117: "Tex",
    1118: "Kilogramm mal Quadratmeter",
    1119: "Kilogramm mal Meter pro Sekunde",
    1120: "Newton",
    1121: "Meganewton",
    1122: "Kilonewton",
    1123: "Millinewton",
    1124: "Mikronewton",
    1125: "Kilogramm mal Quadratmeter pro Sekunde",
    1126: "Newton mal Meter",
    1127: "Meganewton mal Meter",
    1128: "Kilonewton mal Meter",
    1129: "Millinewton mal Meter",
    1130: "Pascal",
    1131: "Gigapascal",
    1132: "Megapascal",
    1133: "Kilopascal",
    1134: "Millipascal",
    1135: "Mikropascal",
    1136: "Hektopascal",
    1137: "Bar",
    1138: "Millibar",
    1139: "Torr",
    1140: "Atmosphären",
    1141: "Pfund pro Quadratzoll",
    1142: "Pfund pro quadratinch (absolut)",
    1143: "Pfund pro quadratinch (gauge)",
    1144: "Gramm pro Quadratzentimeter",
    1145: "Kilogramm pro Quadratzentimeter",
    1146: "Zoll Wassersäule",
    1147: "Zoll Wassersäule bei 4 Grad Celsius",
    1148: "Zoll Wassersäule bei 68 Grad Fahrenheit",
    1149: "Millimeter Wassersäule",
    1150: "Millimeter Wassersäule bei 4 Grad Celsius",
    1151: "Millimeter Wassersäule bei 68 Grad Fahrenheit",
    1152: "Fuß Wassersäule",
    1153: "Fuß Wassersäule bei 4 Grad Celsius",
    1154: "Fuß Wassersäule bei 68 Grad Fahrenheit",
    1155: "Zoll Quecksilbersäule",
    1156: "Zoll Quecksilbersäule bei 0 Grad Celsius",
    1157: "Millimeter Quecksilbersäule",
    1158: "Millimeter Quecksilbersäule bei 0 Grad Celsius",
    1159: "Pascalsekunde",
    1160: "Quadratmeter pro Sekunde",
    1161: "Poise",
    1162: "Zentipoise",
    1163: "Stokes",
    1164: "Zentistokes",
    1165: "Newton pro Meter",
    1166: "Millinewton pro Meter",
    1167: "Joule",
    1168: "Exajoule",
    1169: "Petajoule",
    1170: "Terajoule",
    1171: "Gigajoule",
    1172: "Megajoule",
    1173: "Kilojoule",
    1174: "Millijoule",
    1175: "Wattstunde",
    1176: "Terawattstunde",
    1177: "Gigawattstunde",
    1178: "Megawattstunde",
    1179: "Kilowattstunde",
    1180: "Kalorie (thermochemisch)",
    1181: "Kilokalorie (thermochemisch)",
    1182: "Megakalorie (thermochemisch)",
    1183: "British thermal unit",
    1184: "Decatherm",
    1185: "Fuß mal Pfund",
    1186: "Watt",
    1187: "Terawatt",
    1188: "Gigawatt",
    1189: "Megawatt",
    1190: "Kilowatt",
    1191: "Milliwatt",
    1192: "Mikrowatt",
    1193: "Nanowatt",
    1194: "Picowatt",
    1195: "Megakalorie pro Stunde",
    1196: "Megajoule pro Stunde",
    1197: "Britische thermische Einheit pro Stunde",
    1198: "Pferdestärke",
    1199: "Watt pro Meter mal Kelvin",
    1200: "Watt pro Quadratmeter mal Kelvin",
    1201: "Quadratmeter mal Kelvin pro Watt",
    1202: "Joule pro Kelvin",
    1203: "Kilojoule pro Kelvin",
    1204: "Joule pro Kilogramm mal Kelvin",
    1205: "Kilojoule pro Kilogramm mal Kelvin",
    1206: "Joule pro Kilogramm",
    1207: "Megajoule pro Kilogramm",
    1208: "Kilojoule pro Kilogramm",
    1209: "Ampere",
    1210: "Kiloampere",
    1211: "Milliampere",
    1212: "Mikroampere",
    1213: "Nanoampere",
    1214: "Picoampere",
    1215: "Coulomb",
    1216: "Megacoulomb",
    1217: "Kilocoulomb",
    1218: "Mikrocoulomb",
    1219: "Nanocoulomb",
    1220: "Picocoulomb",
    1221: "Amperestunde",
    1222: "Coulomb pro Kubikmeter",
    1223: "Coulomb pro Kubikmillimeter",
    1224: "Coulomb pro Kubikzentimeter",
    1225: "Kilocoulomb pro Kubikmeter",
    1226: "Millicoulomb pro Kubikmeter",
    1227: "Mikrocoulomb pro Kubikmeter",
    1228: "Coulomb pro Quadratmeter",
    1229: "Coulomb pro Quadratmillimeter",
    1230: "Coulomb pro Quadratzentimeter",
    1231: "Kilocoulomb pro Quadratmeter",
    1232: "Millicoulomb pro Quadratmeter",
    1233: "Mikrocoulomb pro Quadratmeter",
    1234: "Volt pro Meter",
    1235: "Megavolt pro Meter",
    1236: "Kilovolt pro Meter",
    1237: "Volt pro Zentimeter",
    1238: "Millivolt pro Meter",
    1239: "Mikrovolt pro Meter",
    1240: "Volt",
    1241: "Megavolt",
    1242: "Kilovolt",
    1243: "Millivolt",
    1244: "Mikrovolt",
    1245: "Farad",
    1246: "Millifarad",
    1247: "Mikrofarad",
    1248: "Nanofarad",
    1249: "Picofarad",
    1250: "Farad pro Meter",
    1251: "Mikrofarad pro Meter",
    1252: "Nanofarad pro Meter",
    1253: "Picofarad pro Meter",
    1254: "Coulomb mal Meter",
    1255: "Ampere pro Quadratmeter",
    1256: "Megaampere pro Quadratmeter",
    1257: "Ampere pro Quadratzentimeter",
    1258: "Kiloampere pro Quadratmeter",
    1259: "Ampere pro Meter",
    1260: "Kiloampere pro Meter",
    1261: "Ampere pro Zentimeter",
    1262: "Tesla",
    1263: "Millitesla",
    1264: "Mikrotesla",
    1265: "Nanotesla",
    1266: "Weber",
    1267: "Milliweber",
    1268: "Weber pro Meter",
    1269: "Kiloweber pro Meter",
    1270: "Henry",
    1271: "Millihenry",
    1272: "Mikrohenry",
    1273: "Nanohenry",
    1274: "Picohenry",
    1275: "Henry pro Meter",
    1276: "Mikrohenry pro Meter",
    1277: "Nanohenry pro Meter",
    1278: "Ampere mal Quadratmeter",
    1279: "Newton mal Quadratmeter pro Ampere",
    1280: "Weber mal Meter",
    1281: "Ohm",
    1282: "GigaOhm",
    1283: "MegaOhm",
    1284: "KiloOhm",
    1285: "MilliOhm",
    1286: "MikroOhm",
    1287: "Siemens",
    1288: "Kilosiemens",
    1289: "Millisiemens",
    1290: "Mikrosiemens",
    1291: "Ohm mal Meter",
    1292: "GigaOhm mal Meter",
    1293: "MegaOhm mal Meter",
    1294: "KiloOhm mal Meter",
    1295: "Ohm mal Zentimeter",
    1296: "MilliOhm mal Meter",
    1297: "MikroOhm mal Meter",
    1298: "NanoOhm mal Meter",
    1299: "Siemens pro Meter",
    1300: "Megasiemens pro Meter",
    1301: "Kilosiemens pro Meter",
    1302: "Millisiemens pro Zentimeter",
    1303: "Mikrosiemens pro Millimeter",
    1304: "Pro Henry",
    1305: "Steradiant",
    1306: "Watt pro Steradiant",
    1307: "Watt pro Steradiant mal Quadratmeter",
    1308: "Watt pro Quadratmeter",
    1309: "Lumen",
    1310: "Lumensekunde",
    1311: "Lumenstunde",
    1312: "Lumen pro Quadratmeter",
    1313: "Lumen pro Watt",
    1314: "Lux",
    1315: "Luxsekunde",
    1316: "Candela",
    1317: "Candela pro Quadratmeter",
    1318: "Gramm pro Sekunde",
    1319: "Gramm pro Minute",
    1320: "Gramm pro Stunde",
    1321: "Gramm pro Tag",
    1322: "Kilogramm pro Sekunde",
    1323: "Kilogramm pro Minute",
    1324: "Kilogramm pro Stunde",
    1325: "Kilogramm pro Tag",
    1326: "Metrische Tonne pro Sekunde",
    1327: "Metrische Tonne pro Minute",
    1328: "Metrische Tonne pro Stunde",
    1329: "Metrische Tonne pro Tag",
    1330: "Pfund pro Sekunde",
    1331: "Pfund pro Minute",
    1332: "Pfund pro Stunde",
    1333: "Pfund pro Tag",
    1334: "US-Tonnen pro Sekunde",
    1335: "US-Tonnen pro Minute",
    1336: "US-Tonnen pro Stunde",
    1337: "US-Tonnen pro Tag",
    1338: "Britische Tonnen pro Sekunde",
    1339: "Britische Tonnen pro Minute",
    1340: "Britische Tonnen pro Stunde",
    1341: "Britische Tonnen pro Tag",
    1342: "Prozent",
    1343: "Prozent Feststoffe pro Gewichtseinheit",
    1344: "Prozent Feststoffe pro Volumeneinheit",
    1345: "Prozent Dampfqualität",
    1346: "Grad plato",
    1347: "Kubikmeter pro Sekunde",
    1348: "Kubikmeter pro Minute",
    1349: "Kubikmeter pro Stunde",
    1350: "Kubikmeter pro Tag",
    1351: "Liter pro Sekunde",
    1352: "Liter pro Minute",
    1353: "Liter pro Stunde",
    1354: "Liter pro Tag",
    1355: "Megaliter pro Tag",
    1356: "Kubikfuß pro Sekunde",
    1357: "Kubikfuß pro Minute",
    1358: "Kubikfuß pro Stunde",
    1359: "Kubikfuß pro Tag",
    1360: "Standard Kubikfuß pro Minute",
    1361: "Standard Kubikfuß pro Stunde",
    1362: "US-Gallonen pro Sekunde",
    1363: "US-Gallonen pro Minute",
    1364: "US-Gallonen pro Stunde",
    1365: "US-Gallonen pro Tag",
    1366: "Mega US-Gallonen pro Tag",
    1367: "Imperial Gallonen pro Sekunde",
    1368: "Imperial Gallonen pro Minute",
    1369: "Imperial Gallonen pro Stunde",
    1370: "Imperial Gallonen pro Tag",
    1371: "Barrel pro Sekunde",
    1372: "Barrel pro Minute",
    1373: "Barrel pro Stunde",
    1374: "Barrel pro Tag",
    1375: "Watt pro Quadratmeter",
    1376: "Milliwatt pro Quadratmeter",
    1377: "Mikrowatt pro Quadratmeter",
    1378: "Picowatt pro Quadratmeter",
    1379: "Pascalsekunde pro Kubikmeter",
    1380: "Newtonsekunde pro Meter",
    1381: "Pascalsekunde pro Meter",
    1382: "Bel",
    1383: "Dezibel",
    1384: "Mol",
    1385: "Kilomol",
    1386: "Millimol",
    1387: "Mikromol",
    1388: "Kilogramm pro Mol",
    1389: "Gramm pro Mol",
    1390: "Kubikmeter pro Mol",
    1391: "Kubikdezimeter pro Mol",
    1392: "Kubikzentimeter pro Mol",
    1393: "Liter pro Mol",
    1394: "Joule pro Mol",
    1395: "Kilojoule pro Mol",
    1396: "Joule pro Mol mal Kelvin",
    1397: "Mol pro Kubikmeter",
    1398: "Mol pro Kubikdezimeter",
    1399: "Mol pro Liter",
    1400: "Mol pro Kilogramm",
    1401: "Millimol pro Kilogramm",
    1402: "Becquerel",
    1403: "Megabecquerel",
    1404: "Kilobecquerel",
    1405: "Becquerel pro Kilogramm",
    1406: "Kilobecquerel pro Kilogramm",
    1407: "Megabecquerel pro Kilogramm",
    1408: "Grau",
    1409: "Milligray",
    1410: "Rad",
    1411: "Sievert",
    1412: "Millisievert",
    1413: "Rem",
    1414: "Coulomb pro Kilogramm",
    1415: "Millicoulomb pro Kilogramm",
    1416: "Röntgen",
    1417: "Magnetische Energiedichte",
    1418: "Pro Elektronenvolt pro Kubikmeter",
    1419: "Kubikmeter pro Coulomb",
    1420: "Volt pro Kelvin",
    1421: "Millivolt pro Kelvin",
    1422: "pH-Wert",
    1423: "Teile pro Million",
    1424: "Teile pro Milliarde",
    1425: "Teile pro Billion",
    1426: "Grad Brix",
    1427: "Grad Balling",
    1428: "Proof per volume",
    1429: "Proof per mass",
    1430: "Pfund pro Imperial Gallone",
    1431: "Kilokalorie pro Sekunde",
    1432: "Kilokalorie pro Minute",
    1433: "Kilokalorie pro Stunde",
    1434: "Kilokalorie pro Tag",
    1435: "Megakalorie pro Sekunde",
    1436: "Megakalorie pro Minute",
    1437: "Megakalorie pro Tag",
    1438: "Kilojoule pro Sekunde",
    1439: "Kilojoule pro Minute",
    1440: "Kilojoule pro Stunde",
    1441: "Kilojoule pro Tag",
    1442: "Megajoule pro Sekunde",
    1443: "Megajoule pro Minute",
    1444: "Megajoule pro Tag",
    1445: "Britische thermische Einheit pro Sekunde",
    1446: "Britische thermische Einheit pro Minute",
    1447: "Britische thermische Einheit pro Tag",
    1448: "Mikro US-Gallone pro Sekunde",
    1449: "Milli US-Gallone pro Sekunde",
    1450: "Kilo US-Gallone pro Sekunde",
    1451: "Mega US-Gallone pro Sekunde",
    1452: "Mikro US-Gallone pro Minute",
    1453: "Milli US-Gallone pro Minute",
    1454: "Kilo US-Gallone pro Minute",
    1455: "Mega US-Gallone pro Minute",
    1456: "Mikro US-Gallone pro Stunde",
    1457: "Milli US-Gallone pro Stunde",
    1458: "Kilo US-Gallone pro Stunde",
    1459: "Mega US-Gallone pro Stunde",
    1460: "Mikro US-Gallone pro Tag",
    1461: "Milli US-Gallone pro Tag",
    1462: "Kilo US-Gallone pro Tag",
    1463: "Mikro Imperial Gallone pro Sekunde",
    1464: "Milli Imperial Gallone pro Sekunde",
    1465: "Kilo Imperial Gallone pro Sekunde",
    1466: "Mega Imperial Gallone pro Sekunde",
    1467: "Mikro Imperial Gallone pro Minute",
    1468: "Milli Imperial Gallone pro Minute",
    1469: "Kilo Imperial Gallone pro Minute",
    1470: "Mega Imperial Gallone pro Minute",
    1471: "Mikro Imperial Gallone pro Stunde",
    1472: "Milli Imperial Gallone pro Stunde",
    1473: "Kilo Imperial Gallone pro Stunde",
    1474: "Mega Imperial Gallone pro Stunde",
    1475: "Mikro Imperial Gallone pro Tag",
    1476: "Milli Imperial Gallone pro Tag",
    1477: "Kilo Imperial Gallone pro Tag",
    1478: "Mega Imperial Gallone pro Tag",
    1479: "Mikrobarrel pro Sekunde",
    1480: "Millibarrel pro Sekunde",
    1481: "Kilobarrel pro Sekunde",
    1482: "Megabarrel pro Sekunde",
    1483: "Mikrobarrel pro Minute",
    1484: "Millibarrel pro Minute",
    1485: "Kilobarrel pro Minute",
    1486: "Megabarrel pro Minute",
    1487: "Mikrobarrel pro Stunde",
    1488: "Millibarrel pro Stunde",
    1489: "Kilobarrel pro Stunde",
    1490: "Megabarrel pro Stunde",
    1491: "Mikrobarrel pro Tag",
    1492: "Millibarrel pro Tag",
    1493: "Kilobarrel pro Tag",
    1494: "Megabarrel pro Tag",
    1495: "Kubikmikrometer pro Sekunde",
    1496: "Kubikmillimeter pro Sekunde",
    1497: "Kubikkilometer pro Sekunde",
    1498: "Kubikmegameter pro Sekunde",
    1499: "Kubikmikrometer pro Minute",
    1500: "Kubikmillimeter pro Minute",
    1501: "Kubikkilometer pro Minute",
    1502: "Kubikmegameter pro Minute",
    1503: "Kubikmikrometer pro Stunde",
    1504: "Kubikmillimeter pro Stunde",
    1505: "Kubikkilometer pro Stunde",
    1506: "Kubikmegameter pro Stunde",
    1507: "Kubikmikrometer pro Tag",
    1508: "Kubikmillimeter pro Tag",
    1509: "Kubikkilometer pro Tag",
    1510: "Kubikmegameter pro Tag",
    1511: "Kubikzentimeter pro Sekunde",
    1512: "Kubikzentimeter pro Minute",
    1513: "Kubikzentimeter pro Stunde",
    1514: "Kubikzentimeter pro Tag",
    1515: "Kilokalorie pro Kilogramm",
    1516: "Britische thermische Einheit pro Pfund",
    1517: "Kiloliter",
    1518: "Kiloliter pro Minute",
    1519: "Kiloliter pro Stunde",
    1520: "Kiloliter pro Tag",
    1551: "Siemens pro Zentimeter",
    1552: "Mikrosiemens pro Zentimeter",
    1553: "Millisiemens pro Meter",
    1554: "Mikrosiemens pro Meter",
    1555: "Megaohm Zentimeter",
    1556: "Kiloohm Zentimeter",
    1557: "Gewichtprozent",
    1558: "Milligramm pro Liter",
    1559: "Mikogramm pro Liter",
    1560: "Prozentuale Sättigung",
    1561: "Volumen pro Million",
    1562: "Volumenprozent",
    1563: "Milliliter pro Minute",
    1564: "Milligramm pro Kubikzentimeter",
    1565: "Milligramm pro Liter",
    1566: "Milligramm pro Kubikmeter",
    1567: "Karat",
    1568: "Pfund (troy or apothecary)",
    1569: "Unze (troy or apothecary)",
    1570: "Unze (U.S. fluid)",
    1571: "Kubikzentimeter",
    1572: "acre foot",
    1573: "Kubikmeter",
    1574: "Liter",
    1575: "Standard Kubikmeter",
    1576: "Standard Liter",
    1577: "Milliliter pro Sekunde",
    1578: "Milliliter pro Stunde",
    1579: "Milliliter pro Tag",
    1580: "acre foot pro Sekunde",
    1581: "acre foot pro Minute",
    1582: "acre foot pro Stunde",
    1583: "acre foot pro Tag",
    1584: "Unze pro Sekunde",
    1585: "Unze pro Minute",
    1586: "Unze pro Stunde",
    1587: "Unze pro Tag",
    1588: "Standardkubikmeter pro Sekunde",
    1589: "Standardkubikmeter pro Minute",
    1590: "Standardkubikmeter pro Stunde",
    1591: "Standardkubikmeter pro Tag",
    1592: "Standardliter pro Sekunde",
    1593: "Standardliter pro Minute",
    1594: "Standardliter pro Stunde",
    1595: "Standardliter pro Tag",
    1596: "Standardkubikmeter pro Sekunde",
    1597: "Standardkubikmeter pro Minute",
    1598: "Standardkubikmeter pro Stunde",
    1599: "Standardkubikmeter pro Tag",
    1600: "Standardliter pro Sekunde",
    1601: "Standardliter pro Minute",
    1602: "Standardliter pro Stunde",
    1603: "Standardliter pro Tag",
    1604: "Standardkubikfuß pro Sekuknde",
    1605: "Standardkubikfuß pro Tag",
    1606: "Unze pro Sekunde",
    1607: "Unze pro Minute",
    1608: "Unze pro Stunde",
    1609: "Unze pro Tag",
    1610: "Pascal (absolut)",
    1611: "Pascal (gauge)",
    1612: "Gigapascal (absolut)",
    1613: "Gigapascal (Gauge)",
    1614: "Megapascal (absolut)",
    1615: "Megapascal (Gauge)",
    1616: "Kilopascal (absolut)",
    1617: "Kilopascal (Gauge)",
    1618: "Millipascal (absolut)",
    1619: "Millipascal (Gauge)",
    1620: "Micropascal (absolut)",
    1621: "Micropascal (Gauge)",
    1622: "Hektopascal (absolut)",
    1623: "Hektopascal (Gauge)",
    1624: "Grammkraft pro Quadratzentimeter (absolut)",
    1625: "Grammkraft pro Quadratzentimeter (Gauge)",
    1626: "Kilogrammkraft pro Quadratzentimeter (absolut)",
    1627: "Kilogrammkraft pro Quadratzentimeter (Gauge)",
    1628: "Standarddichte bei 4°C",
    1629: "Standarddichte bei 15°C",
    1630: "Standarddichte bei 20°C",
    1631: "Metrische Pferdestärken",
    1632: "Teile pro Billion",
    1633: "Hektoliter pro Sekunde",
    1634: "Hektoliter pro Minute",
    1635: "Hektoliter pro Stunde",
    1636: "Hektoliter pro Tag",
    1637: "Barrel (US flüssig) pro Sekunde",
    1638: "Barrel (US flüssig) pro Minute",
    1639: "Barrel (US flüssig) pro Stunde",
    1640: "Barrel (US flüssig) pro Tag",
    1641: "Barrel (U.S. federal)",
    1642: "Barrel (U.S. federal) pro Sekunde",
    1643: "Barrel (U.S. federal) pro Minute",
    1644: "Barrel (U.S. federal) pro Stunde",
    1645: "Barrel (U.S. federal) pro Tag",
    1999: "Spezial",
}
LINE_WIDTH = shutil.get_terminal_size().columns


class PeaParser:
    """Die technische Dokumentation einer PEA erfassen und versionieren"""
    def __init__(self, basepath: str):
        self.basepath = Path(basepath)       # Verzeichnis, in dem sich alle Datenquellen befinden
        self.pea = Pea()
        self.workbooks: Dict[str, openpyxl.Workbook] = {}
        self.peaDir: Path = None

        self.metadataFile = self.basepath / "metadaten.json"
        self.historyFile = self.basepath / "historie.json"
        self.metadata = self.loadMetadata()
        self.history = self.loadHistory()

        self.excelFiles = {
            'komponenten': TESTDOC1,
            'feldgeraete': TESTDOC2,  
            'busklemmen': TESTDOC3,
            'klemmen': TESTDOC4
        }

    def parse(self) -> Pea:
        """Hauptmethode zum Parsen aller Dateien"""
        self.parseMtp()                 # MTP-Informationen parsen

        # PEA-Echtzeitdaten in der richtigen Reihenfolge parsen
        self.loadWorkbooks()
        self.parseComponents()          # Komponenten der PEA
        self.parseFieldDevices()        # Feldgeräte der PEA
        self.parseBusTerminals()        # Busklemmen und Kanälen
        self.parseTerminalPlan()        # Klemmen und Verdrahtung

        self.peaDir = self.basepath / f"{self.pea.name}_Versionen"
        self.peaDir.mkdir(exist_ok=True)
        
        return self.pea

    def parseMtp(self):
        # Mtp-Datei parsen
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
                                        instNode.get("RefBaseSystemUnitPath") == "MTPDataObjectSUCLib/DataAssembly/MtpElement/MtpInformationLabel" or
                                        instNode.get("RefBaseSystemUnitPath") == "MTPDataObjectSUCLib/DataAssembly/MtpElement/WebServerUrlInfo" or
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
                                                inst.default = float(defaultVal) 
                                            elif attrName == "VMin":
                                                inst.addMin(float(defaultVal))
                                            elif attrName == "VMax":
                                                inst.addMax(float(defaultVal))
                                            elif attrName == "VUnit":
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
                                                # get the instance the procedure refers to
                                                procParam = mtp.getInstance(refNode.findtext(f"{NAMESPACE}Value"))

                                                # add the instance to the procedure's params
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
                                if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                    hmi.width = int(gchild.findtext(f"{NAMESPACE}Value"))
                                elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                    hmi.width = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                            # Höhe
                            elif gchild.get("Name") == "Height":
                                if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                    hmi.height = int(gchild.findtext(f"{NAMESPACE}Value"))
                                elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                    hmi.height = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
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
                            # add Quelle-Objects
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
                            # Funktionslinie Objekte hinzufügen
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
                            # Messlinie Objekte hinzufügen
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
                            # set type to service
                            hmi.type = "Service"
                            for gchild in hminode:
                                if gchild.tag == f"{NAMESPACE}Attribute":
                                    if gchild.get("Name") == "Width":
                                        if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                            hmi.width = int(gchild.findtext(f"{NAMESPACE}Value"))
                                        elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                            hmi.width = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                                    elif gchild.get("Name") == "Height":
                                        if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                            hmi.height = int(gchild.findtext(f"{NAMESPACE}Value"))
                                        elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                            hmi.height = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                                    elif gchild.get("Name") == "HierarchyLevel":
                                        if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                                        elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                                elif gchild.tag == f"{NAMESPACE}InternalElement":
                                    # add visual object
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
                                        if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                            hmi.width = int(gchild.findtext(f"{NAMESPACE}Value"))
                                        elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                            hmi.width = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                                    elif gchild.get("Name") == "Height":
                                        if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                            hmi.height = int(gchild.findtext(f"{NAMESPACE}Value"))
                                        elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                            hmi.height = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                                    elif gchild.get("Name") == "HierarchyLevel":
                                        if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                                        elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                            hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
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
                                    # Messlinie Objekte hinzufügen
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
                                    # Funktionslinie Objekte hinzufügen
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
                # parse HMI Information for HC30
                hminode = child.find(f".//*[@RefBaseSystemUnitPath='MTPHMISUCLib/Picture'][@Name='{mtp.name}']")
                # create hmi
                hmi = HMI()
                # Typ zu RI setzen because HC30 doesn't support services
                hmi.type = "RI"
                for gchild in hminode:
                    if gchild.tag == f"{NAMESPACE}Attribute":
                        if gchild.get("Name") == "Width":
                            if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                hmi.width = int(gchild.findtext(f"{NAMESPACE}Value"))
                            elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                hmi.width = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                        elif gchild.get("Name") == "Height":
                            if int(gchild.findtext(f"{NAMESPACE}Value")) is not None:
                                hmi.height = int(gchild.findtext(f"{NAMESPACE}Value"))
                            elif int(gchild.findtext(f"{NAMESPACE}DefaultValue")) is not None:
                                hmi.height = int(gchild.findtext(f"{NAMESPACE}DefaultValue"))
                        elif gchild.get("Name") == "HierarchyLevel":
                            if gchild.findtext(f"{NAMESPACE}Value") is not None:
                                hmi.hierarchy = gchild.findtext(f"{NAMESPACE}Value")
                            elif gchild.findtext(f"{NAMESPACE}DefaultValue") is not None:
                                hmi.hierarchy = gchild.findtext(f"{NAMESPACE}DefaultValue")
                    elif gchild.tag == f"{NAMESPACE}InternalElement" and gchild.get("RefBaseSystemUnitPath") == "MTPHMISUCLib/Connection/MeasurementLine":
                        # Messlinie Objekte hinzufügen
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
                        # add Quelle-Objects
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
        
        # get sensors and actuators
        for i in mtp.insts:
            if not (mtp.hasParameter(i.id) or mtp.hasProcedure(i.id) or mtp.hasService(i.id) or i.name == "MtpInforamtionLabel"):
                mtp.sensacts.append(i)

    def loadWorkbooks(self):
        for key, filename in self.excelFiles.items():
            filepath = self.basepath / filename
            if filepath.exists():
                self.workbooks[key] = openpyxl.load_workbook(filepath, data_only=True)
            else:
                print(f"\n  Datei nicht gefunden: {filename}")
    
    def parseComponents(self):
        """Komponenten der PEA parsen"""
        if "komponenten" not in self.workbooks:
            return

        ws = self.workbooks['komponenten']["Komponenten"]
        header = self.getHeaderMap(ws)

        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG (Komponente)')
            komponentenTyp = self.getCellValue(ws, row, header, 'KomponentenTyp')
            
            if not tag and not komponentenTyp:
                continue

            hersteller = self.getCellValue(ws, row, header, 'Hersteller')
            geraeteTyp_modell = self.getCellValue(ws, row, header, 'Gerätetyp / Modell')
            artikelNr = self.getCellValue(ws, row, header, 'Artikel-Nr. / Seriennr.')
            nennspannungEingang = self.getCellValue(ws, row, header, 'SpannungsAngabe Eingang (Wert | Einheit | Phase)')
            nennspannungAusgang = self.getCellValue(ws, row, header, 'SpannungsAngabe Ausgang (Wert | Einheit | Phase)')
            nennstrom_leistung = self.getCellValue(ws, row, header, 'Nennstrom / Leistung')
            sicherungRef = self.getCellValue(ws, row, header, 'Zugehörige Sicherung')
            relaisRef = self.getCellValue(ws, row, header, 'Zugehöriges Relais')
            steckplatz_baureihe = self.getCellValue(ws, row, header, 'Steckplatz / Baureihe')
            bemerkung = self.getCellValue(ws, row, header, 'Bemerkung')

            komponente = self.createComponent(
                tag=tag, 
                typ=komponentenTyp, 
                hersteller=hersteller,
                geraeteTyp_modell=geraeteTyp_modell, 
                artikelNr=artikelNr, 
                nennspannungEingang=nennspannungEingang, 
                nennspannungAusgang=nennspannungAusgang,
                nennstrom_leistung=nennstrom_leistung, 
                sicherungRef=sicherungRef, 
                relaisRef=relaisRef, 
                steckplatz_baureihe=steckplatz_baureihe,
                bemerkung=bemerkung
            )
            if komponente:
                self.pea.addComponent(komponente)

    def parseFieldDevices(self):
        """Erweiterte Details für die Feldgeräte parsen"""
        if "feldgeraete" not in self.workbooks:
            return
        
        ws = self.workbooks['feldgeraete']['Feldgeräte']
        header = self.getHeaderMap(ws)
        
        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG (PLT)')
            if not tag:
                continue

            funktion = self.getCellValue(ws, row, header, 'Funktion')
            hersteller = self.getCellValue(ws, row, header, 'Hersteller')
            geraeteTyp = self.getCellValue(ws, row, header, 'Gerätetyp')
            modell = self.getCellValue(ws, row, header, 'Modell')
            artikelNr = self.getCellValue(ws, row, header, 'Seriennummer')
            signalart = self.getCellValue(ws, row, header, 'Signalart (KanalTyp)')
            messbereich = self.getCellValue(ws, row, header, 'Messbereich')
            prozessdruck = self.getCellValue(ws, row, header, 'Prozessdruck')
            prozessanschluss = self.getCellValue(ws, row, header, 'Prozessanschluss')
            hilfsenergie = self.getCellValue(ws, row, header, 'Hilfsenergie(SpannungsAngabe)')
            stromaufnahme_leistung = self.getCellValue(ws, row, header, 'Stromaufnahme [A] / Leistung [W]')
            feinsicherung = self.getCellValue(ws, row, header, 'Feinsicherung')

            komponente = self.pea.getComponent(tag)
            if komponente and isinstance(komponente, Feldgeraet):
                komponente.funktion = funktion
                komponente.hersteller = hersteller or komponente.hersteller
                komponente.geraeteTyp = geraeteTyp or komponente.geraeteTyp
                komponente.modell = modell or komponente.modell
                komponente.artikelNummer = artikelNr or komponente.artikelNummer
                komponente.signalart = signalart
                komponente.messbereich = messbereich
                komponente.prozessdruck = prozessdruck
                komponente.prozessanschluss = prozessanschluss
                if hilfsenergie:
                    komponente.nennspannungEingang = SpannungsAngabe.fromString(hilfsenergie)
                komponente.stromaufnahme = self.extractRatedCurrentIn(stromaufnahme_leistung) or komponente.stromaufnahme
                komponente.leistung = self.extractPower(stromaufnahme_leistung) or komponente.leistung
                komponente.feinsicherung = feinsicherung
               
            elif not komponente:
                feldgeraet = Feldgeraet(
                    tag=tag,
                    typ=KomponentenTyp.FELDGERAET,
                    hersteller=hersteller,
                    artikelNummer=artikelNr,
                    geraeteTyp=geraeteTyp,
                    modell=modell,
                    funktion=funktion,
                    signalart=signalart,
                    messbereich=messbereich,
                    prozessdruck=prozessdruck,
                    prozessanschluss=prozessanschluss,
                    nennspannungEingang=hilfsenergie,
                    stromaufnahme=self.extractRatedCurrentIn(stromaufnahme_leistung),
                    leistung=self.extractPower(stromaufnahme_leistung),
                    feinsicherung=feinsicherung
                )
                self.pea.addComponent(feldgeraet)

    def parseBusTerminals(self):
        """Busklemmen und Kanäle der PEA parsen"""
        if 'busklemmen' not in self.workbooks:
            return

        ws = self.workbooks['busklemmen']["Busklemmen_Kanäle"]
        header = self.getHeaderMap(ws)

        # Dictionary, um Kanäle nach Steckplatz zu gruppieren
        busklemmenDict = {}

        for row in range(2, ws.max_row + 1):
            tag = self.getCellValue(ws, row, header, 'TAG')
            modell = self.getCellValue(ws, row, header, 'Modell (Busklemme)')           
            steckplatzStr = self.getCellValue(ws, row, header, 'Steckplatz')      
            kanalTyp = self.getCellValue(ws, row, header, 'KanalTyp')    
            protokoll = self.getCellValue(ws, row, header, 'Protokoll')       
            port = self.getCellValue(ws, row, header, 'Kanal-Nr. / Port')         
            leiterfarbe = self.getCellValue(ws, row, header, 'Leiterfarbe (Kanal)')      
            signal = self.getCellValue(ws, row, header, 'Signal / Beschreibung')           
            zielTag = self.getCellValue(ws, row, header, 'Ziel TAG')         
            klemme = self.getCellValue(ws, row, header, 'Anschlussklemme')        # Anschlussklemme           
            funktion = self.getCellValue(ws, row, header, 'Funktion')        
            
            if not steckplatzStr or not tag:
                continue
            
            steckplatz = self.extractNumber(steckplatzStr)
            
            if steckplatz not in busklemmenDict:
                busklemmenDict[steckplatz] = {  
                    'tag': tag,
                    'modell': modell,
                    'kanalTyp': kanalTyp, 
                    'kanaele': []
                }
            
            kanal = Kanal(
                bezeichnung=port, 
                ziel=zielTag, 
                protokoll=protokoll,
                leiterfarbe=leiterfarbe,
                signal=signal,
                klemme=klemme,          # Anschlussklemme
                funktion=funktion
            )
            busklemmenDict[steckplatz]['kanaele'].append(kanal)
        
        # Busklemmen-Objekte erstellen und zur PEA hinzufügen
        for steckplatz, data in sorted(busklemmenDict.items()):
            kanalTyp = None
            if data['kanalTyp']:
                try:
                    kanalTyp = KanalTyp[str(data['kanalTyp']).strip()]
                except (KeyError, ValueError):
                    kanalTyp = str(self.determineChannelType(data['modell']).value)

            busklemme = self.pea.getComponent(data['tag'])
            if not busklemme:
                busklemme = Busklemme(
                    tag=data['tag'], 
                    typ=KomponentenTyp.BUSKLEMME, 
                    steckplatz=steckplatz,
                    modell=data['modell'], 
                    kanalTyp=kanalTyp, 
                    kanaele=data['kanaele']
                )
                self.pea.addComponent(busklemme)
            else:
                busklemme.tag = data['tag'] or busklemme.tag
                busklemme.typ = KomponentenTyp.BUSKLEMME
                busklemme.steckplatz = steckplatz or busklemme.steckplatz
                busklemme.kanalTyp = kanalTyp or busklemme.kanalTyp
                busklemme.kanaele = data['kanaele']

    def parseTerminalPlan(self):
        """Klemmenplan der Pea parsen"""
        if 'klemmen' not in self.workbooks:
            return

        ws = self.workbooks['klemmen']['Klemmenplan']
        header = self.getHeaderMap(ws)

        for row in range(2, ws.max_row + 1):
            nummer = self.getCellValue(ws, row, header, 'Nummer (Klemme)')
            # gruppe = self.getCellValue(ws, row, header, 'Gruppe')
            nennspannungEingang = self.getCellValue(ws, row, header, 'Nennspannung (Wert|Einheit|Phase)')
            leiterfarbeEin = self.getCellValue(ws, row, header, 'Leiterfarbe Eingang')
            eingang = self.getCellValue(ws, row, header, 'Eingang (Betriebsmittel / Zugang)')
            leiterfarbeAus = self.getCellValue(ws, row, header, 'Leiterfarbe Ausgang')
            ausgang = self.getCellValue(ws, row, header, 'Ausgang (Betriebsmittel / Abgang)')
            # zielTag = self.getCellValue(ws, row, header, 'Ziel-TAG')
            # bemerkung = self.getCellValue(ws, row, header, 'Bemerkung')

            if not nummer:
                continue

            nummer = str(nummer).strip()
            nennspannungEingang = SpannungsAngabe.fromString(str(nennspannungEingang)) if nennspannungEingang else None

            klemme = Klemme(
                tag=nummer,
                typ=KomponentenTyp.KLEMME,
                nennspannungEingang=nennspannungEingang,
                eingang=eingang,
                ausgang=ausgang,
                leiterfarbeEingang=leiterfarbeEin,
                leiterfarbeAusgang=leiterfarbeAus
            )
            self.pea.addComponent(klemme)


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

    def createComponent(self, tag: str, typ: str, hersteller, geraeteTyp_modell, artikelNr, nennspannungEingang, nennspannungAusgang, nennstrom_leistung, sicherungRef, relaisRef, steckplatz_baureihe, bemerkung) -> Optional[Komponente]:
        """Passende Komponente basierend auf Komponententyp erstellen"""
        # Nennspannungen und ggf. Nennströme parsen
        nennspannungEingang = SpannungsAngabe.fromString(nennspannungEingang) if nennspannungEingang else None
        if nennspannungEingang:
            nennspannungEingang.nennstrom = self.extractRatedCurrentIn(nennstrom_leistung) if nennstrom_leistung else None

        nennspannungAusgang = SpannungsAngabe.fromString(nennspannungAusgang) if nennspannungAusgang else None
        if nennspannungAusgang:
            nennspannungAusgang.nennstrom = self.extractRatedCurrentOut(nennstrom_leistung) if nennstrom_leistung else None

        # Komponententyp mit "typ" oder "tag" bestimmen
        try:
            typ = KomponentenTyp[typ]
        except (KeyError, ValueError):
            typ = self.identifyTypeFromTag(tag)

        # Spezifische Komponente basierend auf Typ erstellen
        if typ == KomponentenTyp.HAUPTSCHALTER:
            return Hauptschalter(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr, 
                nennspannungEingang=nennspannungEingang,
                modell=self.extractModel(geraeteTyp_modell),
                polzahl=self.extractNumberOfPoles(bemerkung),
                schutzart=self.extractIngressProtection(bemerkung))
        elif typ == KomponentenTyp.SCHUTZSCHALTER:
            return Schutzschalter(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                schalterTyp=self.extractDeviceType(geraeteTyp_modell),
                modell=self.extractModel(geraeteTyp_modell), 
                nennspannungEingang=nennspannungEingang, 
                polzahl=self.extractNumberOfPoles(bemerkung)
            )
        elif typ == KomponentenTyp.NETZTEIL:
            return Netzteil(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                nennspannungEingang=nennspannungEingang, 
                nennspannungAusgang=nennspannungAusgang
            )
        elif typ == KomponentenTyp.BUSKOPPLER:
            return Buskoppler(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                modell=self.extractModel(geraeteTyp_modell), 
                nennspannungEingang=nennspannungEingang, 
                nennspannungAusgang=nennspannungAusgang, 
                ueberlaststrom=self.extractOverloadCurrent(bemerkung),
                einschaltstrom=self.extractInrushCurrent(bemerkung)
            )
        elif typ == KomponentenTyp.BUSKLEMME:
            return Busklemme(
                tag=tag,
                typ=typ,
                hersteller=hersteller,
                modell=self.extractModel(geraeteTyp_modell),
                nennspannungEingang=nennspannungEingang,
                steckplatz=self.extractNumber(steckplatz_baureihe),
                kanalTyp=self.determineChannelType(bemerkung)
            )
        elif typ == KomponentenTyp.SICHERUNG:
            return Sicherung(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr, 
                relais=relaisRef, 
                ziel=self.extractDestinationOfFuse(bemerkung),
                nennspannungEingang=nennspannungEingang
            )
        elif typ == KomponentenTyp.RELAIS:
            return Relais(
                tag=tag,  
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                nennspannungEingang=nennspannungEingang, 
                sicherung=sicherungRef, 
                ziel=self.extractDestinationOfRelay(bemerkung),
                funktion=bemerkung
            )
        elif typ == KomponentenTyp.FELDGERAET:
            return Feldgeraet(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                geraeteTyp=self.extractDeviceType(geraeteTyp_modell),
                modell=self.extractModel(geraeteTyp_modell),
                funktion=bemerkung,
                nennspannungEingang=nennspannungEingang,          # Hilfsenergie
                stromaufnahme=self.extractRatedCurrentIn(nennstrom_leistung),
                leistung=self.extractPower(nennstrom_leistung),
                sicherung=sicherungRef,
                relais=relaisRef
            )
        else:
            return Komponente(
                tag=tag, 
                typ=typ, 
                hersteller=hersteller, 
                artikelNummer=artikelNr,
                nennspannungEingang=nennspannungEingang
            )

    def identifyTypeFromTag(self, tag: str) -> KomponentenTyp:
        """Typ einer Komponente anhand des TAG-patterns identifizieren"""
        tag = tag.upper()
        if tag.startswith("B-0") and len(tag) <= 4:
            return KomponentenTyp.SCHUTZSCHALTER
        elif tag.startswith("F"):
            return KomponentenTyp.SICHERUNG
        elif tag.startswith("K"):
            return KomponentenTyp.RELAIS
        elif tag.startswith("X"):
            return KomponentenTyp.KLEMME
        elif tag.startswith("BK"):
            return KomponentenTyp.BUSKLEMME
        elif self.pea.name in tag or len(tag) > 6:
            return KomponentenTyp.FELDGERAET
        else:
            return KomponentenTyp.FELDGERAET

    def determineChannelType(self, modell: Optional[str]) -> Optional[KanalTyp]:
        """KanalTyp aus Modellbezeichnung bestimmen"""
        if not modell:
            return None
        modell = str(modell).upper()
        
        if "EL1" in modell or "DI" in modell:
            return KanalTyp.DIGITAL_INPUT
        elif "EL2" in modell or "DO" in modell:
            return KanalTyp.DIGITAL_OUTPUT
        elif "EL3" in modell or "AI" in modell:
            return KanalTyp.ANALOG_INPUT
        elif "EL4" in modell or "AO" in modell:
            return KanalTyp.ANALOG_OUTPUT
        return None

    def extractIngressProtection(self, text: Optional[str]) -> Optional[str]:
        """Schutzart extrahieren (z.B. IP65)"""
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

    def extractNumberOfPoles(self, text: Optional[str]) -> Optional[int]:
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

    def extractDestinationOfFuse(self, text: Optional[str]) -> Optional[str]:
        """Ziel einer Sicherung aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None

        pattern = r'Ziel:\s*([A-Z0-9]+)'
        match = re.search(pattern, str(text), re.IGNORECASE)
        return match.group(1).strip() if match else text.strip()  

    def extractDestinationOfRelay(self, text: Optional[str]) -> Optional[str]:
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
        """Modell einer Komponente aus der Liste aller Komponenten extrahieren"""
        if not text:
            return None
        if "|" in str(text):
            parts = str(text).split("|")
            return parts[1].strip() if len(parts) > 1 else None
        return str(text).strip()

    def extractRatedCurrentIn(self, text: Optional[str]) -> Optional[str]:
        """Eingangsnennstrom einer Komponente aus der Liste aller Komponenten extrahieren"""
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
        """Ausgangsnennstrom einer Komponente aus der Liste aller Komponenten extrahieren"""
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

    # def getSpecificAttributes(self, komponente: Komponente) -> dict:
    #     """Spezifische Attribute je nach Komponententyp holen"""
    #     attributes = {}
        
    #     if isinstance(komponente, Feldgeraet):
    #         attributes['geraeteTyp'] = komponente.geraeteTyp
    #         attributes['modell'] = komponente.modell
    #         attributes['funktion'] = komponente.funktion
    #         attributes['signalart'] = komponente.signalart
    #         attributes['messbereich'] = komponente.messbereich
    #         attributes['prozessdruck'] = komponente.prozessdruck
    #         attributes['prozessanschluss'] = komponente.prozessanschluss
    #         attributes['stromaufnahme'] = komponente.stromaufnahme
    #         attributes['leistung'] = komponente.leistung
    #         attributes['feinsicherung'] = komponente.feinsicherung
    #         attributes['sicherung'] = komponente.sicherung
    #         attributes['relais'] = komponente.relais
    #     elif isinstance(komponente, Hauptschalter):
    #         attributes['modell'] = komponente.modell
    #         attributes['polzahl'] = komponente.polzahl
    #         attributes['schutzart'] = komponente.schutzart
    #     elif isinstance(komponente, Schutzschalter):
    #         attributes['schalterTyp'] = komponente.schalterTyp
    #         attributes['polzahl'] = komponente.polzahl
    #         attributes['modell'] = komponente.modell
    #     elif isinstance(komponente, Netzteil):
    #         attributes['nennspannungAusgang'] = str(komponente.nennspannungAusgang) if komponente.nennspannungAusgang else None
    #     elif isinstance(komponente, Relais):
    #         attributes['funktion'] = komponente.funktion
    #         attributes['sicherung'] = komponente.sicherung
    #         attributes['ziel'] = komponente.ziel
    #     elif isinstance(komponente, Sicherung):
    #         attributes['relais'] = komponente.relais
    #         attributes['ziel'] = komponente.ziel
    #     elif isinstance(komponente, Busklemme):
    #         attributes['modell'] = komponente.modell
    #         attributes['steckplatz'] = komponente.steckplatz
    #         attributes['kanalTyp'] = komponente.kanalTyp.value if komponente.kanalTyp else None
    #         attributes['anzahlKanaele'] = len(komponente.kanaele)
    #         attributes['kanaele'] = [
    #             {
    #                 'bezeichnung': k.bezeichnung,
    #                 'ziel': k.ziel,
    #                 'protokoll': k.protokoll,
    #                 'leiterfarbe': k.leiterfarbe,
    #                 'klemme': k.klemme,
    #                 'funktion': k.funktion
    #             }
    #             for k in komponente.kanaele
    #         ]  
    #     elif isinstance(komponente, Buskoppler):
    #         attributes['modell'] = komponente.modell
    #         attributes['nennspannungAusgang'] = str(komponente.nennspannungAusgang) if komponente.nennspannungAusgang else None
    #         attributes['einschaltstrom'] = komponente.einschaltstrom
    #         attributes['ueberlaststrom'] = komponente.ueberlaststrom
    #     elif isinstance(komponente, Klemme):
    #         attributes['eingang'] = komponente.eingang
    #         attributes['leiterfarbeEingang'] = komponente.leiterfarbeEingang
    #         attributes['ausgang'] = komponente.ausgang
    #         attributes['leiterfarbeAusgang'] = komponente.leiterfarbeAusgang
        
    #     return attributes

    def toDict(self) -> Dict[str, Any]:
        """PEA als Dictionary exportieren"""
        peaData = {
            "name": self.pea.name,
            "url": self.pea.url,
            "namespace": self.pea.ns,
            "instanzen": [i.toDict() for i in self.pea.insts],
            "sensorenAktoren": [s.toDict() for s in self.pea.sensacts],
            "prozeduren": [p.toDict() for p in self.pea.procs],
            "services": [s.toDict() for s in self.pea.servs],
            "hmis": [h.toDict() for h in self.pea.hmis],
            "komponenten": [k.toDict() for k in self.pea.comps]
        }
        return {"Daten": peaData}


    ### Hilfsmethoden für die Versionsverwaltung
    def getFileHash(self, filename: str) -> str:
        """SHA-256 Hash einer Datei zur Verfolgung von Änderungen berechnen"""
        filepath = self.basepath / filename
        if not filepath.exists():
            return ""

        hash = hashlib.sha256()
        with open(filepath, 'rb') as file:
            for chunk in iter(lambda: file.read(4096), b""):
                hash.update(chunk)
        return hash.hexdigest()

    def getChangedFiles(self) -> Dict[str, str]:
        """Dateien zurückgeben, die sich seit dem letzten Lauf geändert haben"""
        changedFiles = {}
        lastHashes = self.metadata.get("pruefcodes", {})

        for key, file in self.excelFiles.items():
            currentHash = self.getFileHash(file)
            if file not in lastHashes or currentHash != lastHashes[file]:
                changedFiles[file] = currentHash
        return changedFiles

    def createVersion(self, releaseType: str = "patch", message: str = ""):
        """Eine Version erstellen, falls Änderungen vorliegen"""
        changedFiles = self.getChangedFiles()

        if not changedFiles:
            print(f"\nKeine Änderungen erkannt. Version {self.metadata.get('version', '1.0.0')} ist aktuell.")
            return

        changes = self.trackChanges()

        if len(self.history["versionen"]) == 0:
            newVersion = self.metadata.get("version", "1.0.0")
        else:
            newVersion = self.createNextVersion(releaseType)

        self.exportData(self.peaDir, newVersion)

        # Versionshistorie aktualisieren
        newRelease = {
            "version": newVersion,
            "aenderungsDatum": date.today().isoformat(),
            "nachricht": message,
            "anzahlKomponenten": len(self.pea.comps),
            "aenderungen": changes,
            "geaenderteDateien": list(changedFiles.keys())
        }
        self.history["versionen"].append(newRelease)

        # Metadaten aktualisieren
        self.metadata.update({
            "name": self.pea.name,
            "version": newVersion,
            "aenderungsDatum": date.today().isoformat(),
            "pruefcodes": {f: self.getFileHash(f) for _, f in self.excelFiles.items()},
            "anzahlVersionen": len(self.history["versionen"])
        })

        self.saveMetadata()
        self.saveHistory()

    def createNextVersion(self, releaseType: str = "patch") -> str:
        """Nächste Versionsnummer anhand der Semantische Versionierung Logik vorschlagen"""
        actual = self.metadata.get("version", "1.0.0")
        major, minor, patch = map(int, actual.split('.'))
        
        if releaseType == "major":          ### Große Umbauten
            return f"{major + 1}.0.0"
        elif releaseType == "minor":            ### Neue Komponenten hinzugefügt/gelöscht
            return f"{major}.{minor + 1}.0"
        elif releaseType == "patch":            ### Kleine Korrekturen
            return f"{major}.{minor}.{patch + 1}"
        else:
            raise ValueError(f"Unbekannter Änderungstyp: {releaseType}")

    def loadMetadata(self) -> dict:
        """Metadata über die aktuelle Version der PEA laden"""
        defaults = {
                "name": "",
                "version": "1.0.0",
                "aenderungsDatum": date.today().isoformat(),
                "anzahlVersionen": 0,
                "pruefcodes": {}
            }

        if not self.metadataFile.exists():
            return defaults
        
        try:
            with open(self.metadataFile, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            print(f"\nWarnung: {self.metadataFile.name} beschädigt. Erstelle neue Metadaten.")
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
            "versionen": [],
        }

    def saveHistory(self):
        """Historie der modularen Anlage speichern"""
        with open(self.historyFile, 'w', encoding='utf-8') as f:
            json.dump(self.history, f, indent=2, ensure_ascii=False, default=str)

    def hasChanges(self) -> bool:
        currentHashes = {f: self.getFileHash(f) for f in self.excelFiles.values()}

        lastHashes = self.metadata.get("pruefcodes", {})
        return currentHashes != lastHashes

    def trackChanges(self):
        """Aktuelle Komponenten mit dem letzten gespeicherten Stand vergleichen"""
        changes = []
        lastVersion = self.metadata.get("version")
        lastFile = self.peaDir / f"pea_v{lastVersion}.json"

        if not lastFile.exists():
            return ["Initialer Import (Keine Änderungen)"]
        try:
            with open(lastFile, 'r', encoding='utf-8') as f:
                oldData = json.load(f)
                # Map: Tag -> Komponenten-Dict erstellen
                oldCompMap = {comp['tag']: comp for comp in oldData.get('Daten', {}).get('komponenten', [])}
        except Exception as e:
            return [f"Fehler beim Laden der letzten Version: {e}"]

        currentTags = set()
        for comp in self.pea.comps:
            tag = comp.tag
            currentTags.add(tag)
            currentDict = comp.toDict()

            if tag not in oldCompMap:
                changes.append(f"NEU: Komponente {tag} ({comp.typ.value})")
            else:       ### Vergleich der Attribute
                oldComp = oldCompMap[tag]
                for key, value in currentDict.items():
                    if key not in oldComp:
                        continue
                    ### Kanaele auf Kanalebene vergleichen
                    if key == "kanaele" and isinstance(value, list) and isinstance(oldComp[key], list):
                        oldChannelMap = {k.get('bezeichnung'): k for k in oldComp[key] if k.get('bezeichnung')}
                        fallBackMap = {i: k for i, k in enumerate(oldComp[key])}
                        currentKeys = set()
                        for idx, kanal in enumerate(value):
                            bez = kanal.get('bezeichnung')
                            currentKey = bez if bez is not None else idx
                            currentKeys.add(currentKey)
                            oldChannel = oldChannelMap.get(bez) if bez is not None else fallBackMap.get(idx)
                            if oldChannel is None:
                                changes.append(f"NEU: {tag} - Kanal '{bez or idx + 1}'")
                                continue
                            for k, val in kanal.items():
                                if k in oldChannel and str(val).strip() != str(oldChannel[k]).strip():
                                    changes.append(f"GEÄNDERT: {tag} - Kanal '{bez or idx + 1}' - {k}: '{oldChannel[k]}' -> '{val}'")

                        for bez in oldChannelMap:
                            if bez not in currentKeys:
                                changes.append(f"GELÖSCHT: {tag} - Kanal '{bez}'")
                        
                    elif str(value).strip() != str(oldComp[key]).strip():
                        changes.append(f"GEÄNDERT: {tag} - {key}: '{oldComp[key]}' -> '{value}'")

        # Gelöschte Komponenten finden
        deletedTags = set(oldCompMap.keys()) - currentTags
        if deletedTags:
            changes.extend([f"GELÖSCHT: Komponente {tag} ({oldCompMap[tag].get('typ', '?')})" for tag in deletedTags])

        return changes

    def exportData(self, destinationDir: Path, version: str):
        """Extrahierte Daten in JSON Format exportieren"""
        jsonPath = destinationDir / f"pea_v{version}.json"
        with open(jsonPath, 'w', encoding='utf-8') as file:
            json.dump(self.toDict(), file, indent=2, ensure_ascii=False, default=str)

    def printVersionHistory(self):
        """Zusammenfassung der Versionshistorie ausgeben"""
        if not self.history["versionen"]:
            print("\nKeine Versionshistorie vorhanden.")
            return

        print(f"\n{'='*LINE_WIDTH}")
        print(f"{'VERSION':<7} | {'DATUM':^10} | {'KOMPONENTE':<10} | {'ÄNDERUNGEN'}")
        print(f"{'-'*LINE_WIDTH}")

        versionen = sorted(self.history["versionen"], key=lambda x: x.get("aenderungsDatum", ""), reverse=True)

        for v in versionen:
            if v is None:
                continue

            datum = v.get("aenderungsDatum", "Unbekannt")            
            version = v.get("version", "?.?.?")
            anzahl = v.get("anzahlKomponenten", 0)
            nachricht = v.get("nachricht", "")
            
            print(f"{version:^7} | {datum:<10} | {anzahl:^10} | {nachricht}")
            
            # Falls spezifische Änderungen gelistet sind, diese eingerückt anzeigen
            aenderungen = v.get("aenderungen")
            if aenderungen:
                for change in v.get("aenderungen", []):
                    print(f"{' ':<35} - {change}")
            else:
                print(f"{' ':<35} - Keine detaillierten Änderungen erkannt.")

        print(f"{'='*LINE_WIDTH}\n")
    
    def getUnit(self, unitNr: int) -> str: 
        """Returns the unit corresponding to the identifier"""
        return UNIT_MAP.get(unitNr, f"Unbekannte Einheit ({unitNr})")

### Hauptmethode
if __name__ == "__main__":
    parser = PeaParser(TESTPATH)
    PEA = parser.parse()
    
    print(f"\n{'='*LINE_WIDTH}")
    print(f"Analyse der PEA: {PEA.name}")
    print(f"{'='*LINE_WIDTH}")

    if parser.hasChanges():
        changes = parser.trackChanges()
        msg = "; ".join(changes)
        
        changeText = "".join(changes)
        if changeText.count("NEU:") > 10 or changeText.count("GELÖSCHT:") > 10:
            releaseType = "major"
        elif "NEU:" in changeText or "GELÖSCHT:" in changeText:
            releaseType = "minor"
        else:
            releaseType = "patch"
            
        parser.createVersion(
            releaseType=releaseType,
            message=f"{msg}" if not parser.history["versionen"] else f"Änderungen in: {', '.join(parser.getChangedFiles().keys())}"
        )
    else:
        print("Keine Änderungen erkannt. Version ist aktuell.")

    parser.printVersionHistory()
    
    