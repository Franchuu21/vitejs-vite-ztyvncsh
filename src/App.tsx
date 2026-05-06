import React, { useState, useEffect, useCallback, useMemo } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell, ReferenceLine } from "recharts";

const INITIAL_COSTS = [{"sku":"347308","producto":"AURICULAR STEREO 3.5mm MAXELL ST2000 VINCHA BLACK","precio_usd":3.4,"iva":0.21,"total_usd":4.12},{"sku":"347807","producto":"AUR.STEREO 3.5MM MAXELL ST2000 VINCHA WHITE","precio_usd":3.4,"iva":0.21,"total_usd":4.12},{"sku":"53030CAQ","producto":"HUAWEI WIFI MESH 3 BLANCO","precio_usd":76.29,"iva":0.105,"total_usd":84.3},{"sku":"55020EES","producto":"RELOJ HUAWEI BAND 10 NEGRO","precio_usd":31.48,"iva":0.105,"total_usd":34.79},{"sku":"55020EWV","producto":"HUAWEY WATCH FIT 4 BLACK","precio_usd":113.23,"iva":0.105,"total_usd":125.12},{"sku":"55020FAA","producto":"RELOJ HUAWEI WATCH FIT 4 PRO NEGRO","precio_usd":164.15,"iva":0.105,"total_usd":181.39},{"sku":"55020FAB","producto":"RELOJ HUAWEI WATCH FIT 4 PRO AZUL","precio_usd":139.37,"iva":0.105,"total_usd":154.0},{"sku":"55020FUF","producto":"RELOJ HUAWEI WATCH GT 6 46mm","precio_usd":173.27,"iva":0.105,"total_usd":191.46},{"sku":"55020FUK","producto":"RELOJ HUAWEI WATCH GT 6 41mm","precio_usd":173.27,"iva":0.105,"total_usd":191.46},{"sku":"55020FAE","producto":"HUAWEY WATCH FIT 4 WHITE","precio_usd":113.23,"iva":0.105,"total_usd":125.12},{"sku":"55020FUC","producto":"RELOJ HUAWEI WATCH BLACK GT 6 PRO","precio_usd":286.54,"iva":0.105,"total_usd":316.63},{"sku":"55020FUA","producto":"RELOJ HUAWEI WATCH BROWN GT 6 PRO","precio_usd":286.54,"iva":0.105,"total_usd":316.63},{"sku":"55020FUB","producto":"RELOJ HUAWEI WATCH TITANIUM GT 6 PRO","precio_usd":352.83,"iva":0.105,"total_usd":389.88},{"sku":"A03CLD","producto":"Auriculares CLD-03","precio_usd":8.18,"iva":0.21,"total_usd":9.9},{"sku":"ACC0003","producto":"Soporte para Auto ACC0003","precio_usd":1.41,"iva":0.21,"total_usd":1.71},{"sku":"ACSO-8024","producto":"SPIGEN FUNDA CORE ARMOR MATTE 16 PRO MAX","precio_usd":25.0,"iva":0.21,"total_usd":30.25},{"sku":"ACSO-8158","producto":"SPIGEN FUNDA CORE ARMOR MATTE 16 PRO","precio_usd":25.0,"iva":0.21,"total_usd":30.25},{"sku":"ACSO-8221","producto":"SPIGEN FUNDA CORE ARRMOR MATTE 16 (dos camaras)","precio_usd":25.0,"iva":0.21,"total_usd":30.25},{"sku":"ACSO-8391","producto":"SPIGEN FUNDA TRANSPARENTE 16 PRO MAX","precio_usd":23.0,"iva":0.21,"total_usd":27.83},{"sku":"ACSO-8393","producto":"SPIGEN FUNDA TRANSPARENTE 16 PRO","precio_usd":23.0,"iva":0.21,"total_usd":27.83},{"sku":"ACSO-8394","producto":"SPIGEN FUNDA CRYSTAL FLEX 16 (dos camaras)","precio_usd":23.0,"iva":0.21,"total_usd":27.83},{"sku":"ADAP-5EN1A","producto":"ADAP MULTI HUB USB 5EN1 USB A USB A","precio_usd":8.75,"iva":0.21,"total_usd":10.59},{"sku":"ADAP-LIGHT35","producto":"ADAPTADOR LIGHTNING A 3.5 MM","precio_usd":2.52,"iva":0.21,"total_usd":3.05},{"sku":"AGLO-7916","producto":"SPIGEN VIDRIO TEMPLADO GLASTR 16 PRO MAX","precio_usd":11.0,"iva":0.21,"total_usd":13.31},{"sku":"APC4003","producto":"SOPORTE PARA CELULAR DE AUTO VOZK CON SOPAPA","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"AULENLP75BL","producto":"LENOVO LP75","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"AUR-BT200CE","producto":"AURICULAR BT VINCHA BT200 FREE SOUND CELESTE","precio_usd":13.3,"iva":0.21,"total_usd":16.09},{"sku":"AUR-BT250BL","producto":"AURICULAR BT VINCHA BT250 NEO X BLANCO","precio_usd":8.75,"iva":0.21,"total_usd":10.59},{"sku":"AUR-BT250NE","producto":"AURICULAR BT VINCHA BT250 NEO X NEGRO","precio_usd":8.75,"iva":0.21,"total_usd":10.59},{"sku":"AUR-BT300VI","producto":"AURICULAR BT VINCHA BT300 CHILL OUT","precio_usd":15.05,"iva":0.21,"total_usd":18.21},{"sku":"AUR-BT350NE","producto":"AURICULAR BT VINCHA BT350 NEGRO","precio_usd":12.25,"iva":0.21,"total_usd":14.82},{"sku":"AUR-BT400NE","producto":"AURICULAR BT VINCHA BT400 HERO BEATS NEGRO","precio_usd":8.42,"iva":0.21,"total_usd":10.19},{"sku":"AUR-BT400BL","producto":"AURICULAR BT VINCHA BT400 HERO BEATS BLANCO","precio_usd":8.42,"iva":0.21,"total_usd":10.19},{"sku":"AUR-BT400GR","producto":"AURICULAR BT VINCHA BT400 HERO BEATS GRIS","precio_usd":8.42,"iva":0.21,"total_usd":10.19},{"sku":"AUR-BT400AZ","producto":"AURICULAR BT VINCHA BT400 HERO BEATS AZUL","precio_usd":8.42,"iva":0.21,"total_usd":10.19},{"sku":"AUR-BT800NE","producto":"AURICULAR BT VINCHA BT 800 ANC NEGRO","precio_usd":21.7,"iva":0.21,"total_usd":26.26},{"sku":"AUR-BT881NE","producto":"AURICULAR BT VINCHA S600 NEGRO","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"AUR-BT881BL","producto":"AURICULAR BT VINCHA S600 BLANCO","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"AUR-BTBT200BL","producto":"AURICULAR BT VINCHA BT200 FREE SOUND BLANCO","precio_usd":13.3,"iva":0.21,"total_usd":16.09},{"sku":"AUR-BTCATNE","producto":"AURICULAR BT VINCHA PARTY CAT LED  NEGRO","precio_usd":13.3,"iva":0.21,"total_usd":16.09},{"sku":"AUR-KIDSBL","producto":"AURICULAR BT VINCHA BT KIDS BLANCO","precio_usd":6.83,"iva":0.21,"total_usd":8.26},{"sku":"AUR-KIDSNE","producto":"AURICULAR BT VINCHA BT KIDS BLANCO","precio_usd":6.83,"iva":0.21,"total_usd":8.26},{"sku":"AUR-KIDSRS","producto":"AURICULAR BT VINCHA BT KIDS BLANCO","precio_usd":6.83,"iva":0.21,"total_usd":8.26},{"sku":"AUR-L600NE","producto":"Auricular vincha con cable L600 SONIC SHOCK","precio_usd":6.64,"iva":0.21,"total_usd":8.03},{"sku":"AUR-L600BL","producto":"Auricular vincha con cable L600 SONIC SHOCK","precio_usd":6.64,"iva":0.21,"total_usd":8.03},{"sku":"AUR-SAM-AKG","producto":"AURICULAR SAMSUNG SPORT PACE HD STEREO HEADSET","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"AUR-TWS1000BL","producto":"M.LIBRES BT TWS 1000 BLANCO SOUL","precio_usd":5.35,"iva":0.21,"total_usd":6.47},{"sku":"AUR-TWS100NE","producto":"M.LIBRES BT TWS SOUL 100 NEGRO","precio_usd":6.3,"iva":0.21,"total_usd":7.62},{"sku":"AUR-TWS1100BL","producto":"Manos Libres BT Soul TWS1100 BLANCO","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"AUR-TWS1100NE","producto":"Manos Libres BT Soul TWS1100 NEGRO","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"AUR-TWS1400NE","producto":"M.LIBRES BT TWS 1400 ANC+ENC IN-EAR NEGR","precio_usd":14.35,"iva":0.21,"total_usd":17.36},{"sku":"AUR-TWS400BL","producto":"M.LIBRES BT SOUL TWS 400 BLANCO","precio_usd":16.45,"iva":0.21,"total_usd":19.9},{"sku":"AUR-TWS600NE","producto":"M. libres BT soul TWS 600 NEGRO","precio_usd":6.77,"iva":0.21,"total_usd":8.19},{"sku":"AUR-TWS800BL","producto":"M.LIBRES BT SOUL TWS 800 BLANCO","precio_usd":16.1,"iva":0.21,"total_usd":19.48},{"sku":"AUR-TWSA250NE","producto":"M.LIBRES BT TWS SPORT A250 AIR CONDUC.NEGRO","precio_usd":13.65,"iva":0.21,"total_usd":16.52},{"sku":"AUR-TWSS100NE","producto":"M.LIBRES  BT TWS SPORT S100 IN EAR NEGRO","precio_usd":19.25,"iva":0.21,"total_usd":23.29},{"sku":"BASE-Q100BL","producto":"CARG.INALAMBRICO MULTI 10W C/LAMP LED BLANCO","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"BASE-Q100NE","producto":"CARG.INALAMBRICO MULTI 10W C/LAMP LED NEGRO","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"BCI-S100BL","producto":"CARG. INALAMBRICO S100 STAND PLEGABLE 15W BL","precio_usd":6.65,"iva":0.21,"total_usd":8.05},{"sku":"BCI-S100NE","producto":"CARG. INALAMBRICO S100 STAND PLEGABLE 15W N","precio_usd":8.75,"iva":0.21,"total_usd":10.59},{"sku":"BCI-S200BL","producto":"LAMPARA 5EN1 S200 + PARLANTE + CARG. INALAMB 15","precio_usd":15.8,"iva":0.21,"total_usd":19.11},{"sku":"BCI-S300BL","producto":"CARG.INALAMBRICO S300 3EN1 MAGNETICO FC 22","precio_usd":19.6,"iva":0.21,"total_usd":23.72},{"sku":"BCI-S50BL","producto":"CARG.INALAMBRICO S50 LED LIGHT FC 15W","precio_usd":6.65,"iva":0.21,"total_usd":8.05},{"sku":"BHR07PYGL","producto":"SMARTBAND XIAOMI MI BAND 10 MIDNIGHT BLACK","precio_usd":34.0,"iva":0.105,"total_usd":37.57},{"sku":"BHR8345GL","producto":"XIAOMI MI BAND 9 MYSTIC ROSE","precio_usd":35.5,"iva":0.105,"total_usd":39.23},{"sku":"BHR8346GL","producto":"XIAOMI MI BAND 9 ARCTIC BLUE","precio_usd":35.5,"iva":0.105,"total_usd":39.23},{"sku":"BHR8710GL","producto":"Xiaomi Smart Band 9 Pro Obsidian Black","precio_usd":73.2,"iva":0.105,"total_usd":80.89},{"sku":"BHR8715GL","producto":"Xiaomi Smart Band 9 Pro Silver","precio_usd":64.9,"iva":0.105,"total_usd":71.71},{"sku":"BHR9441GL","producto":"SMARTBAND XIAOMI BAND 9 ACTIVE BEIGE BLANCO","precio_usd":20.5,"iva":0.105,"total_usd":22.65},{"sku":"BHR9444GL","producto":"SMARTBAND XIAOMI BAND 9 ACTIVE BEIGE BLANCO","precio_usd":20.9,"iva":0.105,"total_usd":23.09},{"sku":"SWXIAWCHS4BL","producto":"Xiaomi Watch S4 Black","precio_usd":112.9,"iva":0.105,"total_usd":124.75},{"sku":"C2MAAA","producto":"Cable USB a Lightning 2M","precio_usd":1.02,"iva":0.21,"total_usd":1.23},{"sku":"CA-FM100","producto":"CARGADOR DE AUTO FM100 FM/TF/MANOS LIBRE","precio_usd":3.85,"iva":0.105,"total_usd":4.25},{"sku":"CA35W","producto":"CARGADOR  APPLE 35W DOBLE PUERTO TYPE C","precio_usd":3.67,"iva":0.21,"total_usd":4.44},{"sku":"CACLDTC","producto":"Adaptador Auto 38w CLD","precio_usd":3.3,"iva":0.21,"total_usd":3.99},{"sku":"CAPIBARA","producto":"CAPIBARA","precio_usd":9.02,"iva":0.21,"total_usd":10.92},{"sku":"CAQ-USBDUALL","producto":"Cargador de Auto Share Dual 2.4A Lightning","precio_usd":3.36,"iva":0.21,"total_usd":4.07},{"sku":"CAQ-USBDUALPL","producto":"Cargador de Auto USB+PD Fast Charge Lightning","precio_usd":2.82,"iva":0.21,"total_usd":3.41},{"sku":"CAW-CABLE","producto":"Cable APPLE Watch USB","precio_usd":2.51,"iva":0.21,"total_usd":3.04},{"sku":"CCLAAA","producto":"Cable USB C a Lightning 1M","precio_usd":1.27,"iva":0.21,"total_usd":1.54},{"sku":"CCLAAA2","producto":"Cable USB C a Lightning 2M","precio_usd":1.36,"iva":0.21,"total_usd":1.64},{"sku":"CIP-WHITE","producto":"CARGADOR INALAMBRICO PLACA DOBLE","precio_usd":10.2,"iva":0.21,"total_usd":12.34},{"sku":"CIS-BL","producto":"CARGADOR INALAMBRICO STAND DOBLE  BLANCO","precio_usd":9.31,"iva":0.21,"total_usd":11.26},{"sku":"CIS-NG","producto":"CARGADOR INALAMBRICO STAND DOBLE  NEGRO","precio_usd":9.31,"iva":0.21,"total_usd":11.26},{"sku":"CLD-CABLE","producto":"Cable CLD  Watch Tipo C","precio_usd":2.14,"iva":0.21,"total_usd":2.59},{"sku":"CM","producto":"magsafe charger","precio_usd":4.4,"iva":0.21,"total_usd":5.32},{"sku":"CM-CLD-CARG","producto":"CARGADOR MAGNETICO CLD 15W","precio_usd":3.39,"iva":0.21,"total_usd":4.1},{"sku":"CNCC","producto":"CABLE CLD NYLON CHARGE TIPO C A TIPO C","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"CNCC2","producto":"CABLE CLD NYLON CHARGE TIPO C A TIPO C 2M","precio_usd":1.24,"iva":0.21,"total_usd":1.5},{"sku":"CNCC2B","producto":"Cables CLD de 2mt BLANCO","precio_usd":1.24,"iva":0.21,"total_usd":1.5},{"sku":"CP-CARPLAY","producto":"CARPLAY","precio_usd":29.33,"iva":0.21,"total_usd":35.49},{"sku":"CP-CARPLAY CLD","producto":"CP-CARPLAY CLD","precio_usd":28.21,"iva":0.21,"total_usd":34.13},{"sku":"CS25-CBL","producto":"Cargador Samsung 25w + Cable","precio_usd":3.73,"iva":0.21,"total_usd":4.51},{"sku":"CS25N","producto":"Adaptador 25w Samsung Travel Negro","precio_usd":2.71,"iva":0.21,"total_usd":3.28},{"sku":"CS25W","producto":"Adaptador 25w Samsung Travel Blanco","precio_usd":2.71,"iva":0.21,"total_usd":3.28},{"sku":"CTC","producto":"Cable USB C a USB C 1M","precio_usd":1.8,"iva":0.21,"total_usd":2.18},{"sku":"CTCHDMI","producto":"Cable USB C a HDMI","precio_usd":3.3,"iva":0.21,"total_usd":3.99},{"sku":"CVJ-PD20W","producto":"CARG.VIAJERO PD QC 20W S/ CABLE BLANCO","precio_usd":3.15,"iva":0.21,"total_usd":3.81},{"sku":"CVJ-PD20WL","producto":"CARG.VIAJERO PD QC 20W CABLE TYPE-C A LIGH","precio_usd":4.27,"iva":0.21,"total_usd":5.17},{"sku":"CVJ-PD20WT","producto":"CARG.VIAJERO PD QC 20W CABLE TYPE-C A TYPE","precio_usd":4.03,"iva":0.21,"total_usd":4.88},{"sku":"CVJ-PDQC","producto":"CARG. VIAJERO PD+USB QC SIN CABLE BLANCO","precio_usd":4.69,"iva":0.21,"total_usd":5.67},{"sku":"CVJ-XUSB1","producto":"CARG.VIAJERO USB 2.4A S/CABLE BLANCO","precio_usd":1.3,"iva":0.21,"total_usd":1.57},{"sku":"CVJ-XUSB1T","producto":"CARG.VIAJERO USB 2.4A TYPE-C BLANCO","precio_usd":1.82,"iva":0.21,"total_usd":2.2},{"sku":"CVQ-CUSB","producto":"CARG. VIAJERO CLASSIC USB X1 S/CABLE BLANCO","precio_usd":1.3,"iva":0.21,"total_usd":1.57},{"sku":"CVQ-CUSBL","producto":"CVQ-CUSBL","precio_usd":1.65,"iva":0.21,"total_usd":2.0},{"sku":"CVQ-PD20W","producto":"CARG.VIAJERO FAST CHARGE PD 20W S /  CABLE BL","precio_usd":3.15,"iva":0.21,"total_usd":3.81},{"sku":"CVQ-PD20WL","producto":"CARG.VIAJERO FAST CHARGE PD 20W LIGHTNING","precio_usd":4.87,"iva":0.21,"total_usd":5.89},{"sku":"CVQ-PD20WT","producto":"CARG.VIAJERO FAST CHARGE PD 20W TYPE-C BLA","precio_usd":4.37,"iva":0.21,"total_usd":5.29},{"sku":"CVQ-PDLIFC","producto":"CARGADOR VIAJERO FAST CHARGUE USB. PD LIGHTNING","precio_usd":7.0,"iva":0.21,"total_usd":8.47},{"sku":"CVQ-USBPD45WT","producto":"CARG.VIAJERO FAST CHARGE USB+PD 45W TYPE","precio_usd":11.03,"iva":0.21,"total_usd":13.35},{"sku":"CVQ-USBPD65","producto":"CARG.VIAJERO FAST CHARGE USB+PD 65W S/CABL","precio_usd":16.45,"iva":0.21,"total_usd":19.9},{"sku":"CVQ-USBPD65T","producto":"CARG.VIAJERO FAST CHARGE USB+PD 65W TYPE","precio_usd":17.15,"iva":0.21,"total_usd":20.75},{"sku":"CVQ-X2PD35","producto":"CARG.VIAJERO FAST CHARGE PD 35W S/CABLE BL","precio_usd":5.6,"iva":0.21,"total_usd":6.78},{"sku":"CVQ-X2PD35L","producto":"CARG.VIAJERO FAST CHARGE PD 35W LIGHTING","precio_usd":7.0,"iva":0.21,"total_usd":8.47},{"sku":"CVQ-XUSB2M","producto":"CARG. VIAJERO DUO CHRGE X2 2.4A MICRO USB","precio_usd":3.15,"iva":0.21,"total_usd":3.81},{"sku":"CW02","producto":"Cargador CLD 2.4A/5V 2USB con Cable Lightning","precio_usd":1.98,"iva":0.21,"total_usd":2.39},{"sku":"CW04","producto":"Cargador  CLD 2 USB 25W","precio_usd":2.93,"iva":0.21,"total_usd":3.55},{"sku":"CW05","producto":"Cargador CLD 18W 1USB con cable Tipo C","precio_usd":1.98,"iva":0.21,"total_usd":2.39},{"sku":"CW06","producto":"Cargador CLD Type C 20W","precio_usd":2.14,"iva":0.21,"total_usd":2.59},{"sku":"DOLY-105-129","producto":"CARGADOR MAGSAFE  DE IPHONE","precio_usd":3.33,"iva":0.21,"total_usd":4.03},{"sku":"EC","producto":"ESTABILIZADOR DE CAMARA","precio_usd":10.5,"iva":0.21,"total_usd":12.71},{"sku":"EST-POR-CLD","producto":"TRIPODE ESTABILIZADOR CLD","precio_usd":12.0,"iva":0.21,"total_usd":14.52},{"sku":"FLAI","producto":"FUNDA LABIAL IPHONE","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"FLAI11-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI11-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI12-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI13P-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI13P-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI13PM-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI14-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI14-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI14P-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI14PM-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI15-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI15P-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI15PM-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI15PM-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI16-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI16PM-NEGRA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLAI16PM-ROSA","producto":"FUNDA LABIAL IPHONE","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FLI11","producto":"funda luminosa  iphone 11","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FLI13P","producto":"funda luminosa  iphone 12","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FLI13PM","producto":"funda luminosa  iphone 13","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FLI14P","producto":"funda luminosa  iphone 14","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FLI14PM","producto":"funda luminosa  iphone 15","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI11-BN","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI11PM-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI13/14-BR","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI13P-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI13PM-BR","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI14P-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI14PM-BN","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI14PM-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI15-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI15PL-BN","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI15PL-BR","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI15PL-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FMSI15PM-N","producto":"Funda Matte Silicom Iphone 11 Blanco / Negro","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"FNS-13-NEONE","producto":"Funda notebook Noplex Negro","precio_usd":5.0,"iva":0.21,"total_usd":6.05},{"sku":"FNS-C13NE","producto":"FUNDA NOTEBOOK CORDURA 13\" NEGRO","precio_usd":4.06,"iva":0.21,"total_usd":4.91},{"sku":"FRTA02S","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA03","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA03C","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA04E","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA04S","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA05S","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA13","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA224G","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA225G","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA24","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA33","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA34","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA53","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTA54","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS20","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS22P","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS22U","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS23","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS23FE","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS23P","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS24","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FRTS24P","producto":"Funda rigida transparente Samsung","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"FTCA8","producto":"Funda Tablet transparente A8","precio_usd":0.84,"iva":0.21,"total_usd":1.02},{"sku":"FTCA8-NG","producto":"Funda Tablet transparente A8 NEGRO","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"FTCA8-BL","producto":"Funda Tablet transparente A8 NEGRO","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"FTCA8-LILA","producto":"Funda Tablet transparente A8 NEGRO","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"FTCA8-VDA","producto":"Funda Tablet transparente A8 NEGRO","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"GAME-KIT4E1","producto":"COMBO GAMER SOUL TECLADO MOUSE AURICULAAR M","precio_usd":17.6,"iva":0.105,"total_usd":19.45},{"sku":"GAME-XH100","producto":"AURICULAR GAMER SOUL RGB CRUSH 3.5 PC / PS4","precio_usd":15.75,"iva":0.21,"total_usd":19.06},{"sku":"GAME-XK800","producto":"TECLADO GAMER SOUL USB MECANICO RGB","precio_usd":25.0,"iva":0.105,"total_usd":27.62},{"sku":"GAME-XK900","producto":"TECLADO MECANICO GAMER USB XK900 80% RBG","precio_usd":21.0,"iva":0.105,"total_usd":23.21},{"sku":"GAME-XM500","producto":"MOUSE GAMER SOUL USB RGB 3200 DPI","precio_usd":4.55,"iva":0.21,"total_usd":5.51},{"sku":"GAME-XMIC400","producto":"MIC GAMER SOUL CONDENSER LIVE XMIC 400 RGB","precio_usd":31.5,"iva":0.21,"total_usd":38.12},{"sku":"GAME-XMIC450","producto":"MIC GAMER SOUL CONDEN.XMIC450 RGB C/SOPO","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"GAME-XW100","producto":"Webcam Gamer Soul Hd 1280x720  1MB NEGRO","precio_usd":12.43,"iva":0.21,"total_usd":15.04},{"sku":"HCH","producto":"HUMIDIFICADOR CHIMENEA","precio_usd":16.93,"iva":0.21,"total_usd":20.48},{"sku":"HDMI-P01","producto":"Cable HDMI high speed hdtv pvc cable 1.5m","precio_usd":1.4,"iva":0.21,"total_usd":1.69},{"sku":"HL-3900","producto":"Soporte para Auto HL-3900","precio_usd":1.41,"iva":0.21,"total_usd":1.71},{"sku":"K336","producto":"HOLDER ASIENTO DE AUTO","precio_usd":1.28,"iva":0.21,"total_usd":1.55},{"sku":"holder-k007","producto":"HOLDER K007","precio_usd":5.05,"iva":0.21,"total_usd":6.12},{"sku":"INTNAXCARAB19BL","producto":"Adaptador inalambrico carplay/android","precio_usd":14.9,"iva":0.105,"total_usd":16.46},{"sku":"JACKAAA","producto":"JACK ADAPTER AAA","precio_usd":1.3,"iva":0.21,"total_usd":1.57},{"sku":"JACKCAAA","producto":"JACK ADAPTER AAA","precio_usd":1.7,"iva":0.21,"total_usd":2.06},{"sku":"JOY-P500","producto":"JOYSTICK BT LED SOUL P500 TRANSP.","precio_usd":18.2,"iva":0.21,"total_usd":22.02},{"sku":"JOY-P600","producto":"JOYSTICK BT LED SOUL P600 NEGRO","precio_usd":18.2,"iva":0.21,"total_usd":22.02},{"sku":"K319-HOLDER","producto":"Car Mobile Bracket k319","precio_usd":1.64,"iva":0.21,"total_usd":1.98},{"sku":"K332-HOLDER","producto":"K332-HOLDER","precio_usd":1.64,"iva":0.21,"total_usd":1.98},{"sku":"K531-HOLDER","producto":"K531-HOLDER","precio_usd":1.3,"iva":0.21,"total_usd":1.57},{"sku":"K558-HOLDER","producto":"Soporte Holder K558","precio_usd":1.65,"iva":0.21,"total_usd":2.0},{"sku":"KAR-MAS-CAP-COL","producto":"KARSELL MASCARILLA CAPILAR CON COLAGENO","precio_usd":9.14,"iva":0.21,"total_usd":11.06},{"sku":"KT-VMS","producto":"KIT VIDEO MAKING STREAMING TRIPODE LUZ LED  MICROFONO AY-49KA","precio_usd":6.03,"iva":0.21,"total_usd":7.3},{"sku":"LCLD","producto":"LOCALIZADOR CLD","precio_usd":5.93,"iva":0.21,"total_usd":7.17},{"sku":"LLA","producto":"LLA  LAMPARA LUZ AMBIENTE  ATARDECER","precio_usd":2.54,"iva":0.21,"total_usd":3.07},{"sku":"LS25BG400ELXZB","producto":"MONITOR ODYSSEY G4 C40B 25 IMP","precio_usd":166.46,"iva":0.21,"total_usd":201.42},{"sku":"lubalulu","producto":"PELUCHES","precio_usd":5.11,"iva":0.21,"total_usd":6.18},{"sku":"LZ-OPT-UNI","producto":"LAPIZ OPTICO UNIVERSAL PARA TABLET Y CELULAR DISEÑO DIBUJO","precio_usd":4.06,"iva":0.21,"total_usd":4.91},{"sku":"MGCTI16","producto":"Magsafe Case Transparente Iphone 16","precio_usd":1.02,"iva":0.21,"total_usd":1.23},{"sku":"MGCTI16PL","producto":"Magsafe Case Transparente Iphone 16 PLUS","precio_usd":1.02,"iva":0.21,"total_usd":1.23},{"sku":"MGCTI16PM","producto":"Magsafe Case Transparente Iphone 16 PROMAX","precio_usd":1.02,"iva":0.21,"total_usd":1.23},{"sku":"MGCTI16PR","producto":"Magsafe Case Transparente Iphone 16 PRO","precio_usd":1.02,"iva":0.21,"total_usd":1.23},{"sku":"MGCTI17","producto":"Funda Magnetica iPhone 17","precio_usd":1.3,"iva":0.21,"total_usd":1.57},{"sku":"MGCTIXR","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI12P","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI12PM","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI13PM","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI14P","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI15P","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI17A","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI17P","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MGCTI17PM","producto":"Magsafe Case Transparente Iphone XR","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MIC-C1L","producto":"MICROFONO CORBATERO INALAMBRICO X1MIC LIG","precio_usd":3.3,"iva":0.21,"total_usd":3.99},{"sku":"MIC-C1T","producto":"MICROFONO CORBATERO INALAMBRICO X1MIC TYP","precio_usd":5.07,"iva":0.21,"total_usd":6.13},{"sku":"MIC-C2L","producto":"MICROFONO CORBATERO INALAMBRICO X 2MIC LIG","precio_usd":7.35,"iva":0.21,"total_usd":8.89},{"sku":"MIC-C2T","producto":"MICROFONO CORBATERO INALAMBRICO X 2MIC TYP","precio_usd":7.35,"iva":0.21,"total_usd":8.89},{"sku":"MIC-CDUAL","producto":"MICROFONO CORBATERO INALAMBRICO DUAL","precio_usd":12.62,"iva":0.21,"total_usd":15.27},{"sku":"MIC4001","producto":"MICROFONO VOZK K9 TIPO C 1 MICROFONO","precio_usd":5.69,"iva":0.21,"total_usd":6.89},{"sku":"MIC4001-2","producto":"MICROFONO VOZK K9 TIPO C 2 MICROFONOS","precio_usd":8.46,"iva":0.21,"total_usd":10.24},{"sku":"MLS-S389BL","producto":"M.L.STEREO S89 3.5 MM C/ CORTE BLANCO","precio_usd":1.89,"iva":0.21,"total_usd":2.29},{"sku":"MLS-S389TBL","producto":"MANOS LIBRES STEREO S389 TYPE-C CON CORTE BLANCO","precio_usd":2.87,"iva":0.21,"total_usd":3.47},{"sku":"MLS-S389TNE","producto":"AURICULARE S389 TNE","precio_usd":2.87,"iva":0.21,"total_usd":3.47},{"sku":"MLS-S589BL","producto":"M.L.STEREO S589 3.5 C/CORTE BLANCO","precio_usd":1.41,"iva":0.21,"total_usd":1.71},{"sku":"MLS-S589IBL","producto":"MANOS LIBRES STEREO S589LIGHTNING CON CORTE BLANCO","precio_usd":4.2,"iva":0.21,"total_usd":5.08},{"sku":"MLS-S89NE","producto":"M.L.STEREO S89 3.5 MM C/ CORTE NEGRO","precio_usd":1.05,"iva":0.21,"total_usd":1.27},{"sku":"MN-PYT-SMT","producto":"MINI PROYECTOR SMART HY300 PORTATIL WIFI ANDROID","precio_usd":62.06,"iva":0.21,"total_usd":75.09},{"sku":"MOC-S01NE","producto":"MOCHILA SOUL S01 NOTEBOOK 15.6¨ NEGRO","precio_usd":6.6,"iva":0.21,"total_usd":7.99},{"sku":"NOAX-PTZ-A6","producto":"CAMARAS PTZ A6","precio_usd":7.02,"iva":0.21,"total_usd":8.5},{"sku":"NOAX-PTZ-A7","producto":"CAMARAS PTZ A7","precio_usd":9.01,"iva":0.21,"total_usd":10.9},{"sku":"PBS-MAG01","producto":"Carg. Mahnetico Inalambrico QI Soul Blanco","precio_usd":6.0,"iva":0.21,"total_usd":7.26},{"sku":"PBS-PB05BL","producto":"Pbank Soul i5 10.000MAH 2 salidas USB Banco","precio_usd":11.55,"iva":0.21,"total_usd":13.98},{"sku":"PBS-PB05NE","producto":"PBANK SOUL I5 10.000MAH 2 SALIDAS USB NEGRO","precio_usd":11.55,"iva":0.21,"total_usd":13.98},{"sku":"PBS-PD03BL","producto":"PBANK Soul M3 10.000mah PD 22.5W Fast Char BLANCO","precio_usd":15.4,"iva":0.21,"total_usd":18.63},{"sku":"PBS-QI1OGR","producto":"PBANK+CARGA Inalambrica 10.000 mAh GRIS","precio_usd":19.25,"iva":0.21,"total_usd":23.29},{"sku":"PBS-QI1ONE","producto":"PBANK+CARGA Inalambrica 10.000 mAh Negro","precio_usd":19.25,"iva":0.21,"total_usd":23.29},{"sku":"PBS-QI5AMPD20W","producto":"PBANK CLASSIS 100 INAMAL+MAGNETIC 500 MAH","precio_usd":14.7,"iva":0.21,"total_usd":17.79},{"sku":"PBS-QI5AMPD22W","producto":"PBANK CLASSIS 200 INAMAL+MAGNETIC 500 MAH","precio_usd":15.05,"iva":0.21,"total_usd":18.21},{"sku":"PBS-QL1000BL","producto":"POWER BANK SOUL 10.000MAH LIGHT + TYPE C C/ DISPLAY","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"PBS-QL10000NE","producto":"POWER BANK SOUL 10.000MAH LIGHT + TYPE C C/ DISPLAY","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"PBS-QL6000NE","producto":"Pbank soul 6.000 MAH ligth+type-c c/display","precio_usd":9.1,"iva":0.21,"total_usd":11.01},{"sku":"PBS-QL6000BL","producto":"Pbank soul 6.000 MAH ligth+type-c c/display","precio_usd":9.1,"iva":0.21,"total_usd":11.01},{"sku":"PBS-VL10000BL","producto":"Power Bank Soul 10.000mah BLANCO CON VISOR","precio_usd":15.4,"iva":0.21,"total_usd":18.63},{"sku":"PCLD-10AN","producto":"POWERBANK CLD 10.000 MHA 22.5W NEGRO","precio_usd":8.6,"iva":0.21,"total_usd":10.41},{"sku":"peluche-gato-negro","producto":"Peluche Gatito Almohada","precio_usd":4.19,"iva":0.21,"total_usd":5.07},{"sku":"PER-OC100NE","producto":"KIT TECLADO MOUSE INALAMBRICO SOUL OFFICE C100","precio_usd":8.05,"iva":0.21,"total_usd":9.74},{"sku":"PER-OCW150NE","producto":"KIT TECLADO MOUSE USB SOUL OFFICE W150 NEGRO","precio_usd":5.95,"iva":0.21,"total_usd":7.2},{"sku":"PER-OK100NE","producto":"TECLADO USB SOUL OFFICE K100 NEGRO","precio_usd":3.85,"iva":0.105,"total_usd":4.25},{"sku":"PER-OM100NE","producto":"MOUSE USB SOUL OFFICE M100 NEGRO","precio_usd":1.75,"iva":0.21,"total_usd":2.12},{"sku":"PER-OMW200NE","producto":"MOUSE INALAMBRICO SOUL OFFICE M100 NEGRO","precio_usd":3.5,"iva":0.21,"total_usd":4.24},{"sku":"PER-OP100","producto":"PARLANTE USB OFFICE NEGRO/ROJO","precio_usd":6.08,"iva":0.21,"total_usd":7.36},{"sku":"PER-OW100NE","producto":"TECLADO INALAMBRICO SOUL OFFICE W100 NEGRO","precio_usd":7.0,"iva":0.21,"total_usd":8.47},{"sku":"PFMIXR","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12-AM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12-VE","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12P","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12PM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI12PM-BL","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI13P","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI13PM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI13PM-AM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI13PM-RA","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI13PM-VE","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI14","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI14-PL","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI14P","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI14PM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI15-BL","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI15-PL","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI15P","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI15P-PL","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PFMI15PM","producto":"Funda Puffer \"The North Face\" marca","precio_usd":1.47,"iva":0.21,"total_usd":1.77},{"sku":"PG","producto":"PARLANTE G CON CARGA INALAMBRICA","precio_usd":5.36,"iva":0.21,"total_usd":6.48},{"sku":"PLT-I30BL","producto":"Parlante Soul bt tws karaoke i30 BLANCO","precio_usd":21.7,"iva":0.21,"total_usd":26.26},{"sku":"PLT-I30NE","producto":"Parlante Soul bt tws karaoke i30 NEGRO","precio_usd":21.7,"iva":0.21,"total_usd":26.26},{"sku":"PLT-I30RS","producto":"Parlante Soul bt tws karaoke i30 ROSA","precio_usd":21.7,"iva":0.21,"total_usd":26.26},{"sku":"PLT-I40BL","producto":"PARLANTE SOUL BT TWS KARAOKE I40 BLANCO","precio_usd":20.88,"iva":0.21,"total_usd":25.26},{"sku":"PLT-I40RS","producto":"Parlante Soul bt tws karaoke i40 rosa","precio_usd":30.1,"iva":0.21,"total_usd":36.42},{"sku":"PLT-XK100CA","producto":"PARLANTE SOUL BT XK100 12W CAMO","precio_usd":21.7,"iva":0.21,"total_usd":26.26},{"sku":"PLT-XK100NE","producto":"PARLANTE SOUL BT XK100 12W NEGRO","precio_usd":17.5,"iva":0.21,"total_usd":21.18},{"sku":"PLT-XK200AZ","producto":"PARLANTE SOUL BT XK200 5W AZUL","precio_usd":9.78,"iva":0.21,"total_usd":11.83},{"sku":"PLT-XK200NE","producto":"PARLANTE SOUL BT XK200 5W NEGRO","precio_usd":9.78,"iva":0.21,"total_usd":11.83},{"sku":"PLT-XK50GR","producto":"PARLANTE SOUL BT XK50 8W GRIS","precio_usd":15.75,"iva":0.21,"total_usd":19.06},{"sku":"PLT-XK50NE","producto":"PARLANTE SOUL BT XK50 8W NEGRO","precio_usd":15.75,"iva":0.21,"total_usd":19.06},{"sku":"PLT-XL100","producto":"PARLANTE SOUL BT XL100 FULL COLOR 20W 8\"","precio_usd":39.49,"iva":0.21,"total_usd":47.78},{"sku":"PLT-XL550","producto":"PARLANTE SOUL BT XL550 EVO SOUND  40\" 6.5","precio_usd":55.65,"iva":0.21,"total_usd":67.34},{"sku":"PLT-XS100AZ","producto":"PARLANTE SOUL BT XS100 TRAVEL RIFF AZUL","precio_usd":9.63,"iva":0.21,"total_usd":11.65},{"sku":"PLT-XS100CA","producto":"PARLANTE SOUL BT XS100 TRAVEL RIFF CAMUFLADO","precio_usd":9.63,"iva":0.21,"total_usd":11.65},{"sku":"PLT-XS100NE","producto":"PARLANTE SOUL BT XS100 TRAVEL RIFF NEGRO","precio_usd":9.63,"iva":0.21,"total_usd":11.65},{"sku":"PLT-XS400AZ","producto":"PARLANTE SOUL BT PARTY ROUND AZUL","precio_usd":13.12,"iva":0.21,"total_usd":15.88},{"sku":"PLT-XS400CA","producto":"PARLANTE SOUL BT PARTY ROUND  CAMUFLADO","precio_usd":13.12,"iva":0.21,"total_usd":15.88},{"sku":"PLT-XS400NE","producto":"PARLANTE SOUL BT PARTY ROUND NEGRO","precio_usd":13.12,"iva":0.21,"total_usd":15.88},{"sku":"PLT-XS50AZ","producto":"PARLANTE SOUL BT XS50 POCKET RIFF  AZUL","precio_usd":8.4,"iva":0.21,"total_usd":10.16},{"sku":"PLT-XS50NE","producto":"PARLANTE SOUL BT XS50 POCKET RIFF  NEGRO","precio_usd":8.4,"iva":0.21,"total_usd":10.16},{"sku":"PLT-XS50GR","producto":"PARLANTE SOUL BT XS50 POCKET RIFF  GRIS","precio_usd":8.4,"iva":0.21,"total_usd":10.16},{"sku":"PLT-XS650GR","producto":"PARLANTE XS650 MIX ROCK 7W NEGRO","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"PLT-XS650NE","producto":"PARLANTE XS650 MIX ROCK 7W NEGRO","precio_usd":11.9,"iva":0.21,"total_usd":14.4},{"sku":"PLT-XS700BE","producto":"PARLANTE XS700 MIX POP 7W LED NEGRO","precio_usd":12.6,"iva":0.21,"total_usd":15.25},{"sku":"PLT-XS700NE","producto":"PARLANTE XS700 MIX POP 7W LED NEGRO","precio_usd":12.6,"iva":0.21,"total_usd":15.25},{"sku":"PLT-XS750BE","producto":"PARLANTE XS750 MIX TECH 14W LED NEGRO","precio_usd":14.0,"iva":0.21,"total_usd":16.94},{"sku":"PLT-XS750NE","producto":"PARLANTE XS750 MIX TECH 14W LED NEGRO","precio_usd":14.0,"iva":0.21,"total_usd":16.94},{"sku":"PMCLD5A","producto":"Powerbank magsafe CLD 5000 AMP","precio_usd":6.77,"iva":0.21,"total_usd":8.19},{"sku":"PMIC","producto":"PARLANTE CON MICROFONO","precio_usd":8.46,"iva":0.21,"total_usd":10.24},{"sku":"RBS-55NE","producto":"RUNNING BELT SOUL SPORT 55\" NEGRO","precio_usd":1.82,"iva":0.21,"total_usd":2.2},{"sku":"RT003-HOLDER-BL","producto":"Soporte Holder RT003 Blanco","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"RT003-HOLDER-N","producto":"Soporte Holder RT003 Blanco","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"RT003-HOLDER-R","producto":"Soporte Holder RT003 Blanco","precio_usd":1.13,"iva":0.21,"total_usd":1.37},{"sku":"RT601-HOLDER","producto":"RT601 HOLDER RT 601","precio_usd":1.1,"iva":0.21,"total_usd":1.33},{"sku":"RT665-HOLDER","producto":"Suction Cup Car Mobile Phone Stand","precio_usd":2.0,"iva":0.21,"total_usd":2.42},{"sku":"RT918","producto":"HOLDER RT918","precio_usd":1.69,"iva":0.21,"total_usd":2.05},{"sku":"SCI","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI11","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI11P","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI11PM","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI12P","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI12PM","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI13PM","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI14","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI14P","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI15PL","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI17NE","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI17PMNE","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI7/8G","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI7/8PL","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCIXS-X","producto":"Funda Silicone Case iPhone","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI16","producto":"Silicone Case Iphone 16","precio_usd":1.86,"iva":0.21,"total_usd":2.25},{"sku":"SCI17","producto":"SILICONE CASE IPHONE 17","precio_usd":2.2,"iva":0.21,"total_usd":2.66},{"sku":"SELF-C13","producto":"PALO SELFIE C13","precio_usd":7.33,"iva":0.21,"total_usd":8.87},{"sku":"SELF-H100","producto":"BASTON SELFIE BLUETOOH C/ TRIPODE H100 NEGRO","precio_usd":13.3,"iva":0.21,"total_usd":16.09},{"sku":"SELF-H150","producto":"BASTON SELFIE BLUETOOH C/ TRIPODE + LED H150","precio_usd":17.15,"iva":0.21,"total_usd":20.75},{"sku":"SELF-H50","producto":"BASTON SELFIE BLUETOOTH C/TRIPODE H50 NEGRO","precio_usd":4.03,"iva":0.21,"total_usd":4.88},{"sku":"SLS23U","producto":"Silicone Case Samsung S23U","precio_usd":0.68,"iva":0.21,"total_usd":0.82},{"sku":"SLA04E","producto":"Silicone Case Samsung S23U","precio_usd":0.68,"iva":0.21,"total_usd":0.82},{"sku":"SLA05S","producto":"Silicone Case Samsung S23U","precio_usd":0.68,"iva":0.21,"total_usd":0.82},{"sku":"SLA24","producto":"Silicone Case Samsung S23U","precio_usd":0.68,"iva":0.21,"total_usd":0.82},{"sku":"SLS24","producto":"Silicone Case Samsung S23U","precio_usd":0.68,"iva":0.21,"total_usd":0.82},{"sku":"SMTW-MN","producto":"Smartwatch Max NEGRO","precio_usd":10.15,"iva":0.21,"total_usd":12.29},{"sku":"SMTW-MG","producto":"Smartwatch Max NEGRO","precio_usd":10.15,"iva":0.21,"total_usd":12.29},{"sku":"SMTW-MV","producto":"Smartwatch Max NEGRO","precio_usd":10.15,"iva":0.21,"total_usd":12.29},{"sku":"SMW-EVO-700NE","producto":"SMARTWATCH SOUL EVO 700 NEGRO","precio_usd":23.9,"iva":0.105,"total_usd":26.41},{"sku":"SMW-EVO600NE","producto":"SMARTWATCH SOUL EVO 600 NEGRO","precio_usd":16.27,"iva":0.105,"total_usd":17.98},{"sku":"SMW-EVO900NE","producto":"SMARTWATCH SOUL EVO 900 NEGRO","precio_usd":38.85,"iva":0.105,"total_usd":42.93},{"sku":"SOP-M200","producto":"SOPORTE MONITOR PARA ESCRITORIO DOBLE BRAZO 13\"","precio_usd":21.0,"iva":0.21,"total_usd":25.41},{"sku":"SOP-Q100","producto":"Soporte escritorio plegable tablet Q100 NE","precio_usd":5.95,"iva":0.21,"total_usd":7.2},{"sku":"SOP-Q200","producto":"Soporte univ. 2en1 air Q200 NEGRO","precio_usd":2.56,"iva":0.21,"total_usd":3.1},{"sku":"SOP-Q250","producto":"Soporte univ. 2en1 MAGNETICO Q250 NEGRO","precio_usd":2.56,"iva":0.21,"total_usd":3.1},{"sku":"SOP-Q300","producto":"SOPORTE UNIV AJUSTABLE Q300 NEGRO","precio_usd":4.4,"iva":0.21,"total_usd":5.32},{"sku":"SOP-Q450","producto":"Soporte univ. brazo extensible Q450 NEGRO","precio_usd":4.56,"iva":0.21,"total_usd":5.52},{"sku":"SOP-Q500","producto":"Soporte univ, gravity Q500 NEGRO","precio_usd":4.2,"iva":0.21,"total_usd":5.08},{"sku":"SOP-Q600","producto":"SOP.Q600 2EN1 CARG.INALAMBRICO 15W AUTOMATICO","precio_usd":15.4,"iva":0.21,"total_usd":18.63},{"sku":"SOP-Q900","producto":"SOP.Q900 IMPERMEABLE C/CIERRE BICI/MOTO 18","precio_usd":5.6,"iva":0.21,"total_usd":6.78},{"sku":"SOP-TV100","producto":"SOPORTE DE TV PARA PARED FIJO DE 26 A 63\"","precio_usd":3.15,"iva":0.21,"total_usd":3.81},{"sku":"SOP-TV500","producto":"SOPORTE DE TV PARA PARED FIJO DE 32 A 55\"","precio_usd":6.3,"iva":0.21,"total_usd":7.62},{"sku":"SOP-TV600","producto":"SOPORTE DE TV PARA PARED FIJO DE 26 A 55\"","precio_usd":5.78,"iva":0.21,"total_usd":6.99},{"sku":"SOP-ZB09","producto":"SOPORTE MOTO / BICICLETA ZB09 NEGRO","precio_usd":4.9,"iva":0.21,"total_usd":5.93},{"sku":"SOP-ZB11NE","producto":"Soporte Notebook Plegable ZB11 NEGRO","precio_usd":5.08,"iva":0.21,"total_usd":6.15},{"sku":"SOP-ZB11PL","producto":"Soporte Notebook Plegable ZB11 Plata","precio_usd":5.08,"iva":0.21,"total_usd":6.15},{"sku":"SR-SMART-RING-9NE","producto":"SMART RING TALLE 9 BLACK","precio_usd":16.92,"iva":0.21,"total_usd":20.48},{"sku":"STICH-AZUL","producto":"PELUCHE DE STICH COLOR AZUL","precio_usd":11.28,"iva":0.21,"total_usd":13.65},{"sku":"T-IK695","producto":"Sporte De Celular Para Auto Con Sopapa 360","precio_usd":3.1,"iva":0.21,"total_usd":3.75},{"sku":"TEMCKB87INWHRE","producto":"TECLADO MECANICO MACHENIKE K500B-B87 WHITE /RED","precio_usd":15.5,"iva":0.105,"total_usd":17.13},{"sku":"TEMCKB94INWHRE","producto":"Teclado Gamer Machenike K500-B94 Qwerty Mecanico","precio_usd":22.9,"iva":0.105,"total_usd":25.3},{"sku":"TRIPODE-F-SR07","producto":"TRIPODE-F-SR07","precio_usd":6.78,"iva":0.21,"total_usd":8.21},{"sku":"TRIPODE-F-SR03","producto":"TRIPODE-F-SR03","precio_usd":6.79,"iva":0.21,"total_usd":8.21},{"sku":"TVBOX-MX-10.1","producto":"TV BOX ANDROID 10.1 4G + 32G","precio_usd":16.08,"iva":0.21,"total_usd":19.45},{"sku":"USB-CLIPH","producto":"CABLE CLASSIC USB LIGHTNING BLANCO","precio_usd":0.81,"iva":0.21,"total_usd":0.98},{"sku":"USB-CLMI","producto":"CABLE CLASSIC USB MICRO USB BLANCO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"usb-clpd27tl2m","producto":"cable usb-C a LIGHTING PD 2 MTS","precio_usd":2.0,"iva":0.21,"total_usd":2.42},{"sku":"USB-CLPD60TT2M","producto":"CABLE USB CLASSIC USB C A USB C PD 2MTS","precio_usd":1.21,"iva":0.21,"total_usd":1.46},{"sku":"USB-CLTC","producto":"Cable USB Classic Soul Type-C Blanco","precio_usd":0.62,"iva":0.21,"total_usd":0.75},{"sku":"usb-cltc2m","producto":"cable usb classic type-c 2mts blanco","precio_usd":0.86,"iva":0.21,"total_usd":1.04},{"sku":"USB-FJLIGHT1BL","producto":"Cable USB Full Jean Lightning 1 metro Blanco","precio_usd":1.54,"iva":0.21,"total_usd":1.86},{"sku":"USB-FJTYPE1BL","producto":"Cable USB Full Jean Lightning 1 metro Blanco","precio_usd":1.54,"iva":0.21,"total_usd":1.86},{"sku":"USB-IPH5BL","producto":"CABLE USB SOUL LIGHTNING 1 MT BLANCO","precio_usd":1.61,"iva":0.21,"total_usd":1.95},{"sku":"USB-IPH5BL2M","producto":"Cable De Datos USB PH6 2M  BLANCO","precio_usd":1.61,"iva":0.21,"total_usd":1.95},{"sku":"USB-LTC1MBL","producto":"Cable USB Type-C a Lightning 1 metro blanco","precio_usd":2.0,"iva":0.21,"total_usd":2.42},{"sku":"USB-MALIBL","producto":"CABLE USB MALLADO LIGHTNING BLANCO","precio_usd":1.18,"iva":0.21,"total_usd":1.43},{"sku":"USB-MALINE","producto":"CABLE USB MALLADO LIGHTNING BLANCO","precio_usd":1.18,"iva":0.21,"total_usd":1.43},{"sku":"USB-MATTBL","producto":"CABLE USB MALLADO TYPE-C A TYPE-C BLANCO","precio_usd":1.18,"iva":0.21,"total_usd":1.43},{"sku":"USB-ONET","producto":"CABLE USB CLASSIC ONE TYPE-C 1MT BLANCO","precio_usd":0.81,"iva":0.21,"total_usd":0.98},{"sku":"USB-PD27TL","producto":"CABLE CLASSIC PD USB-C A LIGHTING 27W BLANCO","precio_usd":1.45,"iva":0.21,"total_usd":1.75},{"sku":"USB-SLIGHT2BL","producto":"CABLE USB SOFT LIGHTNING 2 MTS BLANCO","precio_usd":1.51,"iva":0.21,"total_usd":1.83},{"sku":"V6DI16","producto":"VIDRIO 6D IPHONE 16","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"V6DI16PM","producto":"VIDRIO 6D IPHONE 16 PRO MAX","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"V6DI16PR","producto":"VIDRIO 6D IPHONE 16 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI11P","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI11","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI11PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI12","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI12PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI13","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI13P","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI13PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI14","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI14P","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI14PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI15","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI15P","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI15PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI16","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI16P","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VAEI16PM","producto":"VIDRIO ANTI ESPIA IPHONE  11 PRO","precio_usd":0.56,"iva":0.21,"total_usd":0.68},{"sku":"VIT-PCI12","producto":"Vidrio transparente protecto camara Iphone 12","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VIT-PCI12P","producto":"Vidrio transparente protecto camara Iphone 13","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VIT-PCI12PM","producto":"Vidrio transparente protecto camara Iphone 14","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VIT-PCI13PM","producto":"Vidrio transparente protecto camara Iphone 15","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VIT-PCI14","producto":"Vidrio transparente protecto camara Iphone 16","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VIT-PCI14PM","producto":"Vidrio transparente protecto camara Iphone 17","precio_usd":0.85,"iva":0.21,"total_usd":1.02},{"sku":"VITPIXS1P","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI12M","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI12P","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI12PM","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI13M","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI14PM","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI16PM","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI17","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"VITPI17P","producto":"Vidrio transparente protecto Iphone XS / 11 PRO","precio_usd":0.45,"iva":0.21,"total_usd":0.55},{"sku":"YFT2115EU","producto":"SMARTWATCH KIESLECT CALLING KS 3 BLACK","precio_usd":33.21,"iva":0.21,"total_usd":40.18},{"sku":"YFT2132EU","producto":"SMARTWATCH KIESLECT LADY PURA P1 GOLD","precio_usd":17.83,"iva":0.21,"total_usd":21.58},{"sku":"ZM-125","producto":"PARLANTE ZOBOLA ZM 125","precio_usd":5.64,"iva":0.21,"total_usd":6.83},{"sku":"PLT-XL1500","producto":"PARLANTE BT SUPER SOUND 60W 8x2\" LED BLA","precio_usd":96.47,"iva":0.21,"total_usd":116.73},{"sku":"346305","producto":"MEM.MAXELL MICRO SD HC 16GB C/ADAPT.CLAS","precio_usd":5.09,"iva":0.21,"total_usd":6.16},{"sku":"55020EES","producto":"HUAWEI BAND 10 BLACK","precio_usd":31.48,"iva":0.105,"total_usd":34.79},{"sku":"55020EEL","producto":"HUAWEI BAND 10 PINK","precio_usd":31.48,"iva":0.105,"total_usd":34.79},{"sku":"55020EKW","producto":"HUAWEI Band 10 (Metal) Blue","precio_usd":33.45,"iva":0.105,"total_usd":36.96},{"sku":"55020EKY","producto":"HUAWEI Band 10 (Metal) Purple","precio_usd":33.45,"iva":0.105,"total_usd":36.96},{"sku":"BHR8714GL","producto":"SMARTBAND XIAOMI BAND 9 ACTIVE PRO ROSE","precio_usd":68.0,"iva":0.105,"total_usd":75.14},{"sku":"CTC-MALLADO","producto":"CABLE USB MALLADO TYPE-C A TYPE-C BLANCO","precio_usd":1.18,"iva":0.21,"total_usd":1.43},{"sku":"CVJ-PD20W-CTC-MALLADO","producto":"CARG.VIAJERO PD QC 20W CABLE TYPE-C A TYPE","precio_usd":4.03,"iva":0.21,"total_usd":4.88},{"sku":"SBXIABND9ACTBL","producto":"SMARTBAND XIAOMI BAND 9 ACTIVE BEIGE BLANCO","precio_usd":20.5,"iva":0.105,"total_usd":22.65},{"sku":"TEMCKB61WINWHRE","producto":"MACHENIKE K500-B61","precio_usd":18.9,"iva":0.105,"total_usd":20.88},{"sku":"UN50DU7000GCZB","producto":"Smart TV Samsung 50\" Crystal UHD 4K UN50DU7000","precio_usd":294.22,"iva":0.21,"total_usd":356.01},{"sku":"ZTE_Z2356-FAL","producto":"Celular Zte Blade V60 8gb 256gb Black","precio_usd":98.54,"iva":0.21,"total_usd":119.23},{"sku":"55020DAF","producto":"HUAWEI WATCH D2 Black Aluminum Alloy Cas","precio_usd":236.1,"iva":0.105,"total_usd":260.89},{"sku":"55020DFX","producto":"55020DFX","precio_usd":137.72,"iva":0.105,"total_usd":152.18},{"sku":"CVQ-USBPD45W","producto":"CARG.VIAJERO FAST CHARGE USB+PD 45W S/CA","precio_usd":9.45,"iva":0.21,"total_usd":11.43},{"sku":"MX-ST40B","producto":"Sound Tower 160W Black MX-ST40B","precio_usd":164.78,"iva":0.21,"total_usd":199.38},{"sku":"MX-ST50B","producto":"Sound Tower 240W Black MX-ST50B","precio_usd":214.94,"iva":0.21,"total_usd":260.08},{"sku":"USB-CLIPH2M","producto":"CABLE USB CLASSIC LIGHTNING 2MTS BLANCO","precio_usd":1.07,"iva":0.21,"total_usd":1.29},{"sku":"CTC-GOMA","producto":"CABLE USB CLASSIC LIGHTNING 2MTS BLANCO","precio_usd":1.8,"iva":0.21,"total_usd":2.18},{"sku":"CA-DPD38WL","producto":"CARGADOR DE AUTO PD+QC 38W TYPE-C a LIGH","precio_usd":3.99,"iva":0.21,"total_usd":4.83},{"sku":"CA-DPD38WT","producto":"CARGADOR DE AUTO PD+QC 38W TYPE-C a TYPE","precio_usd":3.66,"iva":0.21,"total_usd":4.43},{"sku":"LH43BEDHVGGCZB","producto":"43# Business TV Crystal UHD 4K BED-H","precio_usd":268.88,"iva":0.21,"total_usd":325.34},{"sku":"SWREDWT5LTBL","producto":"XIAOMI - REDMI Watch 5 Lite","precio_usd":37.89,"iva":0.105,"total_usd":41.87},{"sku":"QN85Q7FAAGCZB","producto":"85''QLED SERIE F","precio_usd":1388.82,"iva":0.21,"total_usd":1680.47},{"sku":"UN55DU7000GCZB","producto":"55\" Crystal UHD DU7000 4K (2024)","precio_usd":328.26,"iva":0.21,"total_usd":397.19},{"sku":"929002275802P","producto":"Philips Hue Play HDMI Sync Box Sincroniza Smart TV 4K","precio_usd":244.8,"iva":0.105,"total_usd":270.5},{"sku":"BE724BL","producto":"Auriculares Inalámbricos Xtbuds In-ear Bluetooth High Electric","precio_usd":1.15,"iva":0,"total_usd":1.15},{"sku":"BE727BK","producto":"Auriculares Inalámbricos Xtbuds In-ear Bluetooth High Electric","precio_usd":1.15,"iva":0,"total_usd":1.15},{"sku":"BE727PK","producto":"Auriculares Inalámbricos Xtbuds In-ear Bluetooth High Electric","precio_usd":1.15,"iva":0,"total_usd":1.15},{"sku":"BE727WH","producto":"Auriculares Inalámbricos Xtbuds In-ear Bluetooth High Electric","precio_usd":1.15,"iva":0,"total_usd":1.15},{"sku":"BHR08L1GL","producto":"SMARTBAND XIAOMI 9 ACTIVE VERDE","precio_usd":20.5,"iva":0.105,"total_usd":22.65},{"sku":"BHR8784GL","producto":"SMARTWATCH XIAOMI REDMI WATCH 5 ACTIVE MIDNIGHT","precio_usd":26.5,"iva":0.105,"total_usd":29.28},{"sku":"BP2300W","producto":"Pantum Impresora Mono Laser BP2300W Wifi","precio_usd":78.9,"iva":0.105,"total_usd":87.18},{"sku":"CHGENBND8910","producto":"CHARGER MI BAND 8/9/10","precio_usd":2.1,"iva":0.21,"total_usd":2.54},{"sku":"CTR264KC01","producto":"ANAFE VITROCERAMICO 4 H 6,5 KW","precio_usd":292.17,"iva":0.21,"total_usd":353.53},{"sku":"CTR432NB02","producto":"ANAFE VITROCERAMICO 2 H 2,75 KW","precio_usd":223.16,"iva":0.21,"total_usd":270.02},{"sku":"GAME-XM550","producto":"Mouse RGB SOUL XM 550","precio_usd":8.96,"iva":0.105,"total_usd":9.9},{"sku":"GAME-XM600","producto":"Mouse gamer SOUL usb RGB","precio_usd":3.96,"iva":0.105,"total_usd":4.38},{"sku":"H-2011D-R","producto":"Auriculares Gamer HAVIT con micrófono flexible","precio_usd":6.39,"iva":0,"total_usd":6.39},{"sku":"H-2032D-B","producto":"Auriculares Gamer HAVIT con micrófono rebatible y luz LED roja/azul.","precio_usd":4.81,"iva":0,"total_usd":4.81},{"sku":"H-2032D-R","producto":"Auriculares Gamer HAVIT con micrófono rebatible y luz LED roja/azul.","precio_usd":4.81,"iva":0,"total_usd":4.81},{"sku":"HVL-2011D","producto":"Auriculares Gamer HAVIT con micrófono flexible","precio_usd":6.39,"iva":0,"total_usd":6.39},{"sku":"LS24DG300ELXZB","producto":"MONITOR DE 24 ODYSSEY G3","precio_usd":108.29,"iva":0.21,"total_usd":131.03},{"sku":"LS27BG400ELXZB","producto":"MONITOR ODYSSEY G4 G04B DE 27","precio_usd":213.73,"iva":0.21,"total_usd":258.61},{"sku":"NA75J3030AS/B1","producto":"Anafe a Gas Acero 5 H 75cm","precio_usd":338.38,"iva":0.21,"total_usd":409.44},{"sku":"PER-OAURWH100","producto":"AURICULAR VINCHA 3.5MM BT OFFICE H100 NEGRO","precio_usd":21.77,"iva":0.21,"total_usd":26.34},{"sku":"PER-OB100","producto":"Base cooler USB SOUL LED NEGRO","precio_usd":8.4,"iva":0.21,"total_usd":10.16},{"sku":"QBH4197GL","producto":"PARLANTE XIAOMI BLUETOOTH MI 16W AZUL","precio_usd":39.77,"iva":0.21,"total_usd":48.12},{"sku":"SM-X133NZAAL09","producto":"Galaxy Tab A11 Gray 64 GB","precio_usd":152.61,"iva":0.105,"total_usd":168.63},{"sku":"SM-X406BZAAL09","producto":"Galaxy Tab S10 Lite 5G","precio_usd":429.75,"iva":0.105,"total_usd":474.87},{"sku":"SMR390NZAALTA","producto":"SAMSUNG Fit 3","precio_usd":37.9,"iva":0.105,"total_usd":41.88},{"sku":"SMW-H1AZ","producto":"PULSERA INTELIGENTE HEALTH H1 AZUL","precio_usd":13.66,"iva":0.105,"total_usd":15.09},{"sku":"SMW-H1NE","producto":"PULSERA INTELIGENTE HEALTH H1 NEGRO","precio_usd":13.66,"iva":0.105,"total_usd":15.09},{"sku":"SMW-H1PL","producto":"PULSERA INTELIGENTE HEALTH H1 PLATA","precio_usd":13.66,"iva":0.105,"total_usd":15.09},{"sku":"SMW-H1RS","producto":"PULSERA INTELIGENTE HEALTH H1 ROSA","precio_usd":13.66,"iva":0.105,"total_usd":15.09},{"sku":"STPGENBND8BL","producto":"STRAP SILICONA MI BAND 8 NEGRO","precio_usd":1.2,"iva":0.105,"total_usd":1.33},{"sku":"STPGENBND8NEG","producto":"STRAP SILICONA MI BAND 8 NEGRO","precio_usd":1.2,"iva":0.105,"total_usd":1.33},{"sku":"STPGENBND8ROS","producto":"STRAP SILICONA MI BAND 8 NEGRO","precio_usd":1.2,"iva":0.105,"total_usd":1.33},{"sku":"STPGENBND9ACTBLA","producto":"STRAP SILICONE MI BAND 9 ACTIVE NEGRO","precio_usd":1.5,"iva":0.105,"total_usd":1.66},{"sku":"STPGENBND9ACTNEG","producto":"STRAP SILICONE MI BAND 9 ACTIVE NEGRO","precio_usd":1.5,"iva":0.105,"total_usd":1.66},{"sku":"STPGENBND9ACTROS","producto":"STRAP SILICONE MI BAND 9 ACTIVE NEGRO","precio_usd":1.5,"iva":0.105,"total_usd":1.66},{"sku":"STPGENFIT3BL","producto":"STRAP SILICONE SAMSUNG FIT 3","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENFIT3NEG","producto":"STRAP SILICONE SAMSUNG FIT 3","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENFIT3NROS","producto":"STRAP SILICONE SAMSUNG FIT 3","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5ACTBL","producto":"STRAP SILICONA REDMI WATCH 5 ACTIVE","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5ACTNEG","producto":"STRAP SILICONA REDMI WATCH 5 ACTIVE","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5ACTROS","producto":"STRAP SILICONA REDMI WATCH 5 ACTIVE","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5LTBL","producto":"STRAP SILICONE REDMI WATCH 5 LITE NEGRO","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5LTNEG","producto":"STRAP SILICONE REDMI WATCH 5 LITE NEGRO","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"STPGENWT5LTROS","producto":"STRAP SILICONE REDMI WATCH 5 LITE NEGRO","precio_usd":1.9,"iva":0.105,"total_usd":2.1},{"sku":"BM2300NW","producto":"Pantum Impr Multi Mono Laser BM2300 Wifi","precio_usd":118.43,"iva":0.21,"total_usd":143.3},{"sku":"GK56","producto":"Microfono Gamer Havit","precio_usd":3.7,"iva":0.21,"total_usd":4.48},{"sku":"GK56B","producto":"Microfono Gamer Havit","precio_usd":3.7,"iva":0.21,"total_usd":4.48},{"sku":"P2509W","producto":"Impresora monofunción láser P2509W Grey","precio_usd":77.4,"iva":0.21,"total_usd":93.65},{"sku":"QN50Q7FAAGCZB","producto":"Smart Tv Samsung 50 Qled 4k Q7f","precio_usd":338.67,"iva":0.21,"total_usd":409.79},{"sku":"XMC01","producto":"Microfono Gamer Xtrike","precio_usd":1.0,"iva":0.21,"total_usd":1.21},{"sku":"3920RW","producto":"Roku 3920RW","precio_usd":29.31,"iva":0.21,"total_usd":35.47},{"sku":"3941R","producto":"Roku 3941R","precio_usd":33.8,"iva":0.21,"total_usd":40.9},{"sku":"3960R","producto":"Roku 3960R","precio_usd":27.5,"iva":0.21,"total_usd":33.28},{"sku":"ADAP-3EN1C","producto":"ADAP. MULTI HUB 3EN1 TYPE C A HDMI","precio_usd":4.28,"iva":0.21,"total_usd":5.18},{"sku":"ADAP-S01","producto":"ADAPTADOR ETHERNET USB 100MBPS","precio_usd":5.5,"iva":0.21,"total_usd":6.66},{"sku":"BHR08L3GL","producto":"SMARTBAND XIAOMI 9 ACTIVE VIOLETA","precio_usd":20.9,"iva":0.105,"total_usd":23.09},{"sku":"BHR9999GL","producto":"XIAOMI SAMRT BAND 10 ROSA","precio_usd":34.0,"iva":0.105,"total_usd":37.57},{"sku":"CORDON-IPH17AZ","producto":"CORDON AZUL","precio_usd":3.06,"iva":0.21,"total_usd":3.7},{"sku":"CORDON-IPH17AZ-USB-CCIPH17AZ-PSS-IPH17AZ","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CORDON-IPH17AZ-USB-CCIPH17AZ-PSS-IPH17PAZ","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CORDON-IPH17AZ-USB-CCIPH17AZ-PSS-IPH17PMAZ","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CORDON-IPH17NA","producto":"CORDON NARANJA","precio_usd":3.06,"iva":0.21,"total_usd":3.7},{"sku":"CORDON-IPH17NA-USB-CCIPH17NA-PSS-IPH17NA","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CORDON-IPH17NA-USB-CCIPH17NA-PSS-IPH17PMNA","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CORDON-IPH17NA-USB-CCIPH17NA-PSS-IPH17PNA","producto":"KIT-FUNDA-CORDON-CABLE","precio_usd":7.04,"iva":0.21,"total_usd":8.52},{"sku":"CVJ-PD35","producto":"CARG. VIAJERO FC PD 35W S/CABLE","precio_usd":3.05,"iva":0.21,"total_usd":3.69},{"sku":"CVJ-PD35L","producto":"CARG. VIAJERO FC PD 35W TYPE C A LIGHTING","precio_usd":4.58,"iva":0.21,"total_usd":5.54},{"sku":"CVJ-PD35T","producto":"CARGADOR SOUL TYPE C A TYPE C","precio_usd":3.97,"iva":0.21,"total_usd":4.8},{"sku":"EP-T2510XWSCAR","producto":"CARG . VIAJERO USB SAMSUNG TYPE - C 25W","precio_usd":33.21,"iva":0.21,"total_usd":40.18},{"sku":"PER-OMBT300NE","producto":"MOUSE BT INALAM OFFICE BT- 300 NEGRO","precio_usd":5.15,"iva":0.105,"total_usd":5.69},{"sku":"PSS-IPH17AZ","producto":"PROTECTOR DE SILICONA IPH 17 AZUL","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"PSS-IPH17NA","producto":"PROTECTOR DE SILICONA IPH 17 NARANJA","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"PSS-IPH17PAZ","producto":"PROTECTOR DE SILICONA IPH 17 AZUL","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"PSS-IPH17PMAZ","producto":"PROTECTOR DE SILICONA IPH 17 AZUL","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"PSS-IPH17PMNA","producto":"PROTECTOR DE SILICONA IPH 17 NARANJA","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"PSS-IPH17PNA","producto":"PROTECTOR DE SILICONA IPH 17 NARANJA","precio_usd":0.92,"iva":0.21,"total_usd":1.11},{"sku":"SBXIABND9ACTPI","producto":"MI BAND 9 ACTIVE PINK (ROSA)","precio_usd":20.9,"iva":0.105,"total_usd":23.09},{"sku":"SCI-PROTE-14PM-AZU","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-MARR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PM-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-14PR-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-AZU","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-MARR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15P-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-AZU","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-15PR-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-MARR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A24-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-AZU","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A34-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-AZU","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-BOR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-FUC","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-MARR","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-NEG","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-ROJ","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-ROS","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-RPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-VDO","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SCI-PROTE-A54-VPA","producto":"FUNDA CON PROTECTOR DE CAMARA","precio_usd":0.5,"iva":0.21,"total_usd":0.61},{"sku":"SMW-EVO1100NE","producto":"SMARTWATCH SOUL EVO1100","precio_usd":28.0,"iva":0.105,"total_usd":30.94},{"sku":"SMW-EVO1200NE","producto":"SMARTWATCH SOUL EVO1200","precio_usd":34.3,"iva":0.105,"total_usd":37.9},{"sku":"SMW-EVO1400NE","producto":"SMARTWATCH SOUL EVO1400","precio_usd":52.5,"iva":0.105,"total_usd":58.01},{"sku":"SOP-Q700","producto":"CARG. INALAMBRICA 1.5W MAGNETICO","precio_usd":10.71,"iva":0.21,"total_usd":12.96},{"sku":"USB-CCIPH17AZ","producto":"CABLE USB C A USB C AZUL","precio_usd":3.06,"iva":0.21,"total_usd":3.7},{"sku":"USB-CCIPH17NA","producto":"CABLE USB C A USB C NARANJA","precio_usd":3.06,"iva":0.21,"total_usd":3.7},{"sku":"ZTE_Z2359-FAL","producto":"Celular ZTE Blade V60 Smart","precio_usd":76.89,"iva":0.21,"total_usd":93.04},{"sku":"USB-CLPD27TL2M","producto":"Cable Cargador Carga Rápida Usb-c De 1m Para iPhone 11 12 13 Blanco 2 Metros","precio_usd":1.61,"iva":0.21,"total_usd":1.95},{"sku":"PBS-C41022TLNE","producto":"Cargador Portatil Power Bank 10000mah Carga Rápida Con Cable Negro","precio_usd":8.5,"iva":0.21,"total_usd":10.29},{"sku":"USB-CLTC2M","producto":"Cable Tipo C Usb Carga Rapida Para Samsung 1m Blanco 2 Metros","precio_usd":0.86,"iva":0.21,"total_usd":1.04},{"sku":"HOLDER-K007","producto":"Soporte Magnetico Iman Para Celular Auto Vidrio Tablero 360 Negro","precio_usd":5.06,"iva":0.21,"total_usd":6.12},{"sku":"PBS-C41022TLBL","producto":"Cargador Portatil Power Bank 10000mah Carga Rápida Con Cable Blanco","precio_usd":8.5,"iva":0.21,"total_usd":10.29},{"sku":"P2518","producto":"Impresora Pantum Láser Monocromática P2518 Empresas Oficina Gris","precio_usd":57.38,"iva":0.21,"total_usd":69.43},{"sku":"A3028033","producto":"Auriculares Gamer Inalámbricos Soundcore Life Series Life Q30 A3028 Midnight Blu","precio_usd":52.45,"iva":0.21,"total_usd":63.46},{"sku":"SELF-J500","producto":"Tripode Soporte Celular Bluetooth Soul J500 Magnético 1.80m","precio_usd":19.72,"iva":0.21,"total_usd":23.86},{"sku":"M6509NW","producto":"Impresora Multifunción Monocromática Pantum M6509 Con Wifi Blanco","precio_usd":118.43,"iva":0.21,"total_usd":143.3},{"sku":"BM2300AW","producto":"Impresora Pantum Bm2300aw Multifunción Monocromática Impresión Blanco","precio_usd":128.58,"iva":0.21,"total_usd":155.58},{"sku":"PLT-NOV01","producto":"Parlante Portátil Bluetooth Blaze Audio Nov01 Bafle Inalámbrico 8 Pulgadas 200w ","precio_usd":48.27,"iva":0.21,"total_usd":58.41},{"sku":"H668BT_HEADBLACK","producto":"Auriculares Inalámbricos Havit H668bt Bluetooth Gamer Color Negro","precio_usd":23.92,"iva":0.21,"total_usd":28.94},{"sku":"A3028013","producto":"Auriculares Inalámbricos Soundcore De Anker Life Q30 Cancelación Híbrida De Ruid","precio_usd":52.45,"iva":0.21,"total_usd":63.46},{"sku":"A3062Z11","producto":"Auriculares Inalámbricos Soundcore De Anker Space One Pro Gamer, Cancelación Act","precio_usd":125.17,"iva":0.21,"total_usd":151.45},{"sku":"H612BT_BE","producto":"Auriculares Havit H612bt Plegables Con Bluetooth 5.4 Y 64 Horas De Batería Beige","precio_usd":15.07,"iva":0.21,"total_usd":18.24},{"sku":"PLT-XL900","producto":"Parlante Soul Bluetooth Xl900 30w Led Color Luces Microfono Negro","precio_usd":42.05,"iva":0.21,"total_usd":50.88},{"sku":"PBS-C42022TLNE","producto":"Power Bank Soul Cargador Portatil 20000mah Carga Rapida 22w Negro","precio_usd":12.92,"iva":0.21,"total_usd":15.63},{"sku":"A1654H11","producto":"Cargador Portátil Power Bank Anker Maggo Qi2, 10000mah 15w, Batería Externa Inal","precio_usd":56.88,"iva":0.21,"total_usd":68.82},{"sku":"PLT-NOV02","producto":"Parlante Portátil Bluetooth Blaze Audio Nov02 Bafle Inalámbrico 12 Pulgadas 300w","precio_usd":78.67,"iva":0.21,"total_usd":95.19},{"sku":"A3968Z11","producto":"Anker Soundcore Sport X20 Inalámbricos Con Drivers De 11mm, Bassup, Anc 43db, Hi","precio_usd":60.65,"iva":0.21,"total_usd":73.39},{"sku":"A1654H21","producto":"Cargador Portátil Anker Maggo Power Bank Carga Ultrar Blanco Blanco","precio_usd":56.88,"iva":0.21,"total_usd":68.82},{"sku":"A3062Z21","producto":"Auriculares Inalámbricos Anker Soundcore Space One Pro Gamer Blanco Crema","precio_usd":125.17,"iva":0.21,"total_usd":151.45},{"sku":"CS-H8c-R100-1K2WKFL(4mm)","producto":"Camara De Seguridad Wifi Domo Color Full Hd Ezviz H8c 2mp 10 Blanco","precio_usd":35.44,"iva":0.21,"total_usd":42.88},{"sku":"CS-H1c-R101-1G2WR","producto":"Mini Camara De Seguridad Wifi Vision Full Hd Ezviz Audio Col Blanco","precio_usd":18.1,"iva":0.21,"total_usd":21.9},{"sku":"CS-DL05-R100-WBCP-GR(M) (NUEVA VERSION)","producto":"Ezviz Cs-dl05 Cerradura Inteligente Con Huella Dactilar Colo Gris","precio_usd":128.48,"iva":0.21,"total_usd":155.46},{"sku":"CS-H8c-R100-1K2WKFL(4mm)-CS-H8c-R100-1K2WKFL(4mm)","producto":"Kit 2 Cámaras De Seguridad Wifi Vision 360 Color 1080p Ezviz Blanco","precio_usd":70.88,"iva":0.21,"total_usd":85.76},{"sku":"CS-DL05-R200-WBCP-GR(M) (NUEVA VERSION)","producto":"Cerradura Inteligente Con Huella Dactilar Tarjetas Ezviz Negro","precio_usd":128.48,"iva":0.21,"total_usd":155.46},{"sku":"SBXIABND10PI","producto":"Xiaomi Smart Band 10 Amoled 1,72  1500nits Color Rosa","precio_usd":31.05,"iva":0.21,"total_usd":37.57},{"sku":"PLT-XL50","producto":"Parlante Soul Bt Xl50 8 30w Led + Mic Karaoke Tws Negro","precio_usd":46.99,"iva":0.21,"total_usd":56.86},{"sku":"PBS-C42022TLBL","producto":"Power Bank Soul Cargador Portatil 20000mah Carga Rapida 22w Blanco","precio_usd":12.92,"iva":0.21,"total_usd":15.63},{"sku":"55020GUQ","producto":"HUAWEI Band 11 Metal Black","precio_usd":44.99,"iva":0.105,"total_usd":49.71},{"sku":"53030BJE","producto":"Router HUAWEI WiFi AX2 White","precio_usd":27.8,"iva":0.105,"total_usd":30.72},{"sku":"AUREDBD6PLYBL","producto":"Xiaomi Redmi Buds 6 Play","precio_usd":11.2,"iva":0.21,"total_usd":13.55}];
const TC_DEFAULT = 1415;

const fmt = (n) => {
  if (n == null || isNaN(n)) return "-";
  return new Intl.NumberFormat("es-AR", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(n);
};
const fmtPct = (n) => {
  if (n == null || isNaN(n) || !isFinite(n)) return "-";
  return (n * 100).toFixed(1) + "%";
};
const fmtUSD = (n) => (n == null || isNaN(n) ? "-" : "USD " + fmt(n));
const fmtShort = (n) => {
  if (n == null || isNaN(n)) return "-";
  if (Math.abs(n) >= 1000000) return "$" + (n / 1000000).toFixed(1) + "M";
  if (Math.abs(n) >= 1000) return "$" + (n / 1000).toFixed(1) + "K";
  return "$" + fmt(n);
};

function parseMLReport(workbook) {
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  let headerIdx = -1;
  for (let i = 0; i < Math.min(raw.length, 15); i++) {
    if (raw[i] && raw[i].some((c) => String(c).includes("# de venta"))) { headerIdx = i; break; }
  }
  if (headerIdx === -1) return [];
  const headers = raw[headerIdx].map((h) => String(h).trim());
  const ci = (name) => headers.indexOf(name);
  const iUn = ci("Unidades"), iIng = ci("Ingresos por productos (ARS)");
  const iCV = ci("Cargo por venta"), iCF = ci("Costo fijo"), iCC = ci("Costo por ofrecer cuotas");
  const iIE = ci("Ingresos por envío (ARS)"), iCE = ci("Costos de envío (ARS)");
  const iImp = ci("Impuestos"), iTot = ci("Total (ARS)"), iSKU = ci("SKU");
  const iTit = ci("Título de la publicación"), iPre = ci("Precio unitario de venta de la publicación (ARS)");
  const iFe = ci("Fecha de venta"), iPub = ci("Venta por publicidad");
  const iDesc = headers.findIndex(h => h.includes("Descuentos"));
  const iVentaId = ci("# de venta");
  const iEstado = ci("Estado");
  const iPaq = ci("Paquete de varios productos");

  const sales = [];
  const rows = raw.slice(headerIdx + 1);

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (!r) continue;
    const estado = String(r[iEstado] || "").toLowerCase();
    const sku = String(r[iSKU] || "").trim();
    const esCancelada = estado.includes("cancelad") || estado.includes("devolución") || estado.includes("devolucion") || estado.includes("mediación finalizada con reembolso") || estado.includes("paquete cancelado") || estado.includes("te devolveremos");

    // Check if this is a carrito summary row ("Paquete de N productos")
    if (estado.includes("paquete de") && estado.includes("productos") && !sku) {
      const summaryTotal = parseFloat(r[iTot]) || 0;
      const summaryCV = parseFloat(r[iCV]) || 0;
      const summaryCF = parseFloat(r[iCF]) || 0;
      const summaryCC = parseFloat(r[iCC]) || 0;
      const summaryImp = parseFloat(r[iImp]) || 0;
      const summaryFecha = String(r[iFe] || "").trim();
      const summaryVentaId = String(r[iVentaId] || "").trim();
      if (summaryTotal === 0) continue; // Carrito cancelado

      // Collect the carrito items (next rows with Paquete="Sí" and empty Ingresos)
      const items = [];
      for (let j = i + 1; j < rows.length; j++) {
        const nr = rows[j];
        if (!nr) break;
        const nPaq = String(nr[iPaq] || "").trim();
        const nSku = String(nr[iSKU] || "").trim();
        const nIng = parseFloat(nr[iIng]) || 0;
        const nEstado = String(nr[iEstado] || "").toLowerCase();
        const nEsCancelada = nEstado.includes("cancelad") || nEstado.includes("devolución") || nEstado.includes("devolucion") || nEstado.includes("mediación finalizada con reembolso") || nEstado.includes("paquete cancelado") || nEstado.includes("te devolveremos");
        if (nPaq === "Sí" && nSku && nIng === 0 && !nEsCancelada) {
          const nPrecio = parseFloat(nr[iPre]) || 0;
          const nUn = parseFloat(nr[iUn]) || 1;
          items.push({ sku: nSku, titulo: String(nr[iTit] || "").trim(), precioUnit: nPrecio, unidades: nUn, ventaId: String(nr[iVentaId] || "").trim() });
        } else if (nPaq !== "Sí" || (nSku && nIng > 0)) {
          break; // No more carrito items
        }
      }

      if (items.length === 0) continue;

      // Prorate summary financials across items by their price proportion
      const totalPrecio = items.reduce((a, it) => a + it.precioUnit * it.unidades, 0);
      items.forEach((it) => {
        const proportion = totalPrecio > 0 ? (it.precioUnit * it.unidades) / totalPrecio : 1 / items.length;
        const ingreso = it.precioUnit * it.unidades;
        const itemTotal = summaryTotal * proportion;
        const itemCV = summaryCV * proportion;
        const itemCF = summaryCF * proportion;
        const itemCC = summaryCC * proportion;
        const itemImp = summaryImp * proportion;
        sales.push({
          sku: it.sku, titulo: it.titulo, fecha: summaryFecha,
          unidades: it.unidades, ingresos: ingreso,
          cargoVenta: itemCV, costoFijo: itemCF, costoCuotas: itemCC,
          ingresoEnvio: 0, costoEnvio: 0, impuestos: itemImp, descuentos: 0,
          total: itemTotal, precioUnit: it.precioUnit,
          esPublicidad: false,
          comisionML: Math.abs(itemCV) + Math.abs(itemCF) + Math.abs(itemCC),
          ventaId: it.ventaId || summaryVentaId,
        });
      });
      continue;
    }

    // Regular sale (not carrito)
    if (!sku) continue;
    if (esCancelada) continue;
    const unidades = parseFloat(r[iUn]) || 0;
    if (unidades === 0) continue;
    const ingresos = parseFloat(r[iIng]) || 0;
    if (ingresos === 0) continue;

    const cargoVenta = parseFloat(r[iCV]) || 0;
    const costoFijo = parseFloat(r[iCF]) || 0;
    const costoCuotas = parseFloat(r[iCC]) || 0;
    sales.push({
      sku, titulo: String(r[iTit] || "").trim(), fecha: String(r[iFe] || "").trim(),
      unidades, ingresos, cargoVenta, costoFijo, costoCuotas,
      ingresoEnvio: parseFloat(r[iIE]) || 0, costoEnvio: parseFloat(r[iCE]) || 0,
      impuestos: parseFloat(r[iImp]) || 0,
      descuentos: iDesc >= 0 ? (parseFloat(r[iDesc]) || 0) : 0,
      total: parseFloat(r[iTot]) || 0, precioUnit: parseFloat(r[iPre]) || 0,
      esPublicidad: String(r[iPub] || "").toLowerCase().includes("sí"),
      comisionML: Math.abs(cargoVenta) + Math.abs(costoFijo) + Math.abs(costoCuotas),
      ventaId: String(r[iVentaId] || "").trim(),
    });
  }
  return sales;
}

function calcProfitability(sales, costsMap, tc) {
  return sales.map((s) => {
    const cd = costsMap[s.sku];
    const costoUnitUSD = cd ? cd.total_usd : null;
    const ivaRate = cd ? cd.iva : 0.21;
    const costoUnitARS = costoUnitUSD != null ? costoUnitUSD * tc : null;
    const costoTotalARS = costoUnitARS != null ? costoUnitARS * s.unidades : null;
    const ivaAmount = costoUnitUSD != null
      ? ((s.ingresos / (1 + ivaRate) - costoUnitARS / (1 + ivaRate)) * ivaRate)
      : 0;
    const iibb = s.ingresos * 0.035;
    const gananciaBruta = costoTotalARS != null ? s.total - costoTotalARS : null;
    const gananciaNeta = gananciaBruta != null
      ? s.total - costoTotalARS - ivaAmount - iibb + (s.comisionML * 0.21)
      : null;
    const margenNeto = gananciaNeta != null && s.ingresos > 0 ? gananciaNeta / s.ingresos : null;
    return {
      ...s, costoUnitUSD, costoUnitARS, costoTotalARS, ivaRate,
      ivaAmount, iibb, gananciaBruta, gananciaNeta, margenNeto,
      sinCosto: costoUnitUSD == null,
    };
  });
}

// ── Brand colors ──
const C = {
  bg: "#080d14",
  card: "#0e1520",
  cardHover: "#131c2a",
  border: "#1a2536",
  borderLight: "#1a253620",
  headerBg: "#111a28",
  rowAlt: "#0c1219",
  text: "#FCFCFC",
  textDim: "#6b8299",
  cyan: "#1DD8FB",
  green: "#07F9AB",
  red: "#ef4444",
  yellow: "#eab308",
  inputBg: "#0a1018",
  gradient: "linear-gradient(135deg, #1DD8FB 0%, #07F9AB 100%)",
};

function KPICard({ label, value, sub, color, icon }) {
  return (
    <div style={{
      background: C.card, border: `1px solid ${C.border}`, borderRadius: 14,
      padding: "22px 24px", minWidth: 200, flex: "1 1 200px",
      borderTop: `3px solid ${color}`,
      transition: "background 0.2s",
    }}>
      <div style={{ fontSize: 12, color: C.textDim, marginBottom: 6, letterSpacing: "0.08em", textTransform: "uppercase", fontWeight: 500 }}>
        {icon} {label}
      </div>
      <div style={{ fontSize: 28, fontWeight: 700, color, fontFamily: "'Montserrat', sans-serif" }}>{value}</div>
      {sub && <div style={{ fontSize: 12, color: C.textDim, marginTop: 6 }}>{sub}</div>}
    </div>
  );
}

function AlertBanner({ alerts }) {
  if (!alerts || alerts.length === 0) return null;
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 20 }}>
      {alerts.map((a, i) => (
        <div key={i} style={{
          background: a.type === "loss" ? "rgba(239,68,68,0.08)" : "rgba(234,179,8,0.08)",
          border: `1px solid ${a.type === "loss" ? "rgba(239,68,68,0.3)" : "rgba(234,179,8,0.3)"}`,
          borderRadius: 10, padding: "10px 16px", fontSize: 13,
          display: "flex", alignItems: "center", gap: 8,
        }}>
          <span style={{ fontSize: 16 }}>{a.type === "loss" ? "🔴" : "🟡"}</span>
          <span><strong>{a.sku}</strong> — {a.message}</span>
          <span style={{
            marginLeft: "auto", fontFamily: "'Montserrat', sans-serif", fontWeight: 700,
            color: a.type === "loss" ? C.red : C.yellow,
          }}>{a.value}</span>
        </div>
      ))}
    </div>
  );
}

function ProfitChart({ data }) {
  const chartData = data.slice(0, 25).map((d) => ({
    name: d.sku.length > 14 ? d.sku.slice(0, 12) + "…" : d.sku,
    fullSku: d.sku,
    ganancia: Math.round(d.gananciaNeta),
    margen: d.margenNeto,
  }));

  const CustomTooltip = ({ active, payload }) => {
    if (!active || !payload?.[0]) return null;
    const d = payload[0].payload;
    return (
      <div style={{
        background: C.card, border: `1px solid ${C.border}`, borderRadius: 8,
        padding: "10px 14px", fontSize: 12, color: C.text,
      }}>
        <div style={{ fontWeight: 700, marginBottom: 4 }}>{d.fullSku}</div>
        <div>Ganancia: <span style={{ color: d.ganancia >= 0 ? C.green : C.red, fontWeight: 600 }}>${fmt(d.ganancia)}</span></div>
        <div>Margen: <span style={{ fontWeight: 600 }}>{fmtPct(d.margen)}</span></div>
      </div>
    );
  };

  return (
    <div style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 14, padding: "20px 16px 10px" }}>
      <div style={{ fontSize: 14, fontWeight: 700, marginBottom: 16, fontFamily: "'Montserrat', sans-serif", paddingLeft: 8 }}>
        Ganancia neta por producto
      </div>
      <ResponsiveContainer width="100%" height={340}>
        <BarChart data={chartData} margin={{ top: 5, right: 20, left: 20, bottom: 60 }}>
          <XAxis dataKey="name" tick={{ fill: C.textDim, fontSize: 10, fontFamily: "'Montserrat', sans-serif" }} angle={-45} textAnchor="end" interval={0} />
          <YAxis tick={{ fill: C.textDim, fontSize: 10, fontFamily: "'Montserrat', sans-serif" }} tickFormatter={fmtShort} />
          <Tooltip content={<CustomTooltip />} cursor={{ fill: "rgba(29,216,251,0.05)" }} />
          <ReferenceLine y={0} stroke={C.textDim} strokeDasharray="3 3" />
          <Bar dataKey="ganancia" radius={[4, 4, 0, 0]}>
            {chartData.map((d, i) => (
              <Cell key={i} fill={d.ganancia >= 0 ? C.green : C.red} fillOpacity={0.85} />
            ))}
          </Bar>
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

function DataTable({ data, columns, sortKey, sortDir, onSort }) {
  return (
    <div style={{ overflowX: "auto", borderRadius: 12, border: `1px solid ${C.border}` }}>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
        <thead>
          <tr>
            {columns.map((col) => (
              <th key={col.key} onClick={() => onSort?.(col.key)} style={{
                padding: "12px 14px", textAlign: col.align || "left", background: C.headerBg,
                color: C.textDim, fontWeight: 600, fontSize: 11, textTransform: "uppercase",
                letterSpacing: "0.06em", cursor: onSort ? "pointer" : "default", whiteSpace: "nowrap",
                borderBottom: `2px solid ${C.border}`, position: "sticky", top: 0,
                fontFamily: "'Montserrat', sans-serif",
              }}>
                {col.label} {sortKey === col.key ? (sortDir === "asc" ? "↑" : "↓") : ""}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {data.map((row, i) => (
            <tr key={i} style={{ background: i % 2 === 0 ? "transparent" : C.rowAlt, borderBottom: `1px solid ${C.borderLight}` }}>
              {columns.map((col) => (
                <td key={col.key} style={{
                  padding: "10px 14px", textAlign: col.align || "left",
                  fontFamily: col.mono ? "'Montserrat', sans-serif" : "inherit",
                  fontSize: 13, color: col.color ? col.color(row) : C.text,
                  fontWeight: col.bold ? 700 : 400, whiteSpace: "nowrap",
                  maxWidth: col.maxWidth || "none", overflow: "hidden", textOverflow: "ellipsis",
                }}>
                  {col.render ? col.render(row) : row[col.key]}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function CostEditor({ costs, onUpdate, tc }) {
  const [search, setSearch] = useState("");
  const [editSku, setEditSku] = useState(null);
  const [editValues, setEditValues] = useState({});
  const [newSku, setNewSku] = useState({ sku: "", producto: "", precio_usd: "", iva: "0.21" });

  const filtered = useMemo(() => {
    const q = search.toLowerCase();
    return costs.filter((c) => c.sku.toLowerCase().includes(q) || c.producto.toLowerCase().includes(q));
  }, [costs, search]);

  const startEdit = (c) => { setEditSku(c.sku); setEditValues({ precio_usd: c.precio_usd, iva: c.iva }); };
  const saveEdit = () => {
    if (!editSku) return;
    const p = parseFloat(editValues.precio_usd), iv = parseFloat(editValues.iva);
    if (isNaN(p) || isNaN(iv)) return;
    onUpdate(editSku, { precio_usd: p, iva: iv, total_usd: Math.round(p * (1 + iv) * 100) / 100 });
    setEditSku(null);
  };
  const addNew = () => {
    if (!newSku.sku || !newSku.precio_usd) return;
    const p = parseFloat(newSku.precio_usd), iv = parseFloat(newSku.iva);
    if (isNaN(p) || isNaN(iv)) return;
    onUpdate(newSku.sku.trim(), { sku: newSku.sku.trim(), producto: newSku.producto, precio_usd: p, iva: iv, total_usd: Math.round(p * (1 + iv) * 100) / 100, isNew: true });
    setNewSku({ sku: "", producto: "", precio_usd: "", iva: "0.21" });
  };

  const inpStyle = {
    padding: "8px 12px", border: `1px solid ${C.border}`, borderRadius: 8,
    background: C.inputBg, color: C.text, fontSize: 13, fontFamily: "'Montserrat', sans-serif", outline: "none",
  };

  return (
    <div>
      <div style={{ display: "flex", gap: 12, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
        <input placeholder="Buscar SKU o producto..." value={search} onChange={(e) => setSearch(e.target.value)}
          style={{ ...inpStyle, flex: "1 1 300px", padding: "12px 16px", fontSize: 14 }} />
        <span style={{ color: C.textDim, fontSize: 13 }}>{filtered.length} de {costs.length} productos</span>
      </div>

      <div style={{
        display: "flex", gap: 8, marginBottom: 20, flexWrap: "wrap", alignItems: "end",
        padding: 16, background: C.headerBg, borderRadius: 12, border: `1px solid ${C.border}`
      }}>
        <div style={{ flex: "0 0 140px" }}>
          <div style={{ fontSize: 11, color: C.textDim, marginBottom: 4, fontWeight: 500 }}>SKU</div>
          <input value={newSku.sku} onChange={(e) => setNewSku({ ...newSku, sku: e.target.value })} style={{ ...inpStyle, width: "100%", boxSizing: "border-box" }} />
        </div>
        <div style={{ flex: "1 1 200px" }}>
          <div style={{ fontSize: 11, color: C.textDim, marginBottom: 4, fontWeight: 500 }}>Producto</div>
          <input value={newSku.producto} onChange={(e) => setNewSku({ ...newSku, producto: e.target.value })} style={{ ...inpStyle, width: "100%", boxSizing: "border-box" }} />
        </div>
        <div style={{ flex: "0 0 110px" }}>
          <div style={{ fontSize: 11, color: C.textDim, marginBottom: 4, fontWeight: 500 }}>Precio USD (sin IVA)</div>
          <input type="number" step="0.01" value={newSku.precio_usd} onChange={(e) => setNewSku({ ...newSku, precio_usd: e.target.value })} style={{ ...inpStyle, width: "100%", boxSizing: "border-box" }} />
        </div>
        <div style={{ flex: "0 0 80px" }}>
          <div style={{ fontSize: 11, color: C.textDim, marginBottom: 4, fontWeight: 500 }}>IVA</div>
          <select value={newSku.iva} onChange={(e) => setNewSku({ ...newSku, iva: e.target.value })} style={{ ...inpStyle, width: "100%", boxSizing: "border-box" }}>
            <option value="0.21">21%</option>
            <option value="0.105">10.5%</option>
          </select>
        </div>
        <button onClick={addNew} style={{
          padding: "10px 24px", background: C.gradient, color: C.bg, border: "none",
          borderRadius: 8, cursor: "pointer", fontWeight: 700, fontSize: 13, fontFamily: "'Montserrat', sans-serif",
        }}>+ Agregar</button>
      </div>

      <div style={{ maxHeight: 500, overflowY: "auto", borderRadius: 12, border: `1px solid ${C.border}` }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
          <thead>
            <tr>
              {["SKU", "Producto", "USD sin IVA", "IVA", "USD con IVA", "ARS con IVA", ""].map((h) => (
                <th key={h} style={{
                  padding: "10px 12px", textAlign: "left", background: C.headerBg,
                  color: C.textDim, fontWeight: 600, fontSize: 11, textTransform: "uppercase",
                  letterSpacing: "0.06em", borderBottom: `2px solid ${C.border}`,
                  position: "sticky", top: 0, fontFamily: "'Montserrat', sans-serif",
                }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filtered.slice(0, 100).map((c, i) => (
              <tr key={c.sku} style={{ background: i % 2 === 0 ? "transparent" : C.rowAlt, borderBottom: `1px solid ${C.borderLight}` }}>
                <td style={{ padding: "8px 12px", fontWeight: 600, fontSize: 12 }}>{c.sku}</td>
                <td style={{ padding: "8px 12px", maxWidth: 250, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{c.producto}</td>
                {editSku === c.sku ? (
                  <>
                    <td style={{ padding: "4px 8px" }}>
                      <input type="number" step="0.01" value={editValues.precio_usd}
                        onChange={(e) => setEditValues({ ...editValues, precio_usd: e.target.value })}
                        style={{ ...inpStyle, width: 80 }} />
                    </td>
                    <td style={{ padding: "4px 8px" }}>
                      <select value={editValues.iva} onChange={(e) => setEditValues({ ...editValues, iva: e.target.value })}
                        style={{ ...inpStyle, width: 70 }}>
                        <option value="0.21">21%</option>
                        <option value="0.105">10.5%</option>
                      </select>
                    </td>
                    <td colSpan={2} style={{ padding: "4px 8px" }}>
                      <button onClick={saveEdit} style={{ padding: "4px 14px", background: C.green, color: C.bg, border: "none", borderRadius: 6, cursor: "pointer", fontSize: 12, fontWeight: 700 }}>✓</button>
                      <button onClick={() => setEditSku(null)} style={{ padding: "4px 14px", background: "#555", color: "#fff", border: "none", borderRadius: 6, cursor: "pointer", fontSize: 12, marginLeft: 4 }}>✕</button>
                    </td>
                  </>
                ) : (
                  <>
                    <td style={{ padding: "8px 12px", fontWeight: 500 }}>{fmt(c.precio_usd)}</td>
                    <td style={{ padding: "8px 12px", color: C.textDim }}>{c.iva === 0.105 ? "10.5%" : "21%"}</td>
                    <td style={{ padding: "8px 12px", fontWeight: 700, color: C.cyan }}>{fmt(c.total_usd)}</td>
                    <td style={{ padding: "8px 12px", color: C.textDim }}>{fmt(c.total_usd * tc)}</td>
                    <td style={{ padding: "4px 8px" }}>
                      <button onClick={() => startEdit(c)} style={{
                        padding: "5px 14px", background: "transparent", color: C.cyan,
                        border: `1px solid ${C.cyan}`, borderRadius: 6, cursor: "pointer",
                        fontSize: 11, fontWeight: 600, fontFamily: "'Montserrat', sans-serif",
                      }}>Editar</button>
                    </td>
                  </>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {filtered.length > 100 && (
        <div style={{ padding: 12, textAlign: "center", color: C.textDim, fontSize: 13 }}>
          Mostrando 100 de {filtered.length}. Usá el buscador para filtrar.
        </div>
      )}
    </div>
  );
}

export default function SmartfullAnalytics() {
  const [tab, setTab] = useState("dashboard");
  const [costs, setCosts] = useState(INITIAL_COSTS);
  const [tc, setTc] = useState(TC_DEFAULT);
  const [sales, setSales] = useState(null);
  const [dragOver, setDragOver] = useState(false);
  const [sortKey, setSortKey] = useState("gananciaNeta");
  const [sortDir, setSortDir] = useState("desc");
  const [filter, setFilter] = useState("all");
  const [searchDetalle, setSearchDetalle] = useState("");

  const costsMap = useMemo(() => {
    const m = {};
    costs.forEach((c) => { m[c.sku] = c; });
    return m;
  }, [costs]);

  const handleFile = useCallback((file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const parsed = parseMLReport(wb);
        if (parsed.length === 0) { alert("No se encontraron ventas. Asegurate de subir el reporte de Ventas de ML."); return; }
        setSales(calcProfitability(parsed, costsMap, tc));
        setTab("dashboard");
      } catch (err) { alert("Error: " + err.message); }
    };
    reader.readAsArrayBuffer(file);
  }, [costsMap, tc]);

  const handleDrop = useCallback((e) => { e.preventDefault(); setDragOver(false); if (e.dataTransfer?.files?.[0]) handleFile(e.dataTransfer.files[0]); }, [handleFile]);

  const handleCostUpdate = useCallback((sku, data) => {
    setCosts((prev) => {
      const idx = prev.findIndex((c) => c.sku === sku);
      if (idx >= 0) { const u = [...prev]; u[idx] = { ...u[idx], ...data }; return u; }
      return [...prev, { sku, ...data }];
    });
  }, []);

  // Recalc sales when costs or tc change
  useEffect(() => {
    if (!sales) return;
    const newMap = {};
    costs.forEach((c) => { newMap[c.sku] = c; });
    const base = sales.map(({ costoUnitUSD, costoUnitARS, costoTotalARS, ivaRate, ivaAmount, iibb, gananciaBruta, gananciaNeta, margenNeto, sinCosto, ...rest }) => rest);
    setSales(calcProfitability(base, newMap, tc));
  }, [costs, tc]);

  const stats = useMemo(() => {
    if (!sales) return null;
    const valid = sales.filter((s) => !s.sinCosto);
    const sinCosto = sales.filter((s) => s.sinCosto);
    const totalIngresos = sales.reduce((a, s) => a + s.ingresos, 0);
    const totalML = sales.reduce((a, s) => a + s.total, 0);
    const totalGananciaBruta = valid.reduce((a, s) => a + (s.gananciaBruta || 0), 0);
    const totalGananciaNeta = valid.reduce((a, s) => a + (s.gananciaNeta || 0), 0);
    const totalUnidades = sales.reduce((a, s) => a + s.unidades, 0);
    const totalCosto = valid.reduce((a, s) => a + (s.costoTotalARS || 0), 0);
    const margenGlobal = totalIngresos > 0 ? totalGananciaNeta / totalIngresos : 0;

    const byProduct = {};
    valid.forEach((s) => {
      if (!byProduct[s.sku]) byProduct[s.sku] = { sku: s.sku, titulo: s.titulo, unidades: 0, ingresos: 0, gananciaNeta: 0, gananciaBruta: 0, costoTotal: 0 };
      const p = byProduct[s.sku];
      p.unidades += s.unidades; p.ingresos += s.ingresos;
      p.gananciaNeta += s.gananciaNeta || 0; p.gananciaBruta += s.gananciaBruta || 0;
      p.costoTotal += s.costoTotalARS || 0;
    });
    const topProducts = Object.values(byProduct).map((p) => ({
      ...p, margenNeto: p.ingresos > 0 ? p.gananciaNeta / p.ingresos : 0,
    })).sort((a, b) => b.gananciaNeta - a.gananciaNeta);

    // Alerts
    const alerts = [];
    topProducts.forEach((p) => {
      if (p.gananciaNeta < 0) {
        alerts.push({ type: "loss", sku: p.sku, message: `Dando PÉRDIDA (${p.unidades} uds)`, value: "$" + fmt(p.gananciaNeta) });
      } else if (p.margenNeto < 0.05 && p.margenNeto >= 0) {
        alerts.push({ type: "warning", sku: p.sku, message: `Margen muy bajo: ${fmtPct(p.margenNeto)}`, value: "$" + fmt(p.gananciaNeta) });
      }
    });

    return {
      totalIngresos, totalML, totalGananciaBruta, totalGananciaNeta,
      totalUnidades, totalCosto, margenGlobal,
      ventasCount: sales.length, sinCostoCount: sinCosto.length,
      topProducts, sinCostoList: sinCosto, alerts,
    };
  }, [sales]);

  const sortedSales = useMemo(() => {
    if (!sales) return [];
    let data = [...sales];
    if (filter === "conCosto") data = data.filter((s) => !s.sinCosto);
    if (filter === "sinCosto") data = data.filter((s) => s.sinCosto);
    if (searchDetalle.trim()) {
      const q = searchDetalle.toLowerCase();
      data = data.filter((s) => s.sku.toLowerCase().includes(q) || s.titulo.toLowerCase().includes(q));
    }
    data.sort((a, b) => {
      const va = a[sortKey] ?? -Infinity, vb = b[sortKey] ?? -Infinity;
      return sortDir === "asc" ? (va > vb ? 1 : -1) : (va < vb ? 1 : -1);
    });
    return data;
  }, [sales, sortKey, sortDir, filter, searchDetalle]);

  const handleSort = (key) => {
    if (sortKey === key) setSortDir((d) => d === "asc" ? "desc" : "asc");
    else { setSortKey(key); setSortDir("desc"); }
  };

  const tabStyle = (id) => ({
    padding: "14px 28px", border: "none", fontFamily: "'Montserrat', sans-serif",
    background: tab === id ? C.bg : "transparent",
    color: tab === id ? C.cyan : C.textDim,
    fontWeight: tab === id ? 700 : 500, fontSize: 13, cursor: "pointer",
    borderBottom: tab === id ? `2px solid ${C.cyan}` : "2px solid transparent",
    letterSpacing: "0.03em",
  });

  return (
    <div style={{ background: C.bg, color: C.text, minHeight: "100vh", fontFamily: "'Montserrat', -apple-system, sans-serif", padding: 0 }}>
      <link href="https://fonts.googleapis.com/css2?family=Montserrat:wght@300;400;500;600;700;800&display=swap" rel="stylesheet" />

      {/* Header */}
      <div style={{
        background: "linear-gradient(135deg, #0e1520 0%, #0a1a1a 50%, #0e1520 100%)",
        borderBottom: `1px solid ${C.border}`, padding: "18px 28px",
        display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12,
      }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
          <div style={{ fontFamily: "'Montserrat', sans-serif", fontWeight: 800, fontSize: 24, letterSpacing: "-0.02em", fontStyle: "italic" }}>
            <span style={{ color: C.text }}>SMART</span><span style={{ color: C.cyan }}>FULL</span>
          </div>
          <div style={{ width: 1, height: 28, background: C.border, margin: "0 4px" }} />
          <div style={{ fontSize: 13, color: C.textDim, fontWeight: 500 }}>Analytics</div>
        </div>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <label style={{ fontSize: 12, color: C.textDim, fontWeight: 500 }}>TC BNA:</label>
          <input type="number" value={tc} onChange={(e) => setTc(parseFloat(e.target.value) || TC_DEFAULT)}
            style={{
              width: 85, padding: "8px 12px", border: `1px solid ${C.border}`, borderRadius: 8,
              background: C.inputBg, color: C.cyan, fontSize: 15, fontFamily: "'Montserrat', sans-serif",
              textAlign: "center", fontWeight: 700, outline: "none",
            }} />
        </div>
      </div>

      {/* Tabs */}
      <div style={{ display: "flex", gap: 0, borderBottom: `1px solid ${C.border}`, background: C.card }}>
        <button style={tabStyle("dashboard")} onClick={() => setTab("dashboard")}>DASHBOARD</button>
        <button style={tabStyle("detalle")} onClick={() => setTab("detalle")}>DETALLE</button>
        <button style={tabStyle("costos")} onClick={() => setTab("costos")}>COSTOS & IVA</button>
      </div>

      <div style={{ padding: "24px 28px", maxWidth: 1400, margin: "0 auto" }}>

        {/* Upload */}
        {tab !== "costos" && (
          <div onDrop={handleDrop} onDragOver={(e) => { e.preventDefault(); setDragOver(true); }} onDragLeave={() => setDragOver(false)}
            style={{
              border: `2px dashed ${dragOver ? C.cyan : C.border}`, borderRadius: 14,
              padding: "28px 20px", textAlign: "center", marginBottom: 24,
              background: dragOver ? "rgba(29,216,251,0.04)" : "transparent", transition: "all 0.2s",
            }}>
            <div style={{ fontSize: 14, color: C.textDim, marginBottom: 10 }}>
              Arrastrá el reporte de ventas de ML (.xlsx) o
            </div>
            <label style={{
              padding: "12px 28px", background: C.gradient, color: C.bg, borderRadius: 10,
              cursor: "pointer", fontWeight: 700, fontSize: 14, display: "inline-block",
              fontFamily: "'Montserrat', sans-serif",
            }}>
              Seleccionar archivo
              <input type="file" accept=".xlsx,.xls" style={{ display: "none" }}
                onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])} />
            </label>
            {sales && <div style={{ marginTop: 10, fontSize: 12, color: C.green }}>✓ {sales.length} ventas cargadas</div>}
          </div>
        )}

        {/* DASHBOARD */}
        {tab === "dashboard" && stats && (
          <div>
            <div style={{ display: "flex", gap: 16, flexWrap: "wrap", marginBottom: 24 }}>
              <KPICard label="Facturación bruta" value={"$" + fmt(stats.totalIngresos)} sub={`${stats.ventasCount} ventas · ${fmt(stats.totalUnidades)} uds`} color={C.cyan} icon="💵" />
              <KPICard label="Cobrado ML" value={"$" + fmt(stats.totalML)} sub="Neto después de comisiones" color="#8b5cf6" icon="🏪" />
              <KPICard label="Ganancia neta" value={"$" + fmt(stats.totalGananciaNeta)} sub={`Margen: ${fmtPct(stats.margenGlobal)}`} color={stats.totalGananciaNeta >= 0 ? C.green : C.red} icon="🎯" />
              <KPICard label="Costo total" value={"$" + fmt(stats.totalCosto)} sub={`TC: $${tc}`} color={C.yellow} icon="📦" />
            </div>

            {stats.sinCostoCount > 0 && (
              <div style={{
                background: "rgba(234,179,8,0.06)", border: `1px solid rgba(234,179,8,0.25)`,
                borderRadius: 12, padding: "12px 16px", marginBottom: 20, fontSize: 13,
              }}>
                ⚠️ <strong>{stats.sinCostoCount} ventas sin costo</strong> — no se calcula ganancia. Cargalos en "Costos & IVA".
              </div>
            )}

            <AlertBanner alerts={stats.alerts} />

            <ProfitChart data={stats.topProducts} />

            <div style={{ marginTop: 28 }}>
              <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 14, fontFamily: "'Montserrat', sans-serif" }}>
                Rentabilidad por producto
              </div>
              <DataTable
                data={stats.topProducts}
                sortKey={sortKey} sortDir={sortDir} onSort={handleSort}
                columns={[
                  { key: "sku", label: "SKU", mono: true, bold: true },
                  { key: "titulo", label: "Producto", maxWidth: 250 },
                  { key: "unidades", label: "Uds", align: "right", mono: true },
                  { key: "ingresos", label: "Facturación", align: "right", mono: true, render: (r) => "$" + fmt(r.ingresos) },
                  { key: "costoTotal", label: "Costo", align: "right", mono: true, render: (r) => "$" + fmt(r.costoTotal) },
                  { key: "gananciaNeta", label: "G. Neta", align: "right", mono: true, bold: true, render: (r) => "$" + fmt(r.gananciaNeta), color: (r) => r.gananciaNeta >= 0 ? C.green : C.red },
                  { key: "margenNeto", label: "Margen", align: "right", mono: true, bold: true,
                    render: (r) => fmtPct(r.margenNeto),
                    color: (r) => r.margenNeto >= 0.1 ? C.green : r.margenNeto >= 0.05 ? C.yellow : C.red },
                ]}
              />
            </div>

            {stats.sinCostoCount > 0 && (
              <div style={{ marginTop: 32 }}>
                <div style={{ fontSize: 15, fontWeight: 700, marginBottom: 14, color: C.yellow, fontFamily: "'Montserrat', sans-serif" }}>
                  ⚠️ Ventas sin costo ({stats.sinCostoCount})
                </div>
                <DataTable data={stats.sinCostoList.slice(0, 30)} columns={[
                  { key: "sku", label: "SKU", mono: true, bold: true },
                  { key: "titulo", label: "Producto", maxWidth: 300 },
                  { key: "unidades", label: "Uds", align: "right", mono: true },
                  { key: "ingresos", label: "Facturación", align: "right", mono: true, render: (r) => "$" + fmt(r.ingresos) },
                  { key: "total", label: "Cobrado ML", align: "right", mono: true, render: (r) => "$" + fmt(r.total) },
                ]} />
              </div>
            )}
          </div>
        )}

        {tab === "dashboard" && !stats && (
          <div style={{ textAlign: "center", padding: "80px 20px", color: C.textDim }}>
            <div style={{ fontSize: 56, marginBottom: 20, opacity: 0.6 }}>📊</div>
            <div style={{ fontSize: 20, fontWeight: 700, marginBottom: 10, fontFamily: "'Montserrat', sans-serif", color: C.text }}>
              Subí tu reporte de ventas
            </div>
            <div style={{ fontSize: 14 }}>Arrastrá el archivo .xlsx de ML o hacé clic en "Seleccionar archivo"</div>
          </div>
        )}

        {/* DETALLE */}
        {tab === "detalle" && sales && (
          <div>
            <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap", alignItems: "center" }}>
              <input placeholder="Buscar SKU o producto..." value={searchDetalle}
                onChange={(e) => setSearchDetalle(e.target.value)}
                style={{ padding: "10px 16px", border: `1px solid ${C.border}`, borderRadius: 8,
                  background: C.inputBg, color: C.text, fontSize: 14,
                  fontFamily: "'Montserrat', sans-serif", outline: "none", flex: "1 1 250px" }} />
              {[
                { id: "all", label: `Todas (${sales.length})` },
                { id: "conCosto", label: `Con costo (${sales.filter((s) => !s.sinCosto).length})` },
                { id: "sinCosto", label: `Sin costo (${sales.filter((s) => s.sinCosto).length})` },
              ].map((f) => (
                <button key={f.id} onClick={() => setFilter(f.id)} style={{
                  padding: "8px 18px", borderRadius: 8,
                  border: filter === f.id ? `1px solid ${C.cyan}` : `1px solid ${C.border}`,
                  background: filter === f.id ? "rgba(29,216,251,0.08)" : "transparent",
                  color: filter === f.id ? C.cyan : C.textDim,
                  cursor: "pointer", fontSize: 13, fontWeight: 600, fontFamily: "'Montserrat', sans-serif",
                }}>{f.label}</button>
              ))}
            </div>
            <DataTable data={sortedSales} sortKey={sortKey} sortDir={sortDir} onSort={handleSort}
              columns={[
                { key: "sku", label: "SKU", mono: true, bold: true,
                  render: (r) => r.ventaId ? React.createElement("a", {
                    href: "https://www.mercadolibre.com.ar/ventas/" + r.ventaId + "/detalle",
                    target: "_blank", rel: "noopener noreferrer",
                    style: { color: C.cyan, textDecoration: "none", fontWeight: 700 }
                  }, r.sku) : r.sku },
                { key: "titulo", label: "Producto", maxWidth: 200 },
                { key: "unidades", label: "Uds", align: "right", mono: true },
                { key: "ingresos", label: "Ingreso", align: "right", mono: true, render: (r) => "$" + fmt(r.ingresos) },
                { key: "total", label: "Cobrado ML", align: "right", mono: true, render: (r) => "$" + fmt(r.total) },
                { key: "costoUnitUSD", label: "Costo USD", align: "right", mono: true, render: (r) => r.sinCosto ? "—" : fmtUSD(r.costoUnitUSD) },
                { key: "costoTotalARS", label: "Costo ARS", align: "right", mono: true, render: (r) => r.sinCosto ? "—" : "$" + fmt(r.costoTotalARS) },
                { key: "ivaAmount", label: "IVA", align: "right", mono: true, render: (r) => r.sinCosto ? "—" : "$" + fmt(r.ivaAmount), color: () => C.yellow },
                { key: "gananciaNeta", label: "G. Neta", align: "right", mono: true, bold: true,
                  render: (r) => r.sinCosto ? "—" : "$" + fmt(r.gananciaNeta),
                  color: (r) => r.sinCosto ? C.textDim : (r.gananciaNeta >= 0 ? C.green : C.red) },
                { key: "margenNeto", label: "Margen", align: "right", mono: true, bold: true,
                  render: (r) => r.sinCosto ? "—" : fmtPct(r.margenNeto),
                  color: (r) => r.sinCosto ? C.textDim : (r.margenNeto >= 0.1 ? C.green : r.margenNeto >= 0.05 ? C.yellow : C.red) },
              ]}
            />
          </div>
        )}
        {tab === "detalle" && !sales && (
          <div style={{ textAlign: "center", padding: "60px", color: C.textDim }}>Subí un reporte primero.</div>
        )}

        {/* COSTOS */}
        {tab === "costos" && <CostEditor costs={costs} onUpdate={handleCostUpdate} tc={tc} />}
      </div>
    </div>
  );
}