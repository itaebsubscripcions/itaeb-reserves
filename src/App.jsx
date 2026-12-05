import React, { useState, useRef, useEffect, useMemo, memo, useCallback } from "react";
import { DEMO, db, entrarAmbGoogle, sortir, onSessio } from "./supabase.js";

/* ============================================================
   ITAEB · Reserves — Prototip funcional (v0.5)
   Colors: groc #F8B800 · blau #0098E0 · vermell #E00010 · negre
   ============================================================ */

const BRAND = { groc: "#F8B800", blau: "#0098E0", vermell: "#E00010", negre: "#101012" };
// Versions fosques dels colors de la marca per a TEXT sobre blanc: el groc i
// el blau originals no arriben al contrast mínim de lectura (WCAG AA).
const TEXT = { groc: "#7d5800", blau: "#00679b", lila: "#5b3fa6", gris: "#5f6368" };
const LILA = "#7a5cc4";
// Color de cada reserva al calendari: vora (color de marca) i text (llegible)
const colorDe = (r) => r.estat === "confirmada" ? { color: BRAND.blau, tcolor: TEXT.blau }
  : r.estat === "prestec" ? { color: LILA, tcolor: TEXT.lila }
  : { color: BRAND.groc, tcolor: TEXT.groc };
// Correu institucional automàtic: inicial del nom + cognom @itaeb.cat (ex. Rubén Ventura -> rventura@itaeb.cat)
// Les llibreries d'Excel/CSV només es carreguen quan realment s'importa o s'exporta.
const carregaPapa = () => import("papaparse").then((m) => m.default || m);
const carregaXLSX = () => import("xlsx");

const QR_PREFIX = "ITAEB:";
const qrDe = (codi) => QR_PREFIX + codi;
const senseAccents = (t) => t.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
function correuDe(nom) {
  const parts = senseAccents(String(nom || "").trim()).split(/\s+/).filter(Boolean);
  if (!parts.length) return "";
  const ini = parts[0][0].toLowerCase();
  const cognom = (parts.length > 1 ? parts[1] : parts[0]).toLowerCase().replace(/[^a-z0-9]/g, "");
  return `${ini}${cognom}@itaeb.cat`;
}

const TORNS = { mati: { nom: "Matí", rang: "08:00–14:30" }, tarda: { nom: "Tarda", rang: "15:00–21:30" } };
const DIES = ["Dilluns", "Dimarts", "Dimecres", "Dijous", "Divendres"];
// La setmana lectiva és de dilluns a divendres, però les maletes es presten el
// cap de setmana: les graelles mostren els set dies perquè s'hi vegin.
const DIES_SETMANA = [...DIES, "Dissabte", "Diumenge"];
// Abreviatures catalanes: retallar a dues lletres donava "Di" per a tots set
const ABREV = { Dilluns: "Dl", Dimarts: "Dt", Dimecres: "Dc", Dijous: "Dj", Divendres: "Dv", Dissabte: "Ds", Diumenge: "Dg" };

const FRANGES = [
  { ini: "08:00", fi: "09:00" }, { ini: "09:00", fi: "09:55" }, { ini: "09:55", fi: "10:50" },
  { ini: "10:50", fi: "11:20", pati: true }, { ini: "11:20", fi: "12:20" }, { ini: "12:20", fi: "13:15" },
  { ini: "13:15", fi: "14:10" }, { ini: "14:10", fi: "15:00", migdia: true }, { ini: "15:00", fi: "16:00" },
  { ini: "16:00", fi: "16:55" }, { ini: "16:55", fi: "17:50" }, { ini: "17:50", fi: "18:20", pati: true },
  { ini: "18:20", fi: "19:20" }, { ini: "19:20", fi: "20:15" }, { ini: "20:15", fi: "21:10" },
];

// Inventari complet extret del full d'inventari del centre (totes les pestanyes).
// Format compacte: codi | descripció | categoria | marca | unitats | ubicació
const INVENTARI_TSV = `BGM113A	Blackmagic pocket cinema camera 4k	Vídeo	Blackmagic	4	Magatzem
STUDIOCAME	Blackmagic studio camera 4k plus g2	Vídeo	Blackmagic	3	Podcast
STUDIOCAME2	Blackmagic studio cmaera 4kpro	Vídeo	Blackmagic	2	Magatzem
HPS45175	Objectiu Lumix 45-175mm	Vídeo	Panasonic	3	Plató TV
HPS14042	Objectiu Lumix 14-42 mm	Vídeo	Panasonic	3	Plató TV/Podcast
BLACKMAGIC	Servo de focus Blackmagic	Vídeo	Blackmagic	5	Magatzem
BLACKMAGIC2	Servo de zoom Blackmagic	Vídeo	Blackmagic	5	Magatzem
MS3SMB	Maletes LENTS (24mm, 35mm i 55mm: 9 lents en total)	Vídeo	Sirui	3	Magatzem
BLACKMAGIC3	Mescladora de vídeo 4k	Vídeo	Blackmagic	2	Plató TV
CONTROLCAM	Control Camera	Vídeo	Blackmagic	1	Magatzem
BLACKMAGIC4	Doble Monitor LCD 8 pulgadas	Vídeo	Blackmagic	3	Plató TV
BLACKMAGIC5	SmartScope Duo 4K Doble Monitor 8 pulgadas	Vídeo	Blackmagic	2	Plató TV
BLACKMAGIC6	Camera Control Panel RCP 4 cámaras	Vídeo	Blackmagic	1	Magatzem
BLACKMAGIC7	SmartView 4K G3 - Monitor UHD amb SMPTE-2110	Vídeo	Blackmagic	2	Plató TV
CONTROLADO	Controladora Blackmagic Micro control Panel	Àudio	Blackmagic	3	Magatzem
ZOOMH5	Zoom H5	Altres	Zoom	5	Magatzem
RODEWIRELE	Rode Wireless Go	Altres		3	Magatzem
NTG5	Ntg5	Altres		3	Magatzem
CHAMSYSMAG	Chamsys MagiQ	Altres	Chamsys	1	Magatzem
INSTANTHAZ	Instant Hazer 1400 pro	Il·luminació	Cameo	1	Magatzem
PIANOYAMAH	Piano Yamaha	Música		2	Magatzem
PIANONORD	Piano NORD	Música		1	Magatzem
TAULADEDJP	Taula de DJ Pioneer	Altres		1	Magatzem
ZVE10II	Càmera	Vídeo	Sony	2	Magatzem TNC
FLX4-01	Controladora dj	Altres	Pioneer DJ	55	Poli1
PLX500K	Plat vinil dj	Altres	Pioneer DJ	4	Poli1
DJM750MK2	Mixer	Altres	Pioneer DJ	2	?
XDJ700	XDJ	Altres	Pioneer DJ	2	Magatzem
WMCBDDJFLX	Funda protectora	Altres	Walkasse	2	Magatzem
TNCLTLX1	Taula de llum	Altres	Avolite	2	Magatzem TNC
MON12AG3	Monitor	Àudio	Ld systems	6	Poli1
XDJ7002	Reproductor àudio	Àudio	Pioneer DJ	2	Poli1
DJM750MK22	Mixer àudio	Àudio	Pioneer DJ	1	Poli1
ALTAVEUTOP	Altaveu top	Àudio	Alto	2	Poli1
ALTAVEUSUB	Altaveu subwoofer	Àudio	Alto	2	Poli1
X32	Mixer àudio	Àudio	Behringher	1	Poli1
Stairville	Led Bar 240/8 RGB DMX 30º	Àudio	(21) 74023ebd00966	1	Magatzem
BOLADEMIRA	Bola de miralls mitjana	Àudio		2	Poli1
MEGAHEXPAR	Focus par	Àudio	ADJ	5	Poli1
COREPARQ12	Focus par	Àudio	Chauvet DJ	3	Poli1
LEDPAR64CO	Par-64 LED	Àudio	Eurolite	14	Poli1
INTIMIDATO	Robot Spot	Àudio	Chauvet	11	Poli1
WOOKIE200R	Làsers	Àudio	Cameo	2	Poli1
MH110	Wash	Àudio	Stairville	4	Poli1
LEDBAR24082	Barra LED	Àudio	Stairville	4	Poli1
SHOWBARTRI	Barra Tri LED	Àudio	Stairville	4	Poli1
COLORSSONI	Strobe	Àudio	Varytec	2	Magatzem
THUNDERWAS	Strobe - blinder - wash	Àudio	Cameo	1	Poli1
NANOCONTRO	Controladora visuals	Vídeo	Korg	15	Poli1
AK42008	Projector	Vídeo	Acer	1	Poli1
ESPAIS	Espais	Cablatge		1	Magatzem
PLANTABAIX	Planta baixa (b/n)	Cablatge		1	Magatzem
MAGATZEMIS	Magatzem IS	Cablatge		1	Magatzem
MAGATZEMAU	Magatzem Auditori	Cablatge		1	Magatzem
PRIMERAPLA	Primera planta (freds)	Cablatge		1	Magatzem
POLIVALENT	Polivalent1	Cablatge		1	Magatzem
PODCAST	Podcast	Cablatge		1	Magatzem
SEGONAPLAN	Segona planta (calents)	Cablatge		1	Magatzem
POLIVALENT2	Polivalent2	Cablatge		1	Magatzem
AULAESPECT	Aula Espectacles	Cablatge		1	Magatzem
PLATOTV	Plató TV	Cablatge		1	Magatzem
ESTUDIDESO	Estudi de so	Cablatge		1	Magatzem
LOCUTORIS	Locutoris	Cablatge		1	Magatzem
TERCERAPLA	Tercera planta (???)	Cablatge		1	Magatzem
TNC	TNC	Cablatge		1	Magatzem
DOCUMENTPE	Document per imprimir etiquetes auditori	Cablatge		1	Magatzem
ETIQUETESM	Etiquetes Magatzem negre	Cablatge		1	Magatzem
1	Monitor escenari	Cablatge	Ld systems	2	Auditori
AAL-PARL-1	Parled	Il·luminació	Chauvet DJ	8	Magatzem
AAL-WMH-1	Cap mòbil WASH	Il·luminació	Stairville	4	Magatzem
AAL-SPOT-1	Cap mòbil	Il·luminació	Chauvet DJ	6	Lxs21
AAL-RET-1	Retall	Il·luminació	Ovation	6	Magatzem
AAL-WHERO-1	Cap mòbil WASH	Il·luminació	Varytec	4	Magatzem
AAL-FRES-1	Fresnel	Il·luminació		8	Magatzem
HCX2000	4k video camera	Vídeo	Panasonic	1	Armari vídeo
ALPHA6700I	Interchangable Lens Digital Camera Muntura E	Vídeo	Sony	1	Armari vídeo
EOSR100	Digital Camera Muntura RF-S	Vídeo	Canon	2	Armari vídeo
MK290XTA32	trípode càmera	Vídeo	Manfrotto	2	Magatzem CAIXA TRÍPODES
60MMF28MAC	Objectiu macro 60mm/ F2.8 (R)	Vídeo	TIG. 7artisans	1	Armari vídeo
60MMF28	Objectiu 60 mm/ F 2.8 (R)	Vídeo	TIG. 7artisans	2	Armari vídeo
50MMF095	Objectiu 50 mm/F0,95	Vídeo	TIG. 7artisans	3	Armari vídeo
50MMF18	Objectiu 50 mm/F1.8 Anamorphic	Vídeo	Sirui	1	Armari vídeo
WEEBILL3S	Gimball 1	Vídeo	Zhiyun	1	Armari vídeo
WEEBILL3S2	Gimball 2	Vídeo	Zhiyun	1	Armari vídeo
WEEBILL3S3	Gimball 3	Vídeo	Zhiyun	1	Armari vídeo
NINJAV54KP	Monitor gravador	Vídeo	Atomos	1	Armari vídeo
ATOMXCAST	Consola de streaming	Vídeo	Atomos	1	Armari vídeo
NINJAULTRA	Gravadora	Vídeo	Atomos	1	Armari vídeo
ATEMMINIPR	Mesclador streaming	Vídeo	Blackmagic	1	Armari vídeo
KITNETEJAC	Kit Neteja camera	Vídeo	Zeiss	1	Armari vídeo
DGK	DGK	Vídeo	DGK	2	Armari vídeo
TPDY100BK	Aranya dolly stand	Vídeo	Medis	1	Caixa trípodes magatzem
STREAMDECK	Stream deck	Vídeo	elgato	1	Armari vídeo
CAMLINK4K	Capturadora externa de streaming i gravació	Vídeo	Elgato	1	Armari vídeo
4PORHDMIVI	Video splitter	Vídeo	startech.com	2	Armari vídeo
BOSSAESPOR	Bossa esport fina	Vídeo	Kipsta Decathlon	1	Magatzem
MOTXILLAPE	Motxilla per equipament variat	Vídeo	Forclaz Decathlon	1	Magatzem
MOTXILLAPE2	Motxilla per càmera o material amb cremallera seguretat	Vídeo	Kipsta Decathlon	1	Magatzem
NH900	Motxilla per a panasonic	Vídeo	Quechua	1	Magatzem
SONYALPHA7	Sony aplha 7	Vídeo	Sony	1	Magatzem
FE42470	Objectiu 24-70mm	Vídeo	Sony	1	Magatzem
MS3SMB2	Maletes de lents Blackmagic (24mm, 35mm i 55mm: 9 lents en	Vídeo	Sirui	1	MAGATZEM/armari
CONVNVIPFI	2110 IP Mini BiDirect 12G	Vídeo	Blackmagic	1	Pòdcast
CLAQUETACO	Claqueta color	Vídeo		1	Armari vídeo
DAVINCIRES	Panel de controles color	Vídeo	Blackmagicdesign	3	Magatzem
PRO1D	Varibale ND3-450 +C-PL 67mm	Vídeo	Kenko	1	Magatzem
DIGITALKIT	Kit filtres càmera: UV protector - Polaritzador - ND8 67mm	Vídeo	Hoya	1	Magatzem
TRIPODETV3	Trípode TV3	Vídeo	sachtler	1	Magatzem
MONITORCOL	Monitor Color BenQ	Vídeo	Benq	1	Magatzem
LPE1772V	Bateries Càmera Canon	Vídeo	Canon	1	Magatzem
HEDFZ100H	Bateria Càmera Sony	Vídeo	HecBox	1	Magatzem
NPFZ100	Bateria Càmera Sony	Vídeo	Sony	1	Magatzem
LIIONBATTE	Bateria Càmera Sony	Vídeo	Sony	1	Magatzem
PDFW50	Bateria amb USB TIPO C Càmera Sony	Vídeo	Ggcine	1	Magatzem
LPE6	Bateria Blackmagic	Vídeo	Blackmagic/Canon	1	Magatzem
LPE62	Bateria Blackmagic	Vídeo	Jupio	1	Magatzem
NPF570F550	Bateria Externa	Vídeo	Newell	1	Magatzem
RPNPF770	Bateria Externa	Vídeo	HecBox	1	Magatzem
USBCTOSONY	USB-C to Sony NP-FZ100	Vídeo	Zilr	1	Magatzem
TYPECTOHDT	TYPE-C to HDTV	Vídeo		1	Magatzem
LECTORDETA	Lector de targetes	Vídeo	Logilink	1	Magatzem
MATTEBOXMI	Suport per instal·lar filtres de 4 x 5,65"	Vídeo	SmallRig	1	Magatzem
MAGICFIZWI	Kit per follow focus	Vídeo	SmallRig	1	Magatzem
USBTYPECIN	Adaptadors type-c 7 in 1 Mini Dock	Vídeo	Acer	1	Magatzem
MANFROTTO0	Contrapesos per trípodes llum o similar	Vídeo	Manfrotto	1	POLIVALENT 1 vdj
MYF	claqueta estandar MYF	Vídeo	Cinetools	1	Magatzem - armari cam.
IN1608	Conmutador escalador	Vídeo	Extron	1	Magatzem
STUDIOCAME3	Càmeres de vídeo	Àudio	Blackmagic	1	Sala
CABLESHDMI	Cables HDMI	Àudio	/-	1	Sala i peixera
ALLARGADOR	Allargadors de corrent	Àudio	/-	1	Sala
290XTRA	Trípode	Àudio	Manfrotto	1	Sala
PROWT600	Dolly	Àudio	Walimex	1	Sala
2110IP	Mini IP to HDMI	Àudio	Blackmagic	1	Magatzem
SMT7B	Micròfon vocal dinàmic	Àudio	Shure	1	Sala i peixera
K240STUDIO	Auriculars	Àudio	AKG	11	Sala i peixera
ADAPTADORM	Adaptador mini jack - jack	Àudio	/-	1	Magatzem
MSTUDIO	caixa multiconnector àudio	Àudio	The sssnake	1	Sala i peixera
HP60	Preamplificador	Àudio	PreSonus	1	Magatzem
HD32	Monitor	Àudio	LG	1	Sala i peixera
SUPORTMONI	Suport monitors	Àudio	Tooq	1	Peixera
T7V	Altaveus	Àudio	AdamStudio	1	Peixera
HZPEAKS	Suport Altaveu	Àudio	Phoenix	1	Peixera
CONTROL2P	Altaveus de monitoratge	Àudio	JBL	1	Sala
PODTRAKP8	Taula de so	Àudio	Zoom	1	Peixera
ATEMMINIEX	Mixer	Àudio	Black màgic	1	Peixera
4K60HZHDR	Switch/Divisor HDMI de 4 puertos	Àudio	StarTech	1	Peixera
X5ULTRAPTZ	Càmeres de vídeo - remote control	Àudio	Birddog	1	Sala
KBD	Consola remote control amb pantalla intregada	Àudio	Birddog	1	Peixera
ADAPTADORU	Adaptador USB-Ethernet	Àudio	Lenovo	1	Peixera
REGLETESGR	Regletes grans de 8 i 10 tomes	Àudio		1	Peixera
REGLETESDE	Regletes de seguretat de tres tomes	Àudio		1	Sala
REGLETADE6	Regleta de 6 tomes	Àudio		1	Sala
LITEMONSLP	SET ILUMINACIÓ (3 Unitats)	Àudio	Godox	1	Sala
BUTACA	Butaca	Àudio		1	Sala
SOFA	Sofa	Àudio		1	Sala
TAULETES	Tauletes	Àudio		1	Sala
LEDNEOITAE	LED neó ITAEB 30X40	Àudio		1	Sala
PLANTES	Plantes	Àudio		1	Sala
PORTATILIT	Portàtil ITAEB	Àudio		1	Peixera
CABLESETHE	Cables Ethernet 6A	Àudio		1	Peixera
CABLESHDMI2	Cables HDMI	Àudio		2	Peixera
HLXI80RGBW	Projectors inundació LED	Àudio	Stairville	2	Poli1
STUDIOCAME4	Blackmagic studio cmaera 4k pro g2	Vídeo	Blackmagic	1	Plató TV/Podcast
BLACKMAGIC8	Camera Control Panel RCP 4 càmeres	Vídeo	Blackmagic	1	Plató TV
BMDCONVBDC	Micro Converter BiDirectional SDI/HDMI 3G	Vídeo	Blackmagic	1	Plató TV
CONVBDCSDI	Micro Converter BiDirectional SDI/HDMI 12G	Vídeo	Blackmagic	1	Plató TV
CONVNVIPB4	2110 IP Converter 4x12G PWR	Vídeo	Blackmagic	1	Plató TV
VIDEOHUB40	Videohub 40x40 12G	Vídeo	Blackmagic	1	Plató TV
GSM4230PV1	NETGEAR AV Line 30W	Vídeo	Netgear	1	Plató TV
BDLKHCPRO8	DeckLink 8K Pro G2	Vídeo	Blackmagic	1	Plató TV
PCCORSAIR	PC Corsair	Vídeo	Corsair	1	Plató TV
NITROTECH6	Trípode càmera control TV + PAN BAR	Vídeo	Manfrotto	1	Plató TV
NITROTECH62	Trípode càmera control TV + PAN BAR	Vídeo	Manfrotto	1	Plató TV
PEDESTALTV	Pedestal TV3	Vídeo		1	Plató TV
GRUADOLLYT	Grua/dolly TV3	Vídeo		1	Plató TV
MX40PROM02	LED Display Controller	Vídeo	Novastar	1	Plató TV
THETBONEHE	Micròfons HeadmiKe O Shure Beige	Vídeo	Shure	1	Plató TV
PAL-RODE-INTERVI	Adaptador	Àudio	Rode	4	Armari àudio
TX310	Altaveu alto	Àudio	Alto	2	Plató tv
ICOA12A	Altaveu ld	Àudio	Ld systems	2	?
VM70	Altaveu pioneer vm70	Àudio	Pionner DJ	2	?
HD25	Auriculars	Àudio	Sennheiser	1	Armari àudio
ZONEVIBE12	Auriculars	Àudio	Logitech	1	Direcció
HD2501	Auriculars	Àudio	Sennheiser	1	Armari àudio
HD2502	Auriculars	Àudio	Sennheiser	1	Armari àudio
HD56901	Auriculars	Àudio	Sennheiser	1	Armari àudio
HD56902	Auriculars	Àudio	Sennheiser	1	Armari àudio
PCF8N	Bossa	Àudio	Zoom	1	Armari àudio
VOLCABEATS	Caixa de ritmes analògica	Àudio	Korg	1	Armari àudio
NANOKONTRO	Controladora	Àudio	Korg	15	Poli1
AR133	Di box	Àudio	BSS	4	Armari àudio
XLI2500	Etapa potència crown	Àudio	Crown	1	?
TASCAM-01	Gravadora	Àudio	Tascam	10	Armari àudio
GR-ZOOM-F6	Gravadora	Àudio	Zoom	1	Armari àudio
H4ESSENCIA	Gravadora	Àudio	Zoom	3	Armari àudio/ maleta
SCARLETT2I	Interface audio	Àudio	Focusrite	2	Armari àudio
SCARLETT2I2	Interface audio	Àudio	Focusrite	1	Armari àudio
VOLCABASS	Màquina de baix analògica	Àudio	Korg	1	Armari àudio
AKG-D112-1	Micròfon	Àudio	AKG	3	Armari àudio
D40	Micròfon	Àudio	AKG	8	Armari àudio
AKG-C214-1	Micròfon	Àudio	AKG	2	Armari àudio
AKG-C430-1	Micròfon	Àudio	AKG	4	Armari àudio
ATM350A	Micròfon	Àudio	Audio tecnhica	1	Armari àudio
TNC-S-MIC15	Micròfon	Àudio	dbx	2	Tnc - magatzem
NTG1-1	Micròfon	Àudio	Rode	5	Armari àudio
NT1AI1	Micròfon	Àudio	Rode	1	Armari àudio
Rode-Lavalier-N0	Micròfon	Àudio	Rode	12	Armari àudio
DC1392154	Micròfon	Àudio	Rode	10	Magatzem
WL1a,-WL1b,-WL1c	Micròfon	Àudio	Rode	6	Armari àudio
NT55a	Micròfon	Àudio	Rode	2	Armari àudio
NTG52	Micròfon	Àudio	Rode	3	Magatzem
NT1AI2	Micròfon	Àudio	Rode	1	Armari àudio
1_2	Micròfon	Àudio	Rode	2	Magatzem
E608	Micròfon	Àudio	Sennheiser	2	Armari àudio
MD421-1	Micròfon	Àudio	Sennheiser	2	Armari àudio
MIC-e609-1	Micròfon	Àudio	Sennheiser	2	Armari àudio
MIC-e906-1	Micròfon	Àudio	Sennheiser	2	Armari àudio
SM57-LCE-1	Micròfon	Àudio	Shure	8	Armari àudio
SM58-1	Micròfon	Àudio	Shure	8	Armari àudio
SM7BNEGRO	Micròfon	Àudio	Shure	5	Magatzem audio sancho
1_3	Micròfon	Àudio	Shure	2	Plató tv
1_4	Micròfon	Àudio	Shure	2	Plató tv
1_5	Micròfon	Àudio	Shure	2	Plató tv
CVLBCTQGLA	Micròfon	Àudio	Shure	1	Plató tv
Lavalier-AKG-01	Micròfon	Àudio	AKG	5	Armari àudio
MIXERAURIC	MIXER AURICULARS 6 canals	Àudio	PreSonus	1	Estanteria 3.4
RODECASTER	Mixer i gravadora	Àudio	Rode	1	Plató tv
PODTRAKP82	Mixer i gravadora	Àudio	Zoom	1	Armari àudio
SOLIDCOMC1	Pack intercoms	Àudio	Hollyland	1	Armari vídeo
BLIMP	Paravents	Àudio	Rode	1	Armari àudio
MST01B	Peu de micro sobretaula	Àudio	Gravity	1	Armari àudio
MEGAHEXPAR2	Par led	Il·luminació	ADJ	7	Aula escènica
I1010MEATA	bandera 30"x36"	Il·luminació	Avenger	1	magatzem
C500	Pìnça gaffer universal Pelican gaffer grip	Il·luminació	Avenger	1	magatzem
F1501	Portaporex	Il·luminació	Avenger	1	magatzem
AC200MAX	Portable power Station	Il·luminació	Bluetti	1	Magatzem
CALIBRADOR	Calibrador	Il·luminació	Calibrite	1	Magatzem
COLORCHECK	Cartas de color	Il·luminació	Calibrite	1	Magatzem
INSTANTHAZ2	Màquina Haze	Il·luminació	Cameo	1	Armari VDJ
LITEMASTER	Fotòmetre	Il·luminació	ch	1	Armari vídeo
QUICKQ10	Taula de llums Chamsys QuickQ 10	Il·luminació	ChamSys	1	Aula escènica
HURRICANEH	Màquina Haze	Il·luminació	Chauvet DJ	1	Magatzem
CARTADEGRI	Carta de grisos	Il·luminació	DGK	1	Magatzem
20LAB9901	Key light air - llum conferència vídeo	Il·luminació	elgato	1	magatzem
OPENDMXUSB	Adaptador DMX USB	Il·luminació	Enttec	3	Aula escènica
PAR64LED	Par-64 LED	Il·luminació		1	Magatzem
VP1DMXVIDE	Panell led quadrat	Il·luminació	Varytec	6	Plató tv
CAMEOHYDRA	Barra de 4 caps mòbils	Il·luminació	Cameo	1	Magatzem
LEDPLL384C	Panell LED petit	Il·luminació	Eurolite	1	Plató tv
LEDPLL4804	Panell LED gran	Il·luminació	Eurolite	1	Plató tv
LITEMONSLT	Maleta panells LED	Il·luminació	Godox	3	magatzem
CHROMAKEYF	Chroma Key Fx background green	Il·luminació	Manfrotto	1	guardat magatzem
BOTTLETOP5	Difusor circular Difusor + Dorado/Blanco y Sunfire/Plata	Il·luminació	Manfrotto	1	magatzem
BOTTLETOP52	lastolite (funda blava)	Il·luminació	Manfrotto	1	magatzem
FORZA60C	LED RGBLAC Spot Light	Il·luminació	Nanlite	1	magatzem
FS300B	LED B color Spot Light	Il·luminació	Nanlite	1	magatzem
SBMP60	SoftBox MixPanel - 60	Il·luminació	Nanlite	1	magatzem
SBRT90X60	Square softbox of 60x90cm	Il·luminació	Nanlite	1	magatzem
FL206	Mini focusable fresnel lens	Il·luminació	Nanlite	1	magatzem
MIXPANEL60	LED RGBWW Panel	Il·luminació	Nanlite	2	magatzem
FL11	Focusable FRESNEL lens	Il·luminació	Nanlite	1	magatzem
LS28858	Trípode llum 5/8 y 1/4-20	Il·luminació	Nanlite	1	magatzem
BESK1	Background Support Stand	Il·luminació	Nanlite	1	desmuntat guardat magatz
CEFERINOCS	Ceferino c-stand	Il·luminació	Nanlite	1	magatzem
SBPR120Q	lantern softbox PARABOLIC 90	Il·luminació	Nanlite	1	magatzem
LANTERNSOF	lantern softbox 80	Il·luminació	Nanlite	1	Magatzem
STUDIOPROW	Jirafa Boom stand	Il·luminació	Phottix	1	magatzem
E202	Rotllo 1/2 CTB	Il·luminació	Rosco e color +	1	magatzem
E250	Rotllo 1/2 White Diffusion	Il·luminació	Rosco e color +	1	magatzem
FLASHMATEL	Fotòmetre	Il·luminació	Sekonic	1	magatzem
LITEMASTER2	Fotòmetre	Il·luminació	Sekonic	1	magatzem
AULAESCENI	Aula escènica	Il·luminació		2	Aula escènica
LEDTHEATER	Spot LED teatre	Il·luminació	Varytec	6	Aula escènica
PAPERCRAFT	Paper craft green Chroma	Il·luminació		1	magatzem
BACKGROUND	Background Support Stand	Il·luminació		1	magatzem / funda
TELANEGRA	tela negra	Il·luminació		1	magatzem
TELABLANCA	tela blanca	Il·luminació		1	magatzem
TELAVERDAC	tela verda chroma	Il·luminació		1	magatzem
BOLADISCOT	Bola discoteca	Il·luminació	Karma	2	Magatzem
8WAYDMXSPL	Splitter 8-way DMX	Il·luminació	HQ Power	1	Plató TV
8WAYDMXSPL2	Splitter 8-way DMX	Il·luminació	HQ Power	3	Aula escènica
74272EDH	Light stand	Il·luminació	fungeneration	2	Aula escènica
BLS315	Light stand	Il·luminació	stageworx	2	Aula escènica
BARRAPERPE	Barra per penjar focus	Il·luminació	Hilec	2	Aula escènica
T1	Controlador de llums	Il·luminació	Avolites	1	Magatzem
GORILLASAN	Sacs de sorra per a cefes, ponts, girafes, plafons...	Il·luminació	Flyght pro	1	Plató TV
FRESNELQ6	Showtec performer 1500 fresnel Q6	Il·luminació	Showtec	1	Magatzem
1500FRES	Barndoor performer	Il·luminació	showtec	1	Magatzem
HEROWASH302	wash 300 FC	Il·luminació	Varytec	1	Magatzem
PFE60WWCWP	Spot 20-50	Il·luminació	Eurolite	1	Magatzem
VP1DMXVIDE2	DMX Video	Il·luminació	Varytec	1	Magatzem
HYDRABEAM4	HydraBeam	Il·luminació	Cameo	1	Magatzem
HYDRABEAM42	Hydra Beam	Il·luminació	Cameo	1	Magatzem
30STKIT230	Soldador Elèctric	Taller	JBC	1	Caixa cartró gran a la e
REVISIOINE	Tipus	Taller	Ubicació	1	Magatzem
MER0626	Sony Alpha	Taller	Magatzem	1	Magatzem
MER06262	BlackMagic	Taller	Magatzem	1	Magatzem
MER06263	Prod musical	Taller	Magatzem	1	Magatzem
MER06264	CDJ	Taller	Magatzem	1	Magatzem
TAH2WB	Pandereta	Música	Meinl percusion	1	Sancho????
CAJON	Cajón	Música	La rosa	1	Magatzem
UNIVERSALS	Guitar stand	Música	Fender	1	Magatzem
14076	Banquette de claviers	Música	König & meyer	1	Magatzem
5608	Drum throne	Música	Gibraltar	1	Magatzem
CHAMPION10	Ampli guitar	Música	Fender	2	Magatzem
RB112	Ampli bass	Música	Ampeq	2	Magatzem
ELECTRO6HP	Synth	Música	Nord	1	Magatzem
KSTS01B	Keyboard stand	Música	Gravity	1	Magatzem
P225WH	Piano	Música	Yamaha	1	Magatzem
L200WH	Estructura piano	Música	Yamaha	1	Magatzem
MGUS1	Merengue güiras shaker	Música	Meinl percusion	1	Magatzem
F610	Gig bag	Música	Fender	1	Magatzem
DH80	Monitor electric drumset	Música	Laney	1	Magatzem
HB100VWBM	Bongos	Música	Meinl percusion	1	Magatzem
VX50AG	Ampli guitar ac	Música	VOX	2	Magatzem
494000503	Acustic guitar	Música	Fender	2	Magatzem
378051505	Electric guitar	Música	Fender squire	2	Magatzem
378603506	Electric bass	Música	Fender squire	1	Magatzem
378553505	Electric bass	Música	Fender squire	1	Magatzem
LAUNCHKEYM	Controlador MIDI	Música	Novation	18	Espai Projectes
RDP0F5	Bateria	Música	Yamaha	1	Magatzem
DTX432K	Bateria Elecrtrònica	Música	Yamaha	1	Magatzem
APCMINIMK2	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK3	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK4	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK5	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK6	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK7	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK8	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK9	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK1	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK12	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK13	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK14	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK15	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK16	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK17	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK18	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK19	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK110	Controlador MIDI	Música	Akai	1	Espai Projectes
APCMINIMK22	Controlador MIDI	Música	Akai	1	Espai Projectes
MINIFUSE1	Targeta de so	Música	Arturia	9	Espai Projectes
MINIFUSE2	Targeta de so	Música	Arturia	1	Espai Projectes
MINIFUSE3	Targeta de so	Música	Arturia	1	Espai Projectes
MINIFUSE4	Targeta de so	Música	Arturia	1	Espai Projectes
NANOKONTRO2	Controladora MIDI	Música	Korg	15	Magatzem
DRIVERACKP	Processador	Àudio	dbx	1	Magatzem
MASCARESNE	Màscares neutres ( 3 femenines/ 3 masculines)	Vestuari i caracterització		1	Magatzem
MASCARESLA	Màscares larvàries	Vestuari i caracterització		1	Magatzem
MASCARESEX	Màscares expressives	Vestuari i caracterització		1	Magatzem
MASASCARES	Masàscares "mim" blanques	Vestuari i caracterització		1	Magatzem
MANTAVERME	Manta vermella	Vestuari i caracterització		1	Magatzem
TELABLANCA2	Tela blanca llençol	Vestuari i caracterització		1	Magatzem
TUBDETELAB	Tub de tela blanca elàstic	Vestuari i caracterització		1	Magatzem
TELAMARRO	Tela marró	Vestuari i caracterització		1	Magatzem
TELESNEGRE	Teles negres	Vestuari i caracterització		1	Magatzem
TELACORTIN	Tela cortina negre	Vestuari i caracterització		1	Magatzem
CORBATESNE	Corbates negres	Vestuari i caracterització		1	Magatzem
PAJARITANE	Pajarita negre	Vestuari i caracterització		1	Magatzem
PARELLAGUA	Parella guants blancs petits	Vestuari i caracterització		1	Magatzem
TIRANTSNEG	Tirants negres	Vestuari i caracterització		1	Magatzem
PANTALOCUR	Pantaló curt negre	Vestuari i caracterització		1	Magatzem
PANTALONEG	Pantaló negre 36	Vestuari i caracterització		1	Magatzem
PANTALONEG2	Pantaló negre 44	Vestuari i caracterització		1	Magatzem
AMERICANAN	Americana negre L	Vestuari i caracterització		1	Magatzem
VESTITVERM	Vestit vermell S	Vestuari i caracterització		1	Magatzem
VESTITVERM2	Vestit vermell amb lluentons	Vestuari i caracterització		1	Magatzem
VESTITNEGR	Vestit negre llarg	Vestuari i caracterització		1	Magatzem
MANOLETINE	Manoletines zebra 37	Vestuari i caracterització		1	Magatzem
MANOLETINE2	Manoletines leopard amb pintxos 38	Vestuari i caracterització		1	Magatzem
MANOLETINE3	Manoletines militars 39	Vestuari i caracterització		1	Magatzem
TALONSNEGR	Talons negres 34	Vestuari i caracterització		1	Magatzem
BOTESNEGRE	Botes negres 36	Vestuari i caracterització		1	Magatzem
BOTESNEGRE2	Botes negres 38	Vestuari i caracterització		1	Magatzem
BURRES	Burres	Vestuari i caracterització		1	Magatzem
LLANCA	Llança	Atrezzo		1	Magatzem
PARAIGUANE	Paraigua negre	Atrezzo		1	Magatzem
MARTELLETJ	Martellet jutje	Atrezzo		1	Magatzem
GAFES	Gafes	Atrezzo		1	Magatzem
XIULET	Xiulet	Atrezzo		1	Magatzem
TIMBRE	Timbre	Atrezzo		1	Magatzem
FORQUILLA	Forquilla	Atrezzo		1	Magatzem
CULLARETA	Cullareta	Atrezzo		1	Magatzem
VOLSVERDS	Vols verds	Atrezzo		1	Magatzem
TASSADECER	Tassa de ceràmica blanca	Atrezzo		1	Magatzem
COPESDECHA	Copes de champagne	Atrezzo		1	Magatzem
POTADEPOLL	Pota de pollastre de cartró	Atrezzo		1	Magatzem
CONJUNTDEJ	Conjunt de joyes variades	Atrezzo		1	Magatzem
ANTIFAZNEG	Antifaz negre	Atrezzo		1	Magatzem
RAMFLORS	Ram flors	Atrezzo		1	Magatzem
MANDOTELE	Mando tele	Atrezzo		1	Magatzem
LLANTERNES	Llanternes negres	Atrezzo		1	Magatzem
LLUMBICIBL	Llum bici blanca	Atrezzo		1	Magatzem
LLUMBICIVE	Llum bici vermella	Atrezzo		1	Magatzem
LLIBREPOEM	Llibre "Poemes"	Atrezzo		1	Magatzem
DIARISPORT	Diari SPORT	Atrezzo		1	Magatzem
MALETICARA	Maletí caracterització	Vestuari i caracterització		1	Magatzem
ESTOIGDEPI	Estoig de pinzells	Vestuari i caracterització		1	Magatzem
PINZELLS	Pinzells	Vestuari i caracterització		1	Magatzem
PAQUETSESC	Paquets escumes per aplicar maquillatge Latex Free	Vestuari i caracterització		1	Magatzem
ESPONJAAPL	Esponja aplicadora	Vestuari i caracterització		1	Magatzem
POTCREMAHI	Pot crema hidratant	Vestuari i caracterització		1	Magatzem
CAPSAAMBCA	Capsa amb càpsul·les de sang	Vestuari i caracterització		1	Magatzem
COLAADHESI	cola adhesiva per pestanyes postisses	Vestuari i caracterització		1	Magatzem
MASTIXSPIR	Mastix Spirit Gum cola per postisso + pròtesis	Vestuari i caracterització		1	Magatzem
CAPSAMAQUI	Capsa maquillatge bases	Vestuari i caracterització		1	Magatzem
CAPSAMAQUI2	Capsa maquillatge coloret	Vestuari i caracterització		1	Magatzem
POTCOLAPER	Pot cola per sellar/endurir pròtesi Sealer	Vestuari i caracterització		1	Magatzem
MASTIXSPIR2	Mastix Spirit Gum Remover & Thiner	Vestuari i caracterització		1	Magatzem
TEMPLEWHIT	Temple White	Vestuari i caracterització		1	Magatzem
BORLES	Borles	Vestuari i caracterització		1	Magatzem
CERADURAPE	Cera dura per pròtesis Plastici	Vestuari i caracterització		1	Magatzem
POTPOLVORE	Pot pòlvores traslúcides Trasnlucent Powder	Vestuari i caracterització		1	Magatzem
ESTOIGDOMB	Estoig d'ombres d'ulls	Vestuari i caracterització		1	Magatzem
PERFILADOR	perfiladors	Vestuari i caracterització		1	Magatzem
CAPSABASES	Capsa bases supracolor	Vestuari i caracterització		1	Magatzem
CERATOVAPE	Cera tova per pròtesis Soft Putty	Vestuari i caracterització		1	Magatzem
PILOTESPET	Pilotes petites	Moviment		1	Armari Material
COIXINS	Coixins	Moviment		1	Magatzem
MARFEGUES	Màrfegues	Moviment		2	Armari Material
PILOTESDES	Pilotes d'escuma	Moviment		1	Armari Material
PALSDEFUST	Pals de fusta	Moviment		2	Magatzem
BOOMWHACKE	Boomwhackers - pals musicals	Música		1	Armari Material
CAJONFLAME	Cajón flamenco	Música		1	Magatzem
PANDEROS	Panderos	Música		1	Magatzem
ORDINADORS	Ordinadors portàtils alumnes	Informàtica	Lenovo	1	Magatzem
ORDINADORP	Ordinador portàtil docent	Informàtica	Lenovo	1	Magatzem
CARROORDIN	Carro ordinadors	Informàtica		1	Magatzem
CABLEPROJE	Cable projector (HDMI)	Informàtica		1	Armari Material
VAPPEBY	altaveu Bluetooth + cable	Informàtica	Ikea	1	Armari Material
MFCL2710DW	impresora	Informàtica	Brother	1	Aula Professors
CABLEUSBIM	cable USB impresora	Informàtica		1	Aula Professors
CABLEUSBDE	cable USB de recanvi impresora	Informàtica		1	Armari Material
H4ESSENCIA2	Gravadora 4 pistes	Informàtica	Zoom	2	Sancho
TRIPODEDEC	Trípode de càmera	Informàtica	Manfrotto	1	Magatzem
FONTDAIGUA	Font d'aigua	Altres		1	Magatzem
LLARGADERE	Llargaderes	Altres		1	Magatzem
IMPERDIBLE	Imperdibles plateados	Altres		1	Magatzem
ALFILERSAM	Alfilers amb perles	Altres		1	Magatzem
PALSPERBAI	Pals per baixar cortines	Altres		1	Armari Material
FARMACIOLA	Farmaciola	Altres		1	Armari Material
INSTANTCOL	Instant cold pack	Altres		1	Armari Material
FISIOCREM	Fisiocrem	Altres		1	Armari Material
TERMOMETRE	Termòmetre	Altres		1	Armari Material
PARACETAMO	Paracetamol	Altres		1	Armari Material
IBUPROFENO	Ibuprofeno	Altres		1	Armari Material
ALCHOOLETI	Alchool Etílic	Altres		1	Armari Material
AIGUAOXIGE	Aigua Oxigenada	Altres		1	Armari Material
PRESTATGER	Prestatgeria	Altres		1	Magatzem
CAIXAENMAG	Caixa enmagatzematge 78x56x18 cm 55L	Altres		1	Magatzem
CAIXAIMPRE	caixa impresora	Altres		1	Magatzem
CAIXACAFET	caixa cafetera	Altres		1	Armari Aula Profesors
CAFETERANE	cafetera Nespresso	Altres	Delonghi	1	Aula Professors
CUBSNEGRES	Cubs negres	Altres		1	Aula Insonoritzada
CUBMARRO	Cub marró	Altres		1	Aula Insonoritzada
MEGAHEXPAR3	Focus	Escenotècnia	ADJ Pure Lighting Excite	2	Magatzem Orfeo
FOCUS	Focus	Escenotècnia	Varytec LED Theatre Spot	4	Magatzem Orfeo
T1AVOLITES	T1 Avolites	Escenotècnia	Avolites	1	Magatzem
CABLESDMX5	Cables DMX 5m	Escenotècnia		1	Magatzem Orfeo
CAMEOCONTR	Taula de llums DMX	Escenotècnia	Cameo	1	Magatzem Orfeo
CABLESXLR	Cables XLR	Escenotècnia	Seetronic	1	Magatzem Orfeo
CABLEJACKS	Cable Jack ST 3.5 2X RCA 5M	Escenotècnia	Nedis	1	Magatzem Orfeo
AMERICANAB	americana blanca Lefties talla M	Vestuari i caracterització		1	Magatzem
AMERICANAN2	americana negra	Vestuari i caracterització		1	Magatzem
AMERICANAN3	americana negra lefties XL	Vestuari i caracterització		1	Magatzem
ANORACLLAM	anorac llampant marca Casual Talla M	Vestuari i caracterització		1	Magatzem
ARMILLAREF	armilla reflectant	Vestuari i caracterització		1	Magatzem
BARRETDEPA	barret de palla	Vestuari i caracterització		1	Magatzem
BARRETDEVI	barret de vídua època	Vestuari i caracterització		1	Magatzem
BARRETSIUN	barrets i una bufanda tipo rus	Vestuari i caracterització		1	Magatzem
BASTOMARRO	bastó marró	Vestuari i caracterització		1	Magatzem
BATANEGRAD	bata negra de setí	Vestuari i caracterització		1	Magatzem
BODYVERMEL	body vermell màniga 3/4	Vestuari i caracterització		1	Magatzem
BOINAAVIAD	boina aviador cuir negra	Vestuari i caracterització		1	Magatzem
BOINANEGRA	boina negra	Vestuari i caracterització		1	Magatzem
BOLSETCOLO	bolset color perla amb cadena brillants	Vestuari i caracterització		1	Magatzem
BOSSETAVEL	bosseta vellut monedes	Vestuari i caracterització		1	Magatzem
BUFNEGRE	buf negre	Vestuari i caracterització		1	Magatzem
CAIXACARTR	caixa cartró blanca i vermella purpurina - botó enfonsat M	Vestuari i caracterització		1	Magatzem
CAMERAFOTO	camera fotos (polaroid)	Vestuari i caracterització		1	Magatzem
CAMISABEIG	camisa beige coll mao talla M noi	Vestuari i caracterització		1	Magatzem
CAMISABLAN	camisa blanca màniga llarga	Vestuari i caracterització		1	Magatzem
CAMISABLAN2	camisa blanca tirants talla M Mango	Vestuari i caracterització		1	Magatzem
CAMISABLAV	camisa blava de setí	Vestuari i caracterització		1	Magatzem
CAMISADAUR	camisa daurada	Vestuari i caracterització		1	Magatzem
CAMISAMANI	camisa màniga curta lila de setí	Vestuari i caracterització		1	Magatzem
CAMISAMARR	camisa marró setinat Talla M	Vestuari i caracterització		1	Magatzem
CAMISANEGR	camisa negra màniga llarga	Vestuari i caracterització		1	Magatzem
CAMISARATL	camisa ratlles hippie talla S noi	Vestuari i caracterització		1	Magatzem
CAPANEGRA	capa negra	Vestuari i caracterització		1	Magatzem
CARTELLTAU	cartell taula bar buenas migas demana a caixa	Vestuari i caracterització		1	Magatzem
CASCOSDESO	cascos de soldat	Vestuari i caracterització		1	Magatzem
CATIFAGESP	catifa gespa artificial	Vestuari i caracterització		1	Magatzem
COLLALTSEN	coll alt sense mànigues color perla	Vestuari i caracterització		1	Magatzem
CONJUNTBAL	Conjunt ballarina de cabaret	Vestuari i caracterització		1	Magatzem
CUBELLBLAU	cubell blau amb nansa	Vestuari i caracterització		1	Magatzem
CULOTTESBL	culottes blancs Tezenis Talla M	Vestuari i caracterització		1	Magatzem
ESCOMBRARO	escombra rosa	Vestuari i caracterització		1	Magatzem
FUSILSPLAS	fusils plàstic negre	Vestuari i caracterització		1	Magatzem
GORRAAMBVI	gorra amb visera lila	Vestuari i caracterització		1	Magatzem
GORRADEPOL	gorra de policia	Vestuari i caracterització		1	Magatzem
GORRODELLA	gorro de llana	Vestuari i caracterització		1	Magatzem
GUANTSBLAN	guants blancs (parells)	Vestuari i caracterització		1	Magatzem
JAQUETATOR	jaqueta torera daurada tipus medieval	Vestuari i caracterització		3	Magatzem
JERSEIBLAU	jersei blau clar punt gran topshop	Vestuari i caracterització		1	Magatzem
JERSEIPUNT	jersei punt verd clàssic	Vestuari i caracterització		1	Magatzem
JERSEYCOLL	jersey coll alt vermell	Vestuari i caracterització		1	Magatzem
JERSEYDEPU	jersey de punt de llana groc clar	Vestuari i caracterització		1	Magatzem
LLENCOLINF	llençol infantil	Vestuari i caracterització		1	Magatzem
LLENCOLMAT	llençol matrimoni	Vestuari i caracterització		1	Magatzem
MALLANEGRA	malla negra talla S	Vestuari i caracterització		1	Magatzem
MANTAMARRO	manta marró clar gran	Vestuari i caracterització		1	Magatzem
MANTESBLAU	mantes blau marí	Vestuari i caracterització		1	Magatzem
MAQUILLATG	maquillatge	Vestuari i caracterització		1	Magatzem
MASCARESDE	màscares de gas	Vestuari i caracterització		1	Magatzem
MASCARESDU	màscares d'unicron	Vestuari i caracterització		1	Magatzem
MOCADORBEI	mocador beige	Vestuari i caracterització		1	Magatzem
MOCADORDEC	mocador de coll blau	Vestuari i caracterització		1	Magatzem
MOCADORSER	mocador serrel salmó	Vestuari i caracterització		1	Magatzem
MOCADORSCA	mocadors cap estampats 3 vermells i 1 blau	Vestuari i caracterització		1	Magatzem
MONOSTARON	monos taronja Alcatraz	Vestuari i caracterització	diverses talles	1	Magatzem
PANTALOCUR2	pantaló curt xandall negre talla L	Vestuari i caracterització		1	Magatzem
PANTALOFOS	pantaló fosc texà talla 36	Vestuari i caracterització		1	Magatzem
PANTALOMIL	pantaló militar (2XL, 1L, 2S)	Vestuari i caracterització		1	Magatzem
PANTALONEG3	pantaló negre pinsa talla 38	Vestuari i caracterització		1	Magatzem
PANTALOTEX	pantaló texà campana talla 40	Vestuari i caracterització		1	Magatzem
PANTALOTEX2	pantaló texà negre talla 40	Vestuari i caracterització		1	Magatzem
PANTALOXAN	pantaló xandall blau marí, botons crec baixos	Vestuari i caracterització		1	Magatzem
PANTALOFAL	pantaló-faldilla pata elefante verd pana	Vestuari i caracterització		1	Magatzem
PANTALONSS	pantalons sport talla gran fucsia i negre	Vestuari i caracterització		1	Magatzem
PANTALONST	pantalons taronges amples	Vestuari i caracterització		1	Magatzem
PANTYRED	panty red	Vestuari i caracterització		1	Magatzem
PARELLSDEL	parells de lentilles blanques	Vestuari i caracterització		1	Magatzem
PASSAMUNTA	passamuntanyes negres	Vestuari i caracterització		1	Magatzem
PERRUCADEI	perruca de iaia amb monyo	Vestuari i caracterització		1	Magatzem
PERRUCAROS	perruca rossa curta	Vestuari i caracterització		1	Magatzem
PERRUQUESC	perruques cabell gris curtes	Vestuari i caracterització		1	Magatzem
PIJAMABLAN	pijama blanc maniga llarga i pantaló galaxy	Vestuari i caracterització		1	Magatzem
RADIOGRAFI	radiografies	Vestuari i caracterització		1	Magatzem
RECOLLIDOR	recollidor de mà	Vestuari i caracterització		1	Magatzem
REGADORAVE	regadora verda	Vestuari i caracterització		1	Magatzem
ROTLLEDEFI	rotlle de film	Vestuari i caracterització		1	Magatzem
SABATILLES	sabatilles	Vestuari i caracterització		1	Magatzem
SAMARRETAB	samarreta blanca m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETAB2	samarreta blau cel m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETAC	samarreta casual groga amb lletres "Colorado" talla S	Vestuari i caracterització		1	Magatzem
SAMARRETAC2	samarreta coll alt licra estampat punts negres, blaus i gr	Vestuari i caracterització		1	Magatzem
SAMARRETAE	samarreta estampada taronja casual	Vestuari i caracterització		1	Magatzem
SAMARRETAM	samarreta màniga curta taronja Palm Beach	Vestuari i caracterització		1	Magatzem
SAMARRETAM2	samarreta màniga llarga estampat rombos	Vestuari i caracterització		1	Magatzem
SAMARRETAM3	samarreta marró m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETAN	samarreta negra coll obert	Vestuari i caracterització		1	Magatzem
SAMARRETAN2	samarreta negra estampat elegant Elena Sanz	Vestuari i caracterització		1	Magatzem
SAMARRETAN3	samarreta negra guess	Vestuari i caracterització		1	Magatzem
SAMARRETAR	samarreta rosa m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETAT	samarreta taronja m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETAT2	samarreta turquesa maniga curta	Vestuari i caracterització		1	Magatzem
SAMARRETES	samarretes camuflatge	Vestuari i caracterització		1	Magatzem
SAMARRETES2	samarretes grogues m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETES3	samarretes lila m/curta	Vestuari i caracterització		1	Magatzem
SAMARRETES4	samarretes vermelles m/curta	Vestuari i caracterització		1	Magatzem
SHORTESTAM	short estampat groc i negre	Vestuari i caracterització		1	Magatzem
SHORTNEGRE	short negre esport talla S	Vestuari i caracterització		1	Magatzem
TIRANTS	tirants	Vestuari i caracterització		1	Magatzem
TOCATDEPLO	tocat de plomes de nadiu americà	Vestuari i caracterització		1	Magatzem
TOPSVERMEL	tops vermells pullandbear diferents talles	Vestuari i caracterització		1	Magatzem
TUNICANEGR	túnica negra caputxa	Vestuari i caracterització		1	Magatzem
ULLERESANT	ulleres antigues	Vestuari i caracterització		1	Magatzem
VESTITAMPL	vestit ample curt mostassa i negre	Vestuari i caracterització		1	Magatzem
VESTITAMPL2	vestit ample verda	Vestuari i caracterització		1	Magatzem
VESTITBEIG	vestit beige midi tirants	Vestuari i caracterització		1	Magatzem
VESTITBLAN	vestit blanc llarg lefties talla S	Vestuari i caracterització		1	Magatzem
VESTITBLAU	vestit blau marí imitació setí	Vestuari i caracterització		1	Magatzem
VESTITCOLO	vestit color borgonya	Vestuari i caracterització		1	Magatzem
VESTITCURT	vestit curt animal print verd i negre	Vestuari i caracterització		1	Magatzem
VESTITCURT2	vestit curt estampat	Vestuari i caracterització		1	Magatzem
VESTITCURT3	vestit curt mostassa flors	Vestuari i caracterització		1	Magatzem
VESTITCURT4	vestit curt negre	Vestuari i caracterització		1	Magatzem
VESTITDEFL	vestit de flors	Vestuari i caracterització		1	Magatzem
VESTITLLAR	vestit llarg animal print taronja i blau	Vestuari i caracterització		1	Magatzem
VESTITNEGR2	vestit negre màniga llarga curt casual	Vestuari i caracterització		1	Magatzem
VESTITVINT	vestit vintage negre amb puntets blancs talla 42	Vestuari i caracterització		1	Magatzem
VESTITVINT2	vestit vintage ratlles vermell i blanc	Vestuari i caracterització		1	Magatzem
BARRESDOMI	barres dominades	Moviment		1	Aula Moviment
BANDESELAS	bandes elàstiques 5Kg	Moviment		1	Aula Moviment
BANDESELAS2	bandes elàstiques 15Kg	Moviment		1	Aula Moviment
BANDESELAS3	bandes elàstiques 25Kg	Moviment		1	Aula Moviment
BANDESELAS4	bandes elàstiques 35Kg	Moviment		1	Aula Moviment
BANDAELAST	banda elàstica negra (kg?)	Moviment		1	Aula Moviment
BANDAELAST2	banda elàstica lila (kg?)	Moviment		1	Aula Moviment
PILOTAGRAN	pilota gran escuma (vermella)	Moviment		1	Aula Moviment
PILOTAPETI	pilota petita escuma (verda)	Moviment		1	Aula Moviment
PILOTAPETI2	pilota petita dura (groga)	Moviment		1	Aula Moviment
PILOTAMEDI	pilota medicinal 3Kg	Moviment		1	Aula Moviment
PILOTAFITB	pilota fitball pilates	Moviment		1	Aula Moviment
BLOCSESCUM	blocs escuma	Moviment		1	Aula Moviment
PESESCANEL	peses canells-turmells 0,5kg	Moviment		1	Aula Moviment
PESESCANEL2	peses canells-turmells 1Kg	Moviment		1	Aula Moviment
PESESCANEL3	peses canells-turmells 2 Kg	Moviment		1	Aula Moviment
MANUELLA3K	manuella 3 Kg	Moviment		1	Aula Moviment
MANUELLA2K	manuella 2 Kg	Moviment		1	Aula Moviment
MANUELLA1K	manuella 1Kg	Moviment		1	Aula Moviment
CORDES	cordes	Moviment		1	Aula Moviment
RODESABDOM	rodes abdominal	Moviment		1	Aula Moviment
CONSCIRCUI	cons circuit	Moviment		1	Aula Moviment
AULAMOVIME	Aula Moviment	Moviment		1	Aula Moviment
AUDIO	Audio	Escenotècnia		1	Magatzem
12	Altaveu	Escenotècnia	Alto	2	Tnc - aula escenari
TX3102	Altaveu	Escenotècnia	Alto	2	No trobat
133	Di box	Escenotècnia	BSS	4	No trobat
XLI25002	Etapa de potència	Escenotècnia	Crown	1	Tnc - magatzem
H3VR	Gravadora 360	Escenotècnia	Zoom	1	Tnc - magatzem
SCARLETT8I	Interficie de so	Escenotècnia	Focusrite	1	No trobat
1_6	Interficie de so	Escenotècnia	Focusrite	1	No trobat
1_7	Interficie de so	Escenotècnia	Focusrite	1	Tnc - sono
1_8	Interficie de so	Escenotècnia	Focusrite	1	Tnc - sono
1_9	Micròfon	Escenotècnia	Shure	4	No trobat
1_10	Micròfon	Escenotècnia	Shure	6	Tnc - magatzem
1_11	Micròfon	Escenotècnia	Shure	7	Tnc - magatzem
2	Micròfon	Escenotècnia	dbx	1	Tnc - magatzem
10	Mixer	Escenotècnia	Yamaha	1	Tnc - magatzem
11	Mixer	Escenotècnia	Yamaha	1	No trobat
SQ5	Mixer	Escenotècnia	Allen & Heath	1	Tnc - magatzem
9	Monitor	Escenotècnia	JBL	2	No trobat
T7V2	Monitor	Escenotècnia	Adam audio	2	Tnc - magatzem
1_12	Monitor in-ear	Escenotècnia	Ld systems	3	Tnc - magatzem
DRIVERACKP2	Proc. altaveus	Escenotècnia	dbx	1	Tnc - magatzem
231S	Proc. freqüència	Escenotècnia	dbx	1	Tnc - magatzem
1231	Proc. freqüència	Escenotècnia	dbx	2	Tnc - magatzem
TS15S	Subwoofer	Escenotècnia	Alto	2	Tnc - aula escenari
1_13	Suport altaveus	Escenotècnia	Adam Hall	2	Tnc - magatzem
SUPORTALTA	Suport altaveus	Escenotècnia	Adam Hall	2	No trobat
PEUMIC	Peu mic	Escenotècnia	Ks technology	2	Tnc - magatzem
SUPORTALTA2	Suport altaveus	Escenotècnia	Gaoding?	1	Tnc - magatzem
SS5212B	Suport altaveus	Escenotècnia	Gravity	1	No trobat
BANDES	Bandes	Escenotècnia	Microfonia sense fils	1	Tnc - magatzem
BOSSAPARAV	Bossa paravents	Escenotècnia	Enganxines	1	Tnc - magatzem
ADAPTADOR	Adaptador	Escenotècnia	ADAPTADOR xlr f - ts m	1	Tnc - magatzem
ADAPTADOR2	Adaptador	Escenotècnia	ADAPTADOR auriculars pla	1	Tnc - magatzem
ADAPTADOR3	Adaptador	Escenotècnia	Duplicador auriculars	1	Tnc - magatzem
GOOBAY	Cable	Escenotècnia	ALLARGADOR IEC mascle - 	1	Tnc - magatzem
CABLE	Cable	Escenotècnia	IEC	1	Tnc - magatzem
CABLE2	Cable	Escenotècnia	MiniTRS-2x TS	2	Tnc - magatzem
CABLE3	Cable	Escenotècnia	TS - TS 0.5m (sense medi	1	Tnc - magatzem
CABLE4	Cable	Escenotècnia	TS - TS 2.5m (sense medi	1	Tnc - magatzem
CABLE5	Cable	Escenotècnia	TS - TS 5m (sense medir)	1	Tnc - magatzem
CABLE6	Cable	Escenotècnia	TRS - TRS 5m (sense medi	1	Tnc - magatzem
CABLE7	Cable	Escenotècnia	TRS - TRS 10m	1	Tnc - magatzem
CABLE8	Cable	Escenotècnia	DIN 5 pins 1m	1	Tnc - magatzem
CABLE9	Cable	Escenotècnia	DIN 5 pins 2m (?)	1	Tnc - magatzem
CABLE10	Cable	Escenotècnia	DIN 5 pins 3m	1	Tnc - magatzem
CABLE11	Cable	Escenotècnia	XLR 1m	1	Tnc - magatzem
CABLE12	Cable	Escenotècnia	XLR 3m	2	Tnc - magatzem
CABLE13	Cable	Escenotècnia	XLR 3m (sense etiquetar)	1	Tnc - magatzem
CABLE14	Cable	Escenotècnia	XLR 5m	1	Tnc - magatzem
CABLE15	Cable	Escenotècnia	XLR 10m	2	Tnc - magatzem
CABLE16	Cable	Escenotècnia	XLR 10m (sense etiquetar	1	Tnc - magatzem
CABLE17	Cable	Escenotècnia	SCHUKO 3m	1	Tnc - magatzem
REGLETA	Regleta	Escenotècnia	Tripleta	1	Tnc - magatzem
CABLE18	Cable	Escenotècnia	Regleta de 10 m (rulo)	1	Tnc - magatzem
CABLE19	Cable	Escenotècnia	XLR 5m (sense etiquetar)	1	Tnc - aula escenari
TNCLEF9	Pcled	Il·luminació	Chauvet DJ	10	Carro llums
TNCLEP5	Pcled	Il·luminació	Chauvet DJ	6	Carro llums
TNCLS2	Parled	Il·luminació	Chauvet DJ	6	Lxs02
TNCLCB2	Ciclorama	Il·luminació	Chauvet DJ	4	Lxs22
TNCLTRI1	Ciclorama	Il·luminació	Stairville	2	Lxs22
TNCLLB1	Ciclorama	Il·luminació	Stairville	2	Lxs22
TNCLMH-4	Focus	Il·luminació	Stairville	4	Lxs21
TNCLTLX2	Taula de llum	Il·luminació	Avolite	1	Magatzem TNC
TNCLCSS1	Ciclorama	Il·luminació	Varytec	2	Lxs24
TNCLHL1	Ciclorama	Il·luminació	Stairville	2	Magatzem TNC
TNCLLASER1	Laser	Il·luminació	Cameo	1	Lxs20
TNCLLASER2	Focus	Il·luminació	Cameo	1	Lxs20
TNCLLASER3	Laser	Il·luminació	Laserworld	1	Lxs20
TNCLTLX3	Taula de llum	Il·luminació	LT	1	Magatzem
/-	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_2	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_3	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_4	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_5	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_6	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_7	Filtres de color	Il·luminació	Lee filter	1	Lxs22
/-_8	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_9	Filtres de color	Il·luminació	Lee filter	1	Magatzem
/-_10	Filtres de color	Il·luminació	Lee filter	2	Magatzem
/-_11	Filtres de color	Il·luminació	Rosco	1	Magatzem
RETALL	Focus	Il·luminació	Eurolite	1	Magatzem
TNCLD1	DMX	Il·luminació	Eurolite	1	Magatzem TNC
TNCLD2	DMX	Il·luminació	Eurolite	2	Magatzem TNC
STARLETTE1	PC convencional	Il·luminació	CCT	1	Magatzem TNC
SIRIOMK3	Fresnel convencional	Il·luminació	QuartzColor	1	Magatzem TNC
CANTATA	Recorte convencional	Il·luminació	Cantata	1	Magatzem TNC
TNCLROU1	Router wifi	Il·luminació	Reyee	1	Magatzem TNC
TNCLSW1	Switch gestionable	Il·luminació	TP-link	2	Aula Escenari
TNCLNODE1	Ethernet DMX node	Il·luminació	Netron	1	Magatzem TNC
TNCLP641	Par64	Il·luminació	Eurolite	6	Magatzem TNC
TNCLP56-1	Par56	Il·luminació	Eurolite	6	Lxs01
TNCLFUM1	Maquina de fum	Il·luminació	Chauvet DJ	1	Lxs21
TNCLOCYC1	Ciclorama	Il·luminació	Chauvet DJ	4	Lxs24
TRIPODEFOL	tripode follow spot	Il·luminació	Stage worx	1	bany
TNCLFL1	Follow Spot	Il·luminació	Chauvet DJ	1	Lsx25
TNCLDIM1	Dimmers	Il·luminació	Eurolight	1	Lxs24
TORRETEST	Torretes T	Il·luminació	Stage worx	1	bany
/-_12	Catàleg Lee Filters	Il·luminació	Lee filter	1	Magatzem TNC
/-_13	Lampares par56	Il·luminació	Omnilux	1	Carro llums
/-_14	Làmpades PAR CP 62	Il·luminació	Osram	1	Lxs01
TNCLQ1	Parled	Il·luminació	Chauvet DJ	6	Carro llums
TNCLORD1	Ordinador	Il·luminació	MSI	1	Magatzem
TNCLCA1	Caixetí 6 ch	Il·luminació	Alextek	3	Escenari
TNCLTIE1	Simuladors Avolite	Il·luminació	Avolite	14	Magatzem TNC
TNCLDS1	Data Stream 4	Il·luminació	Chauvet DJ	2	Magatzem TNC
77212	Gobo tropical flowers	Il·luminació	Rosco	1	Armari llums
78212	Gobo Stars7	Il·luminació	Rosco	1	Armari llums
76552	Gobo Winner	Il·luminació	Rosco	1	Armari llums
86690	Gobo vidre candelight window	Il·luminació	Rosco	1	Armari llums
188COSMETI	188 Cosmetic highlight	Il·luminació	Lee filter	1	Sala profe
DEM300	Digital Light Meter	Il·luminació	Velleman	1	Sala profe
DN94022	Kit herramientas networking	Il·luminació	Digitus	1	Sala profe
KITHERRAMI	Kit herramientas networking	Il·luminació	Digitus	1	Sala profe
TNCLFA1	Font alimentació 24V	Il·luminació	/-	1	Sala profe
TNCLDR1	Driver LED 5ch 12-24V	Il·luminació	/-	1	Sala profe
TNCLTL1	Tira LED RGBW	Il·luminació	/-	1	Sala profe
ALICATESHA	Alicates Hanlong, pilas, repuesto DYMO, tuercas, clavos, t	Taller		2	E1
MULTIMETRO	Multímetros	Taller		1	E3
PINZAAMPER	Pinza amperimétrica	Taller		1	E4
AMOLADORAS	Amoladoras, caladoras	Taller		1	E5
TALADROFUE	Taladro, fuente de alimentación CC	Taller		1	E6
SIERRAS	Sierras	Taller		2	E7
TORNAVISES	Tornavises, buscapolo, nivel	Taller		1	P1
ALICATESFO	Alicates, formones	Taller		1	P2
MUELASDECO	Muelas de corte, garlopa, cintas velcro	Taller		1	P3
MASCARILLA	Mascarillas, botiquín, coldpacks	Taller		1	P4
LLAVESFIJA	Llaves fijas, martillos, masa	Taller		1	P5
CUTTERSCIN	Cutters, cinta aislante, cinta métrica, cintas de pintor	Taller		1	P6
CAJADEHERR	Caja de herramientas, linchas	Taller		1	P7
ALARGOSREG	Alargos, regletas	Taller		1	P8
ATLASBELT	Arnés	Taller	Rock empire	4	Magatzem
ATLASUNI	Bossa	Taller	Rock empire	4	Magatzem
LB10110	Corda de seguretat	Taller	Equipo Vertical	3	Magatzem
LB10115	Corda de seguretat	Taller	Equipo Vertical	4	Magatzem
C40A	vaga d'ancoratge	Taller	Petzl	4	Magatzem
BW100LE111	Absorvedor de energía	Taller	Equipo Vertical	1	Magatzem
MOSQUETO	Mosquetó	Taller	Fixe	8	Magatzem
MALLON	Mallon	Taller	/--	10	Magatzem
Y8PLA04001	vaga d'ancoratge	Taller	canles y eslingas cyetex	1	Magatzem
GANCHO	Gancho	Taller	/--	10	Magatzem
413RFTFLN	Guants de protecció	Taller	TB Hybrid	13	Magatzem
BIZWELIONA	Xaqueta soldadura	Taller	portwest	1	Magatzem
CASCOSDEPR	Cascos de protecció	Taller	Climber	10	Magatzem
SABATESPRO	Sabates protecció	Taller	Indra S3	9	Magatzem
TNCM101	Xocolatina	Taller		11	Magatzem
TNCM105	Xocolatina	Taller		1	Magatzem
TNCM201	Polipast Cadena	Taller	Yale	2	Magatzem
TNCM203	Eslinga 1m x 1000kg	Taller		1	Magatzem
TNCM204	Eslinga 1m x 2000kg	Taller		1	Magatzem
TNCM205	Eslinga 1,5m x 1000kg	Taller		1	Magatzem
TNCM206	Eslinga 1,5m x 2000kg	Taller		1	Magatzem
TNCM207	Eslinga 1,5m x 3000kg	Taller		1	Magatzem
TNCM208	Eslinga 2m x 1000kg	Taller		1	Magatzem
TNCM209	Eslinga 2m x 2000kg	Taller		1	Magatzem
TNCM210	Eslinga 2m x 3000kg	Taller		1	Magatzem
TNCM211	Eslinga 2,5m x 1000kg	Taller		1	Magatzem
TNCM212	Eslinga 3m x 2000kg	Taller		1	Magatzem
TNCM213	Eslinga de 3m x 3000kg	Taller		1	Magatzem
TNCM214	Grapes giratories tub 50mm	Taller	Triton Blue	1	Magatzem
TNCM301	Telon boca bellut vermell 9m x 2'9m	Taller	Tossal	1	Caixa cortinatges
TNCM302	Bambalinó bellut vermell 9m x 0,4m	Taller	Tossal	1	Caixa cortinatges
TNCM303	Arlequi bellut vermell 2m x 2'9m	Taller	Tossal	1	Caixa cortinatges
TNCM304	Ciclorama téxtil 4,70 x 2,9	Taller	Tossal	1	Caixa cortinatges
TNCM305	Telón verdú negre 3m x 2,9m	Taller	Tossal	1	Caixa cortinatges
TNCM306	Tul Gobelín negre 4,7m x 2,9m	Taller	Tossal	1	Caixa cortinatges
TNCM307	Pata negre 094m x 2,9 m	Taller	Tossal	1	Caixa cortinatges
TNCM308	Bambalina negra 5,20m x 040m	Taller	Tossal	1	Caixa cortinatges
TNCM309	Ciclorama PVC blanc 4,70 x 2,9	Taller	Tossal	1	Magatzem
TNCM310	Ciclorama PVC gris 4,70 x 2,9	Taller	Tossal	1	Magatzem
TNCM311	Telons gasa bosc	Taller		1	Magatzem
TRAMSKABUK	Trams Kabuki	Taller		1	Magatzem dimmers
TNCM401	Politja nylon simple	Taller		1	Magatzem
TNCM402	Politja nylon doble	Taller		1	Magatzem
TNCM500	Terra linoleum negra 2m x 4,75m	Taller		1	Magatzem
TNCM501	Tarimes 2m x 1m (amb potes)	Taller		1	Magatzem
TNCM502	Tarimes 2m x 1m (amb tisores)	Taller		1	Magatzem
TNCM503	Potes tarima grans 0,6m	Taller		1	Magatzem
TNCM504	Potes tarima mitjanes 0,4m	Taller		1	Magatzem
TNCM505	Potes tarima petites 0,2m	Taller		1	Magatzem
TNCM506	Potes tarima especials 0,2m	Taller		1	Magatzem
TNCM507	Potes tarima especials 0,4m	Taller		1	Magatzem
TNCM508	Tiros curts (corda polipropilé)	Taller		3	Magatzem
ADAPTADORU2	Adaptador USB-C a HDMI	Vídeo		2	Magatzem TNC
G03MPK	Regleta	Taller		1	Ip44 /
SOLERA	Tripleta	Taller		1	Magatzem
MASTERPLUG	Allargo	Taller		1	Magatzem
STAYER	Mola de tall	Taller		1	Magatzem
STAYER2	Disc esmoladora	Taller		1	Magatzem
URKO	Ribot	Taller		1	Magatzem
KENSTON	Xerrac	Taller		1	Magatzem
STANLDLEY	Escairadora amb serra	Taller		1	Magatzem
BELLOTA	Martell Ebanista	Taller		1	Magatzem
TUMANPROFE	Martell de fuster	Taller		1	Magatzem
TUMAN	Maçeta de nylon	Taller		1	Magatzem
KENSTON2	Tornavís estrella	Taller		2	Magatzem
KNIPEX	Tornavís pla	Taller		3	Magatzem
KNIPEX2	Tornavís estrella	Taller		2	Magatzem
KANGTAI	Busca pols	Taller		1	Magatzem
KENSTON3	Maletí d'eines complet	Taller		1	Magatzem
RIMO	Alicates	Taller		1	Magatzem
COGEX	Enformador	Taller		4	Magatzem
DROPFORGED	Clau fixa	Taller		8	Magatzem
LOTU	Tirafondo	Taller		2	Plana estrella /
SPAX	Tirafondo	Taller		2	Z1
LOTU2	Arandela	Taller		1	Cincado /
LOTU3	Rosca (femella)	Taller		1	Cincado /
LOTU4	Cargol	Taller		1	Din 933
TORNILLERI	Tornilleria variada	Taller		1	Magatzem
AMIGMOD3	Escaire angle	Taller		1	80 mm
MASQ	Cinta de pintor	Taller		2	max 60 ºC
3M	Cinta aïllant	Taller		1	Magatzem
INDUSTRIAS	Estant classificador	Taller		2	Magatzem
MEDIDTOOLS	Cutter	Taller		1	Magatzem
STANLEYTYL	Cinta mètrica	Taller		1	Magatzem
KPS	Multímetre digital	Taller		1	Magatzem
KPS2	Pinça amperimètrica digital	Taller		1	Magatzem
DYMOLABELM	Etiquetadora	Taller		1	Magatzem
DYMO	Cartutxos	Taller		1	12mm x 7 m
CABLESYESL	Eslinga plana poliéster	Taller		2	Magatzem
KIPSTA	Bossa instantània de fred	Taller		1	Magatzem
FORCLAZFIR	Farmacional completa	Taller		1	Magatzem
KLIMAX	Mascareta	Taller		1	Magatzem
BOSCH	Medidor Làser Bosch	Taller		1	Magatzem
EDM	Llum Frontal	Taller		1	Magatzem
DCLABPOWER	Fonts alimentació	Taller		1	Magatzem
DCLABPOWER2	Font alimentació	Taller		1	Magatzem
OD600	Oscil·loscopi	Taller		1	Magatzem
JTJDS6600	Generador de funcions	Taller		1	Magatzem
CAIXESDEPR	Caixes de proteccions electriques	Taller		1	Magatzem
MOTORTRIFA	Motor Trifàsic 2,2kw 3cv 1500rpm	Taller		1	Magatzem
TMID18230V	Arranques directes motors trifàsics	Taller		1	Magatzem
KPSMT440	Multímetre	Taller		1	Magatzem
MY63	Multímetre	Taller		1	Magatzem
KPSPA10	Pinça amperimètrica	Taller		1	Magatzem`;
const MALETES = {
  "MAL-CAM": { nom: "Maleta Càmera Blackmagic Cinema", marca: "Blackmagic", unitats: 3 },
  "MAL-SO": { nom: "Maleta So (microfonia)", marca: "Varis", unitats: 3 },
  "MAL-LED": { nom: "Maleta Llums (panells LED)", marca: "Godox", unitats: 3 },
  "MAL-SONY": { nom: "Maleta Càmera Sony a7s II", marca: "Sony", unitats: 1 },
  "MAL-DJ": { nom: "Maleta DJ (controladora, auriculars i cablejat)", marca: "Varis", unitats: 1 },
  "MAL-PROD": { nom: "Maleta Producció Musical (targeta de so, micro, auriculars)", marca: "Varis", unitats: 1 },
};
const CODIS_BARRES = { "ALPHA6700I": "8806094758122", "ZOOMH5": "4515260019177", "FLX4-01": "4988001234567" };
// Incidències d'exemple (a la versió real vindrien de l'historial de devolucions)
const INCIDENCIES_DEMO = {
  "HCX2000": { estat: "Reparació", incidencia: { tipus: "trencat", data: "2026-08-27", per: "Marc Riu", nota: "Pendent de pressupost del servei tècnic." } },
  "EOSR100": { estat: "Perdut", incidencia: { tipus: "perdut", data: "2026-08-25", per: "Grup 2n AV", nota: "" } },
};
const MATERIAL_SEED = [
  ...Object.entries(MALETES).map(([codi, m]) => ({ codi, nom: m.nom, cat: "Maletes préstec", marca: m.marca, unitats: m.unitats, ubic: "Magatzem AV", estat: "Disponible", maleta: true, codiBarres: "" })),
  ...INVENTARI_TSV.trim().split("\n").map((l) => {
    const [codi, nom, cat, marca, unitats, ubic] = l.split("\t");
    return { codi, nom, cat, marca: marca || "—", unitats: +unitats || 1, ubic: ubic || "Magatzem", estat: "Disponible", codiBarres: CODIS_BARRES[codi] || "", ...(INCIDENCIES_DEMO[codi] || {}) };
  }),
];

const ESPAIS_SEED = [
  { nom: "Auditori", equipament: "Pantalla LED 7×3, PA Amate, il·luminació LED, motors" },
  { nom: "Taller", equipament: "Escenotècnia, eines" },
  { nom: "Realització ISA0", equipament: "Mescladora ATEM, monitoratge" },
  { nom: "Plató Audiovisual", equipament: "Studio Cameras, croma, il·luminació" },
  { nom: "Estudi So", equipament: "Cabina, taula de so" },
  { nom: "Pòdcast", equipament: "Micròfons, taula, càmeres" },
  { nom: "Locutori 01", equipament: "Cabina de locució" },
  { nom: "Locutori 02", equipament: "Cabina de locució" },
  { nom: "Locutori 03", equipament: "Cabina de locució" },
  { nom: "Tècnica Vocal", equipament: "Piano, equip de so" },
  { nom: "Espectacles", equipament: "Escenari, il·luminació" },
  { nom: "Música Digital + Davinci", equipament: "Estacions d'edició" },
  { nom: "Producció", equipament: "Aula informàtica" },
  { nom: "Teoria TAT", equipament: "Aula teòrica" },
  { nom: "Polivalent 01", equipament: "Equip DJ Pioneer" },
  { nom: "1r BTX AV", equipament: "Aula de grup" },
  { nom: "2n BTX AV", equipament: "Aula de grup" },
  { nom: "1r VDJ", equipament: "Aula de grup" },
  { nom: "2n VDJ", equipament: "Aula de grup" },
  { nom: "1r BTX Escènic", equipament: "Aula de grup" },
  { nom: "2n BTX Escènic", equipament: "Aula de grup" },
  { nom: "Polivalent 02", equipament: "Espai diàfan", foraHorari: true, responsable: "rgranel@itaeb.cat" },
  { nom: "Moviment (planta baixa)", equipament: "Terra tècnic, miralls", foraHorari: true, responsable: "mmanyoses@itaeb.cat" },
  { nom: "Locutori_02", equipament: "Cabina de locució", foraHorari: true, responsable: "nsole@itaeb.cat" },
  { nom: "Locutori_03", equipament: "Backline, PA, pianos", foraHorari: true },
];

// Franges dels protocols 26-27, partides en blocs d'1 h 30 min.
// La nota recorda l'antelació mínima que demana cada protocol.
const ANTELACIO_DIES = 7;
const NOTA_PROTO = `Cal demanar-ho amb ${ANTELACIO_DIES} dies d'antelació com a mínim.`;
const blocs = (dia, ini, fi) => {
  const m = (h) => +h.slice(0, 2) * 60 + +h.slice(3, 5);
  const hhmm = (x) => String(Math.floor(x / 60)).padStart(2, "0") + ":" + String(x % 60).padStart(2, "0");
  const a = m(ini), b = m(fi), d = b - a;
  // Blocs de 90 min; si l'últim tros és de menys de 45 min, s'afegeix a l'anterior
  const n = Math.max(1, Math.floor(d / 90) + (d % 90 >= 45 ? 1 : 0));
  return Array.from({ length: n }, (_, i) => ({ dia, ini: hhmm(a + i * 90), fi: i === n - 1 ? fi : hhmm(a + (i + 1) * 90) }));
};
const PROTOCOLS = {
  "Moviment (planta baixa)": { max: 15, nota: NOTA_PROTO, slots: [
    ...blocs("Dilluns", "15:00", "21:00"), ...blocs("Dimarts", "15:00", "21:00"), ...blocs("Dimecres", "15:00", "18:00"), ...blocs("Dijous", "11:30", "14:00") ] },
  "Polivalent 02": { max: 10, nota: NOTA_PROTO, slots: [
    ...blocs("Dilluns", "15:00", "21:00"), ...blocs("Dimarts", "15:00", "21:00"), ...blocs("Divendres", "08:00", "12:00") ] },
  "Locutori_02": { max: 6, nota: NOTA_PROTO, slots: [
    ...blocs("Dimarts", "08:00", "11:00"), ...blocs("Dimarts", "15:00", "21:00"), ...blocs("Dimecres", "16:00", "21:00") ] },
};

const HORARI_LECTIU = [
  { espai: "Plató Audiovisual", dia: "Dilluns", ini: "09:00", fi: "10:50", label: "Presa i edició d'imatge · 1r AV" },
  { espai: "Plató Audiovisual", dia: "Dijous", ini: "11:20", fi: "13:15", label: "Realització · 2n AV" },
  { espai: "Auditori", dia: "Dilluns", ini: "16:00", fi: "17:50", label: "Il·luminació espectacles · AE" },
  { espai: "Polivalent 01", dia: "Dimarts", ini: "12:20", fi: "14:10", label: "So en directe · DJ" },
  { espai: "Estudi So", dia: "Dilluns", ini: "08:00", fi: "10:50", label: "Enregistrament · 2n Sono" },
];

const PROFES_NOMS = ["Klaudia Álvarez", "Albert Anglada", "David Anguera", "David Arnaiz", "Paloma Bañuls", "Joana Castellano", "Mireia Cequiel", "Mercedes Collado", "Toni Contreras", "Eva Cruces", "Mireia Devesa", "Òscar Fernández", "Laura Fité", "Miguel Giménez", "Ada González", "Roger Granel", "Mònica Hernández", "Carmen Jiménez", "David Llamas", "Roberto López", "Meritxell Manyoses", "Albert Martí", "Anna Maria Martínez", "Álex Moreno", "Mònica Moreno", "Mariona Naudín", "David Pagès", "Joan Pedroche", "Tanit Plana", "Míriam Prieto", "Baldesca Punter", "Inma Redón", "Jaume Ricart", "Francesco Sinopoli", "Núria Solé", "Natalia Uviña", "Rubén Ventura", "Albert Villalbí", "Isabel Yuste"];
// Opció fixa per als préstecs que no són de cap assignatura (projectes personals).
// No es desa a la taula d'assignatures: sempre hi és i no es pot esborrar sense voler.
const TREBALL_PERSONAL = "Treball personal";
const PROFES = PROFES_NOMS.map((n) => ({ nom: n, email: correuDe(n) }));
// Només per al MODE DEMO: permet provar l'aplicació des de diferents persones,
// inclòs el professorat responsable dels espais fora d'horari.
const DEMO_PERSONES = [
  { rol: "Professor", nom: "Mireia Devesa", email: correuDe("Mireia Devesa") },
  { rol: "Professora", nom: "Meritxell Manyoses", email: "mmanyoses@itaeb.cat", espai: "Moviment", rolReal: "Professor" },
  { rol: "Professor", nom: "Roger Granel", email: "rgranel@itaeb.cat", espai: "Polivalent 02" },
  { rol: "Professora", nom: "Núria Solé", email: "nsole@itaeb.cat", espai: "Locutori_02", rolReal: "Professor" },
  { rol: "Alumne", nom: "Laia Ferrer", email: "laia.ferrer@itaeb.cat" },
  { rol: "Alumne", nom: "Alumnat en pràctiques", email: "afelipe.alum.practiques@itaeb.cat", espai: "consulta general", veuTot: true },
  { rol: "Consergeria", nom: "Consergeria", email: "consergeria@itaeb.cat" },
  { rol: "Administrador", nom: "Direcció tècnica", email: "direccio@itaeb.cat" },
].map((p) => ({ ...p, rol: p.rolReal || p.rol, etiqueta: p.rol }));
const ASSIGNATURES = ["Presa i edició digital d'imatge", "Creació Fotogràfica i Cinema", "Comunicació Audiovisual", "Projecte Audiovisual 2n BXT", "Realització", "Il·luminació", "So en directe", "Tècnica vocal", "Maquillatge", "Escenografia", "Moviment", "Tecnologia I", "Dibuix Tècnic I", "Música i comunicació"];
const ALUMNES_SEED = [
  { nom: "Laia Ferrer", email: "laia.ferrer@itaeb.cat", grup: "1r BTX AV" },
  { nom: "Marc Riu", email: "marc.riu@itaeb.cat", grup: "2n BTX AV" },
  { nom: "Aina Roca", email: "aina.roca@itaeb.cat", grup: "1r VDJ" },
  { nom: "Pau Grau", email: "pau.grau@itaeb.cat", grup: "2n VDJ" },
  { nom: "Júlia Serra", email: "julia.serra@itaeb.cat", grup: "1r BTX Escènic" },
  { nom: "Nil Camps", email: "nil.camps@itaeb.cat", grup: "2n BTX Escènic" },
];
const nomsDe = (llista) => llista.map((p) => (typeof p === "string" ? p : p.nom));

let _id = 100;
const nextId = () => ++_id;
const pad = (n) => String(n).padStart(2, "0");
const isoOf = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const avui = () => isoOf(new Date());
function weekDates(baseIso) {
  const d = new Date(baseIso + "T00:00:00"); const off = (d.getDay() + 6) % 7;
  const mon = new Date(d); mon.setDate(d.getDate() - off);
  return [0, 1, 2, 3, 4, 5, 6].map((i) => { const x = new Date(mon); x.setDate(mon.getDate() + i); return isoOf(x); });
}
// Primera data d'aquest dia de la setmana, com a mínim d'aquí a `minDies` dies
function nextDateForDay(diaIdx, minDies = 0) {
  const t = new Date(avui() + "T00:00:00");
  for (let i = minDies; i < minDies + 14; i++) { const x = new Date(t); x.setDate(t.getDate() + i); if (((x.getDay() + 6) % 7) === diaIdx) return isoOf(x); }
  return avui();
}
const solapa = (aI, aF, bI, bF) => aI < bF && aF > bI;
const esActiva = (r) => ["pendent", "confirmada", "prestec"].includes(r.estat);
const finDe = (r) => r.dataFi || r.data;
// Dues reserves xoquen si els seus intervals de temps reals es trepitgen: del
// dia i hora de recollida al dia i hora de retorn. Abans, si una de les dues
// era de diversos dies, xocava tot el període sencer encara que les hores no
// es toquessin: la maleta tornada dilluns a les 09:00 sortia ocupada a les 11.
const instant = (d, h) => `${d}T${h}`;
function xoca(r, ini, fi, hIni, hFi) {
  return instant(r.data, r.ini) < instant(fi, hFi) && instant(ini, hIni) < instant(finDe(r), r.fi);
}
const diaMes = (iso) => (+iso.slice(8)) + "/" + (+iso.slice(5, 7));
const esMultidia = (r) => finDe(r) > r.data;
// Franja horària que ocupa una reserva en un dia concret del seu període.
// Un préstec de divendres 18:00 a dilluns 09:00 ocupa el divendres des de les
// 18:00, el cap de setmana sencer, i el dilluns fins a les 09:00.
function horesDelDia(r, dia) {
  const fin = finDe(r);
  if (dia === r.data && dia === fin) return [r.ini, r.fi];
  if (dia === r.data) return [r.ini, "24:00"];
  if (dia === fin) return ["00:00", r.fi];
  return ["00:00", "24:00"];
}
// Una reserva de diversos dies es marca una sola vegada per dia —a l'hora de
// recollida el primer dia i a primera hora la resta— per no omplir la graella.
function ancoraDelDia(r, dia) {
  const desde = dia === r.data ? r.ini : "00:00";
  const f = FRANGES.find((x) => !x.pati && !x.migdia && x.fi > desde);
  return (f || FRANGES[0]).ini;
}
// Si aquesta reserva s'ha de dibuixar en aquesta cel·la de la graella
function marcaEn(r, dia, f) {
  if (!dia) return solapa(r.ini, r.fi, f.ini, f.fi);
  if (esMultidia(r)) return ancoraDelDia(r, dia) === f.ini;
  const [a, b] = horesDelDia(r, dia);
  return solapa(a, b, f.ini, f.fi);
}
// Comprova dates i hores abans d'enviar-ho a la base de dades.
// Si la reserva ocupa més d'un dia, l'hora de retorn pot ser anterior a la de
// recollida (p. ex. maletes: divendres 18:00 → dilluns 09:00). Si és d'un sol
// dia, l'hora de fi ha de ser posterior a la d'inici.
function errorDeDates({ data, dataFi, ini, fi }) {
  if (!data || !ini || !fi) return "Cal indicar la data i les hores.";
  const fin = dataFi || data;
  if (fin < data) return "La data de retorn no pot ser anterior a la de recollida.";
  if (fin === data && fi <= ini) return "En una reserva d'un sol dia, l'hora de fi ha de ser posterior a la d'inici. Si la vols per a més d'un dia, canvia «Fins al dia».";
  return null;
}
// Una reserva nova no pot començar en una data passada
function errorDataPassada(data) {
  return data && data < avui() ? "No es pot reservar en una data passada." : null;
}
const NOM_DIA = (iso) => DIES_SETMANA[(new Date(iso + "T00:00:00").getDay() + 6) % 7];
// Validació d'una reserva d'espai abans d'enviar-la. Torna el text de l'error o null.
// Espais fora d'horari: la data ha de caure el dia de la franja triada, i
// l'alumnat ha de respectar l'antelació del protocol. Dins d'horari: no pot
// trepitjar una classe. En tots dos casos, ni festius ni franges ja demanades.
function errorEspai({ espai, fora, slot, max, data, ini, fi, persones, esAlumne, reserves = [], horari = [], ignoraId, permetPassat = false }) {
  if (!data) return "Cal indicar la data.";
  if (!permetPassat) { const passada = errorDataPassada(data); if (passada) return passada; }
  if (!ini || !fi || fi <= ini) return "L'hora de fi ha de ser posterior a la d'inici.";
  const f = festiu(data);
  if (f) return `El ${dfmt(data)} no es pot reservar: ${f.label.replace(/\.$/, "").toLowerCase()}.`;
  const dia = NOM_DIA(data);
  if (fora) {
    if (slot && dia !== slot.dia) return `Aquesta franja és de ${slot.dia.toLowerCase()}: el ${dfmt(data)} és ${dia.toLowerCase()}. Tria un ${slot.dia.toLowerCase()}.`;
    if (esAlumne) {
      const minim = addDaysIso(avui(), ANTELACIO_DIES);
      if (data < minim) return `Cal demanar-ho amb ${ANTELACIO_DIES} dies d'antelació: com a aviat, el ${dfmt(minim)}.`;
    }
    const p = +persones;
    if (!Number.isInteger(p) || p < 1) return "Indica quantes persones hi haurà (com a mínim 1).";
    if (max && p > max) return `Com a màxim hi poden anar ${max} persones.`;
  } else {
    const classe = horari.find((h) => h.espai === espai && h.dia === dia && solapa(h.ini, h.fi, ini, fi));
    if (classe) return `A aquesta hora hi ha classe a ${espai} (${classe.label}, ${classe.ini}–${classe.fi}).`;
  }
  const ja = reserves.find((r) => r.tipus === "espai" && r.ref === espai && r.id !== ignoraId && esActiva(r) && xoca(r, data, data, ini, fi));
  if (ja) return `Aquesta franja ja està demanada (${ja.sol}, ${ja.ini}–${ja.fi}).`;
  return null;
}

// Unitats ocupades de cada material dins d'un període
function ocupacioPeriode(reserves, ini, fi, hIni, hFi) {
  const idx = new Map();
  for (const r of reserves)
    if (r.tipus === "material" && esActiva(r) && xoca(r, ini, fi, hIni, hFi))
      idx.set(r.ref, (idx.get(r.ref) || 0) + (r.quantitat || 1));
  return idx;
}

const CURS = { ini: "2026-09-08", fi: "2027-06-21" };
const VACANCES = [
  { ini: "2026-12-22", fi: "2027-01-07", label: "Nadal" },
  { ini: "2027-03-20", fi: "2027-03-29", label: "Setmana Santa" },
];
const FESTIUS = {
  "2026-09-11": "Diada", "2026-09-24": "La Mercè", "2026-10-12": "Festa nacional",
  "2026-10-30": "Lliure disp.", "2026-12-07": "Lliure disp.", "2026-12-08": "Immaculada",
  "2027-05-17": "2a Pasqua",
};
const MESOS = ["gen", "feb", "març", "abr", "maig", "juny", "jul", "ag", "set", "oct", "nov", "des"];
const dfmt = (iso) => `${+iso.slice(8)} ${MESOS[+iso.slice(5, 7) - 1]}`;
// «5 des · 09:00–10:50» o, si és de diversos dies, «5 des 18:20 → 8 des 09:00»
const rangDates = (r) => (finDe(r) > r.data ? `${dfmt(r.data)} ${r.ini} → ${dfmt(finDe(r))} ${r.fi}` : `${dfmt(r.data)} · ${r.ini}–${r.fi}`);
function mondayOf(iso) { const d = new Date(iso + "T00:00:00"); const off = (d.getDay() + 6) % 7; d.setDate(d.getDate() - off); return isoOf(d); }
function addDaysIso(iso, n) { const d = new Date(iso + "T00:00:00"); d.setDate(d.getDate() + n); return isoOf(d); }
const clampSetmana = (iso) => { const m = mondayOf(iso), lo = mondayOf(CURS.ini), hi = mondayOf(CURS.fi); return m < lo ? lo : m > hi ? hi : m; };
const INICI_SETMANA = clampSetmana(avui());
function setmanesFinsFiCurs(dataIni) {
  const out = []; if (!dataIni) return out;
  for (let d = dataIni; d <= CURS.fi; d = addDaysIso(d, 7)) if (!festiu(d)) out.push(d);
  return out;
}
function festiu(iso) {
  if (iso < CURS.ini || iso > CURS.fi) return { label: "Fora de curs", tipus: "fora" };
  for (const v of VACANCES) if (iso >= v.ini && iso <= v.fi) return { label: v.label, tipus: "vac" };
  if (FESTIUS[iso]) return { label: FESTIUS[iso], tipus: FESTIUS[iso].startsWith("Lliure") ? "lliure" : "festiu" };
  return null;
}

function reservesDemo(setmana) {
  // Correu de qui demana: fa falta per saber qui pot editar o anul·lar cada reserva
  const correus = {
    "Laia Ferrer": "laia.ferrer@itaeb.cat", "Marc Riu": "marc.riu@itaeb.cat",
    "Aina Roca": "aina.roca@itaeb.cat", "Pau Grau": "pau.grau@itaeb.cat",
    "Júlia Serra": "julia.serra@itaeb.cat", "Nil Camps": "nil.camps@itaeb.cat",
    "Alumnat en pràctiques": "afelipe.alum.practiques@itaeb.cat",
  };
  const amb = (r) => ({ ...r, solEmail: r.solEmail || correus[r.sol] || correuDe(r.sol) });
  return [
    { id: nextId(), tipus: "material", ref: "SONY-A67", refNom: "Sony a6700", quantitat: 1, sol: "Laia Ferrer", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Presa i edició digital d'imatge", data: setmana[0], torn: "mati", ini: "09:00", fi: "10:50", motiu: "Reportatge", estat: "pendent" },
    { id: nextId(), tipus: "material", ref: "FLX4", refNom: "Controladora DDJ-FLX4", quantitat: 4, sol: "Toni Contreras", rol: "Professor", assignatura: "So en directe", data: setmana[1], torn: "mati", ini: "12:20", fi: "14:10", motiu: "Classe DJ", estat: "confirmada" },
    { id: nextId(), tipus: "material", ref: "ZOOM-H5", refNom: "Zoom H5", quantitat: 2, sol: "Núria Solé", rol: "Professor", assignatura: "Comunicació Audiovisual", data: setmana[3], torn: "tarda", ini: "16:00", fi: "17:50", motiu: "So directe", estat: "confirmada" },
    { id: nextId(), tipus: "espai", ref: "Moviment (planta baixa)", refNom: "Moviment (planta baixa)", persones: 8, sol: "Júlia Serra", solEmail: "julia.serra@itaeb.cat", rol: "Alumne", data: setmana[0], torn: "tarda", ini: "15:00", fi: "16:30", motiu: "Assaig coreografia", estat: "pendent", foraHorari: true },
    { id: nextId(), tipus: "espai", ref: "Locutori_02", refNom: "Locutori_02", persones: 3, sol: "Nil Camps", solEmail: "nil.camps@itaeb.cat", rol: "Alumne", data: setmana[2], torn: "tarda", ini: "16:00", fi: "17:30", motiu: "Gravació pòdcast", estat: "pendent", foraHorari: true },
    // Préstec de cap de setmana: es recull divendres a la tarda i es torna dilluns al matí
    { id: nextId(), tipus: "material", ref: "MAL-SONY", refNom: "Maleta Càmera Sony a7s II", quantitat: 1, sol: "Pau Grau", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Realització", data: setmana[4], dataFi: addDaysIso(setmana[4], 3), torn: "tarda", ini: "18:20", fi: "09:00", motiu: "Projecte personal", estat: "confirmada", foraHorari: true },
    { id: nextId(), tipus: "material", ref: "STUDIO-G2", refNom: "Blackmagic Studio Camera 4K Plus G2", quantitat: 1, sol: "Pau Grau", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Realització", data: setmana[1], torn: "mati", ini: "11:20", fi: "13:15", motiu: "Pràctica plató", estat: "pendent", origen: "escaneig", lot: "Ldemo" },
    { id: nextId(), tipus: "material", ref: "ZOOM-H5", refNom: "Zoom H5", quantitat: 2, sol: "Pau Grau", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Realització", data: setmana[1], torn: "mati", ini: "11:20", fi: "13:15", motiu: "Pràctica plató", estat: "pendent", origen: "escaneig", lot: "Ldemo" },
    { id: nextId(), tipus: "material", ref: "TRIP-MK290", refNom: "Trípode Manfrotto MK290", quantitat: 1, sol: "Pau Grau", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Realització", data: setmana[1], torn: "mati", ini: "11:20", fi: "13:15", motiu: "Pràctica plató", estat: "pendent", origen: "escaneig", lot: "Ldemo" },
    { id: nextId(), tipus: "material", ref: "ZOOMH5", refNom: "Zoom H5", quantitat: 1, sol: "Aina Roca", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Comunicació Audiovisual", data: setmana[0], torn: "mati", ini: "09:00", fi: "10:50", motiu: "Enregistrament exterior", estat: "prestec" },
    { id: nextId(), tipus: "material", ref: "ALPHA6700I", refNom: "Sony a6700", quantitat: 1, sol: "Aina Roca", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Comunicació Audiovisual", data: setmana[0], torn: "mati", ini: "09:00", fi: "10:50", motiu: "Enregistrament exterior", estat: "prestec", lot: "Lpres" },
    { id: nextId(), tipus: "material", ref: "BGM113A", refNom: "Blackmagic Pocket Cinema 4K", quantitat: 1, sol: "Aina Roca", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Comunicació Audiovisual", data: setmana[0], torn: "mati", ini: "09:00", fi: "10:50", motiu: "Enregistrament exterior", estat: "prestec", lot: "Lpres" },
    { id: nextId(), tipus: "material", ref: "TRIP-MK290", refNom: "Trípode Manfrotto MK290", quantitat: 1, sol: "Alumnat en pràctiques", rol: "Alumne", professor: "Mireia Devesa", assignatura: "Realització", data: setmana[2], torn: "mati", ini: "09:00", fi: "10:50", motiu: "Suport a consergeria", estat: "pendent" },
  ].map(amb);
}

export default function App() {
  const [sessio, setSessio] = useState(DEMO ? false : null);
  const [email, setEmail] = useState(DEMO ? DEMO_PERSONES[0].email : "");
  // Permís de consulta general: veu totes les reserves, però no en pot tocar cap
  const [veuTot, setVeuTot] = useState(false);
  const [protocols, setProtocols] = useState(DEMO ? PROTOCOLS : {});
  const [horari, setHorari] = useState(DEMO ? HORARI_LECTIU : []);
  const [assigProfs, setAssigProfs] = useState({});
  const [carregant, setCarregant] = useState(false);
  const [errorBD, setErrorBD] = useState("");
  const [intentCarrega, setIntentCarrega] = useState(0);
  const [rol, setRol] = useState("Professor");
  const [usuari, setUsuari] = useState("Mireia Devesa");
  const [vista, setVista] = useState("inici");
  const [material, setMaterial] = useState(DEMO ? MATERIAL_SEED : []);
  const [espais, setEspais] = useState(DEMO ? ESPAIS_SEED : []);
  const [profes, setProfes] = useState(DEMO ? PROFES : []);
  const [alumnes, setAlumnes] = useState(DEMO ? ALUMNES_SEED : []);
  const [assignatures, setAssignatures] = useState(DEMO ? ASSIGNATURES : []);
  const setmana = weekDates(INICI_SETMANA);
  const [reserves, setReserves] = useState(DEMO ? reservesDemo(setmana) : []);
  const [toast, setToast] = useState(null);
  const [scan, setScan] = useState("");
  const [editRes, setEditRes] = useState(null);
  const [staff, setStaff] = useState([]);
  // Un sol temporitzador: abans, el d'un avís anterior esborrava el següent abans d'hora
  const toastT = useRef(0);
  const notifica = useCallback((msg) => {
    setToast(msg); clearTimeout(toastT.current);
    toastT.current = setTimeout(() => setToast(null), Math.max(3200, String(msg).length * 55));
  }, []);

  // Sessió real amb Supabase (fora del mode demo)
  useEffect(() => {
    if (DEMO) return;
    return onSessio(async (s) => {
      if (!s) { setSessio(false); return; }
      const correu = s.user.email || "";
      setEmail(correu);
      const md = s.user.user_metadata || {};
      const nomGoogle = md.full_name || md.name || "";
      try {
        const p = await db.perfil(correu, nomGoogle);
        setUsuari(p.nom); setRol(p.rol); setVeuTot(!!p.veuTot);
      } catch (e) { setUsuari(nomGoogle || correu); setRol("Alumne"); setVeuTot(false); }
      setSessio(true);
    });
  }, []);

  // Càrrega de les dades del centre
  useEffect(() => {
    if (DEMO || sessio !== true) return;
    let viu = true;
    setCarregant(true);
    db.carregaTot()
      .then((d) => {
        if (!viu) return;
        setMaterial(d.material); setEspais(d.espais); setProtocols(d.protocols);
        setAssignatures(d.assignatures); setProfes(d.profes); setAlumnes(d.alumnes);
        setReserves(d.reserves); setHorari(d.horari || []); setAssigProfs(d.assigProfs || {}); setStaff(d.staff || []); setErrorBD("");
      })
      .catch((e) => viu && setErrorBD(e.message || "No s'han pogut carregar les dades."))
      .finally(() => viu && setCarregant(false));
    return () => { viu = false; };
  }, [sessio, intentCarrega]);

  // Torna a llegir de la base de dades el que pot haver canviat. Si falla, es diu.
  const refresca = async () => {
    if (DEMO) return;
    try { const d = await db.carregaTot(); setMaterial(d.material); setReserves(d.reserves); setErrorBD(""); }
    catch (e) { setErrorBD(e.message || "No s'han pogut recarregar les dades."); }
  };

  // Correu del professor/a responsable de l'espai d'una reserva fora d'horari
  const responsableDe = (ref) => (espais.find((e) => e.nom === ref) || {}).responsable || "";
  const nomDe = (correu) => (profes.find((p) => p.email === correu) || {}).nom || correu;
  const potAprovar = (r) => {
    if (rol === "Administrador") return true;
    // Els espais fora d'horari els valida el professorat responsable de l'espai,
    // no pas consergeria. La base de dades ho torna a comprovar.
    if (r.tipus === "espai" && r.foraHorari) return email === responsableDe(r.ref);
    if (r.tipus === "espai" && (rol === "Consergeria" || rol === "Professor")) return true;
    if (r.tipus === "material" && (rol === "Professor" || (rol === "Consergeria" && r.origen === "escaneig"))) return true;
    return false;
  };
  // L'alumnat només pot modificar o anul·lar les seves pròpies reserves. Qui té
  // permís de consulta general en veu moltes més: les obre en mode lectura.
  const potEditarReserva = (r) => rol !== "Alumne" || r.solEmail === email;
  // Una reserva neix confirmada només si qui la fa també la podria validar
  const estatInicial = (nova) => {
    if (rol === "Administrador") return "confirmada";
    if (nova.tipus === "espai" && nova.foraHorari) return email === responsableDe(nova.ref) ? "confirmada" : "pendent";
    if (nova.tipus === "espai" && (rol === "Professor" || rol === "Consergeria")) return "confirmada";
    if (nova.tipus === "material" && rol === "Professor") return "confirmada";
    return "pendent";
  };
  const pendents = reserves.filter((r) => r.estat === "pendent");
  // Només el material es presta i es retorna; un espai aprovat queda confirmat
  const enPrestec = reserves.filter((r) => r.estat === "prestec" && r.tipus === "material");
  const pendentsMeus = pendents.filter(potAprovar);
  const prestecMeus = enPrestec.filter(potAprovar);
  // En aprovar, el material passa a «en préstec» (es recull i s'ha de retornar);
  // un espai passa a «confirmada». Abans els espais també anaven a préstec i
  // sortien a la llista de devolucions esperant que algú els «retornés».
  const estatAprovat = (r) => (r && r.tipus === "material" ? "prestec" : "confirmada");
  const resolReserva = async (id, estat) => {
    const r0 = reserves.find((x) => x.id === id);
    const e = estat === "confirmada" ? estatAprovat(r0) : estat;
    setReserves((rs) => rs.map((r) => (r.id === id ? { ...r, estat: e } : r)));
    notifica(e === "prestec" ? "Aprovada. Queda en préstec fins que es registri la devolució."
      : e === "confirmada" ? "Aprovada. La reserva queda confirmada."
      : "Sol·licitud rebutjada.");
    if (!DEMO) { try { await db.canviaEstat([id], e); } catch (err) { notifica("No s'ha desat: " + err.message); refresca(); } }
  };
  const registrarRetorn = async (ids, resultat, motiuInc = "") => {
    setReserves((rs) => rs.map((r) => (ids.includes(r.id) ? { ...r, estat: resultat, retornat: avui(), motiuIncidencia: motiuInc } : r)));
    if (!DEMO) {
      try {
        // El trigger de la base de dades ja posa el material en Reparació o Perdut
        await db.canviaEstat(ids, resultat, { retornat: avui(), motiu_incidencia: motiuInc || null });
        refresca();
      } catch (err) { notifica("No s'ha desat: " + err.message); refresca(); return; }
    }
    if (resultat === "retornada") notifica(`Devolució correcta registrada (${ids.length}).`);
    else {
      const afectats = reserves.filter((r) => ids.includes(r.id) && r.tipus === "material");
      const refs = afectats.map((r) => r.ref);
      const nouEstat = resultat === "trencat" ? "Reparació" : "Perdut";
      const inc = { estat: nouEstat, incidencia: { tipus: resultat, data: avui(), per: afectats[0] ? afectats[0].sol : "", nota: motiuInc } };
      setMaterial((ms) => ms.map((m) => (refs.includes(m.codi) ? { ...m, ...inc } : m)));
      notifica(resultat === "trencat" ? "Marcat com a trencat: passa a Reparació." : "Marcat com a desaparegut: passa a Perdut.");
    }
  };
  const resolMolts = async (ids, estat) => {
    const e = estat === "confirmada" ? estatAprovat(reserves.find((x) => x.id === ids[0])) : estat;
    setReserves((rs) => rs.map((r) => (ids.includes(r.id) ? { ...r, estat: e } : r)));
    notifica(e === "prestec" ? `Llista aprovada (${ids.length} ítems). En préstec fins a la devolució.` : e === "confirmada" ? `Llista aprovada (${ids.length} ítems).` : `Llista rebutjada (${ids.length} ítems).`);
    if (!DEMO) { try { await db.canviaEstat(ids, e); } catch (err) { notifica("No s'ha desat: " + err.message); refresca(); } }
  };
  const updateReserva = async (id, patch) => {
    const errDates = errorDeDates(patch);
    if (errDates) { notifica(errDates); return false; }
    const r0 = reserves.find((x) => x.id === id);
    if (r0 && r0.tipus === "espai") {
      const err = errorEspai({ espai: patch.ref || r0.ref, fora: false, data: patch.data, ini: patch.ini, fi: patch.fi, reserves, horari: [], ignoraId: id, permetPassat: true });
      if (err) { notifica(err); return false; }
    }
    if (r0 && r0.tipus === "material") {
      const m = material.find((x) => x.codi === r0.ref);
      const ocup = ocupacioPeriode(reserves.filter((x) => x.id !== id), patch.data, patch.dataFi || patch.data, patch.ini, patch.fi).get(r0.ref) || 0;
      if (m && esActiva(r0) && (patch.quantitat || 1) + ocup > m.unitats) { notifica(`De ${m.nom} només en queden ${Math.max(0, m.unitats - ocup)} lliures en aquestes dates.`); return false; }
    }
    const abans = reserves;
    setReserves((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r)));
    if (DEMO) { notifica("Reserva actualitzada."); return true; }
    try { await db.actualitzaReserva(id, patch); notifica("Reserva actualitzada."); return true; }
    catch (err) { setReserves(abans); notifica("No s'ha desat: " + err.message); refresca(); return false; }
  };
  const anularReserva = async (id) => {
    const abans = reserves;
    setReserves((rs) => rs.map((r) => (r.id === id ? { ...r, estat: "anul·lada" } : r)));
    setEditRes(null);
    if (DEMO) return notifica("Reserva anul·lada.");
    try { await db.canviaEstat([id], "anul·lada"); notifica("Reserva anul·lada."); }
    catch (err) { setReserves(abans); notifica("No s'ha anul·lat: " + err.message); refresca(); }
  };
  const crearReserva = async (nova) => {
    const errDates = errorDeDates(nova) || errorDataPassada(nova.data);
    if (errDates) { notifica(errDates); return false; }
    if (nova.periodica) return crearReservaPeriodica(nova);
    const estat = estatInicial(nova);
    const r = { ...nova, id: nextId(), sol: usuari, solEmail: email, rol, estat };
    setReserves((rs) => [r, ...rs]);
    const missatge = estat === "confirmada" ? "Reserva confirmada."
      : nova.tipus === "espai" && nova.foraHorari && responsableDe(nova.ref)
        ? `Sol·licitud enviada a ${nomDe(responsableDe(nova.ref))}, responsable de l'espai.`
        : "Sol·licitud enviada. Pendent d'aprovació.";
    // Es queda a la mateixa pestanya. Abans saltava a «Reserva d'espais», que
    // l'alumnat no té: es quedava amb la pantalla en blanc.
    if (DEMO) { notifica(missatge); return true; }
    try { const [creada] = await db.creaReserves([r]); setReserves((rs) => rs.map((x) => (x.id === r.id ? creada : x))); notifica(missatge); return true; }
    catch (err) { setReserves((rs) => rs.filter((x) => x.id !== r.id)); notifica("No s'ha enviat: " + err.message); return false; }
  };
  const crearReservaPeriodica = async (nova) => {
    const estat = estatInicial(nova);
    const ocupada = (d) => reserves.some((r) => r.tipus === "espai" && r.ref === nova.ref && r.data === d && esActiva(r) && solapa(r.ini, r.fi, nova.ini, nova.fi));
    const dates = setmanesFinsFiCurs(nova.data);
    const lliures = dates.filter((d) => !ocupada(d));
    const saltades = dates.length - lliures.length;
    if (!lliures.length) return notifica("Totes les setmanes d'aquesta franja ja estan ocupades.");
    const lot = DEMO ? "L" + nextId() : (crypto.randomUUID ? crypto.randomUUID() : "L" + nextId());
    const { periodica, ...base } = nova;
    const noves = lliures.map((d) => ({ ...base, data: d, refNom: nova.ref + " (setmanal)", lot, id: nextId(), sol: usuari, solEmail: email, rol, estat }));
    setReserves((rs) => [...noves, ...rs]);
    const missatge = `${noves.length} reserves setmanals ${estat === "confirmada" ? "confirmades" : "enviades a validar"}${saltades ? ` (${saltades} setmanes ja ocupades, saltades)` : ""}.`;
    if (DEMO) { notifica(missatge); return true; }
    try { await db.creaReserves(noves); notifica(missatge); refresca(); return true; }
    catch (err) { setReserves((rs) => rs.filter((x) => x.lot !== lot)); notifica("No s'ha desat cap reserva setmanal: " + err.message); return false; }
  };
  const crearReserves = async (llista, comuns, origen) => {
    const errDates = errorDeDates(comuns) || errorDataPassada(comuns.data);
    if (errDates) { notifica(errDates); return false; }
    // Mateixa regla que les reserves soltes: el professorat confirma directament
    const estat = rol === "Alumne" ? "pendent" : "confirmada";
    const lot = DEMO ? "L" + nextId() : (crypto.randomUUID ? crypto.randomUUID() : "L" + nextId());
    const noves = llista.map((it) => ({ tipus: "material", ref: it.codi, refNom: it.nom, quantitat: it.q || 1, ...comuns, foraHorari: !!it.maleta, origen, lot, id: nextId(), sol: usuari, solEmail: email, rol, estat }));
    setReserves((rs) => [...noves, ...rs]);
    const missatge = rol === "Alumne" ? `Enviat a validar (${noves.length} ítems).` : `Reserva confirmada (${noves.length} ítems).`;
    if (DEMO) { notifica(missatge); return true; }
    try { await db.creaReserves(noves); notifica(missatge); refresca(); return true; }
    catch (err) { setReserves((rs) => rs.filter((x) => x.lot !== lot)); notifica("No s'ha enviat: " + err.message); return false; }
  };

  const gestor = rol === "Administrador" || rol === "Consergeria";
  const incidencies = material.filter((m) => m.estat === "Reparació" || m.estat === "Perdut");

  if (sessio === null) return (<div className="app"><style>{css}</style><div className="bootload"><LogoITAEB size={110} ambText={false} /><p>Carregant…</p></div></div>);
  if (!sessio) return (<div className="app"><style>{css}</style><Login onEntrar={() => setSessio(true)} /></div>);

  return (
    <div className="app">
      <style>{css}</style>
      <header className="top">
        <div className="brand"><Cub /><div><div className="brand-t">ITAEB · Reserves</div><div className="brand-s">Material i espais</div></div></div>
        <div className="whoami">
          <span className="who-name">{usuari}</span>
          {DEMO ? (
            <select aria-label="Prova l'aplicació com a" value={usuari} onChange={(ev) => {
              const p = DEMO_PERSONES.find((x) => x.nom === ev.target.value) || DEMO_PERSONES[0];
              setRol(p.rol); setUsuari(p.nom); setEmail(p.email); setVeuTot(!!p.veuTot);
              if (((p.rol === "Alumne" || p.rol === "Professor") && (vista === "admin" || vista === "persones")) || (p.rol === "Alumne" && (vista === "espais" || vista === "reparacions"))) setVista("inici");
            }}>
              {DEMO_PERSONES.map((p) => <option key={p.nom} value={p.nom}>{p.etiqueta} · {p.nom}{p.espai ? ` (${p.espai})` : ""}</option>)}
            </select>
          ) : (
            <span className="rolpill" title={veuTot ? "Pots consultar totes les reserves, però no modificar-les" : "El teu rol el defineix l'administració"}>{rol}{veuTot ? " · consulta" : ""}</span>
          )}
          {DEMO && <span className="pill demo">Mode demo</span>}
          {carregant && <span className="pill">Carregant…</span>}
          {errorBD && <span className="pill err" title={errorBD}>Error de dades</span>}
          <button className="sortir" title="Tanca la sessió" onClick={async () => { await sortir(); setSessio(false); }}>Surt</button>
        </div>
      </header>
      <nav className="tabs">
        {[["inici", "Inici"], ["material", "Reserva de material"], ["escaneig", "Reserva per escaneig"], ...(rol !== "Alumne" ? [["espais", "Reserva d'espais"]] : []), ["fora", "Fora d'horari"],
          ["sol.licituds", `Sol·licituds${pendentsMeus.length + prestecMeus.length ? ` (${pendentsMeus.length + prestecMeus.length})` : ""}`],
          ...(rol !== "Alumne" ? [["reparacions", `Reparacions${incidencies.length ? ` (${incidencies.length})` : ""}`]] : []), ["historial", "Historial"],
          ...(gestor ? [["admin", "Dades"], ["persones", "Edició pestanyes"]] : [])].map(([k, l]) => (
          <button key={k} className={vista === k ? "tab on" : "tab"} onClick={() => setVista(k)}>{l}</button>
        ))}
      </nav>
      {errorBD && (
        <div className="banner-err" role="alert">
          <span><b>No s'han pogut llegir les dades.</b> {errorBD} El que veus pot no estar al dia.</span>
          <button className="btn ghost sm" onClick={() => setIntentCarrega((n) => n + 1)}>Torna-ho a provar</button>
        </div>
      )}
      <main className="main">
        {vista === "inici" && <Inici {...{ reserves, rol, usuari, pendentsMeus }} onEditarReserva={setEditRes} onVeurePendents={() => setVista("sol.licituds")} />}
        {vista === "material" && <Material {...{ material, reserves, crearReserves, rol, usuari, profes, alumnes, assignatures, assigProfs, scan, setScan, notifica }} />}
        {vista === "espais" && rol !== "Alumne" && <Espais {...{ espais: espais.filter((e) => e.reservable !== false), reserves, crearReserva, rol, usuari, email, profes, assignatures, assigProfs, protocols, horari }} onEditarReserva={setEditRes} />}
        {vista === "fora" && <ForaHorari {...{ espais: espais.filter((e) => e.reservable !== false), material, reserves, crearReserva, rol, usuari, email, profes, assignatures, assigProfs, protocols, horari }} />}
        {vista === "escaneig" && <Escaneig {...{ material, reserves, crearReserves, rol, usuari, profes, alumnes, assignatures, assigProfs, notifica }} />}
        {vista === "sol.licituds" && <Solicituds {...{ pendents, enPrestec, potAprovar, resolReserva, resolMolts, registrarRetorn, rol, material, reserves }} validadorDe={(r) => (responsableDe(r.ref) ? nomDe(responsableDe(r.ref)) : "")} />}
        {vista === "reparacions" && rol !== "Alumne" && <Reparacions {...{ incidencies, setMaterial, notifica }} />}
        {vista === "historial" && <Historial reserves={reserves} onEdit={setEditRes} />}
        {vista === "admin" && gestor && <Admin {...{ material, setMaterial, notifica }} />}
        {vista === "persones" && gestor && <Persones {...{ profes, setProfes, alumnes, setAlumnes, assignatures, setAssignatures, espais, setEspais, notifica, rol, staff }} />}
      </main>
      {editRes && <EditReserva r={editRes} esAlumne={rol === "Alumne"} espais={espais.filter((e) => e.reservable !== false)} nomesLectura={!potEditarReserva(editRes)} onClose={() => setEditRes(null)} onSave={async (patch) => { if (await updateReserva(editRes.id, patch)) setEditRes(null); }} onAnular={() => anularReserva(editRes.id)} />}
      {toast && <div className="toast" role="status" aria-live="polite">{toast}</div>}
    </div>
  );
}

/* ---------------- LOGIN ---------------- */
function Login({ onEntrar }) {
  const [carregant, setCarregant] = useState(false);
  const [error, setError] = useState("");

  const entrarGoogle = async () => {
    setCarregant(true); setError("");
    if (DEMO) { setTimeout(() => { setCarregant(false); onEntrar(); }, 700); return; }
    const { error: err } = await entrarAmbGoogle();
    if (err) { setCarregant(false); setError("No s'ha pogut iniciar la sessió: " + err.message); }
  };

  return (
    <div className="login">
      <aside className="login-brand">
        <LogoITAEB size={190} />
        <div className="login-claim">
          <h2>Reserves de material i espais</h2>
          <p>Càmeres, so, il·luminació i aules del centre, en un sol lloc.</p>
        </div>
        <div className="login-peu">Curs 2026-27</div>
      </aside>

      <main className="login-form">
        <div className="login-box">
          <h1>Entra al teu compte</h1>
          <p className="login-sub">Fes servir el compte del centre. No cal registrar-s'hi: el primer cop que entris, el teu compte es crea automàticament.</p>

          <button className="btn-google" onClick={entrarGoogle} disabled={carregant}>
            <svg width="19" height="19" viewBox="0 0 48 48" aria-hidden>
              <path fill="#4285F4" d="M45 24c0-1.6-.1-2.7-.4-3.9H24v7.1h12c-.2 1.9-1.5 4.7-4.4 6.6l6.7 5.2C42.2 35.6 45 30.3 45 24z" />
              <path fill="#34A853" d="M24 46c5.9 0 10.9-2 14.5-5.3l-6.9-5.4c-1.8 1.3-4.3 2.2-7.6 2.2-5.8 0-10.7-3.8-12.5-9.900l-7.1 5.5C8.1 40.9 15.4 46 24 46z" />
              <path fill="#FBBC05" d="M11.5 27.6c-.5-1.4-.7-2.9-.7-4.6s.3-3.2.7-4.6l-7.1-5.5C2.9 16 2 19.9 2 24s.9 8 2.4 11.1l7.1-5.5z" />
              <path fill="#EA4335" d="M24 10.3c4.1 0 6.9 1.8 8.5 3.3l6.2-6C34.9 4.1 29.9 2 24 2 15.4 2 8.1 7.1 4.4 14.4l7.1 5.5C13.3 14.1 18.2 10.3 24 10.3z" />
            </svg>
            {carregant ? "Connectant…" : "Entra amb Google"}
          </button>

          {error && <p className="login-err" style={{ marginTop: 12 }}>{error}</p>}
          <div className="login-dom"><b>Només comptes @itaeb.cat</b> · alumnat, professorat, consergeria i direcció</div>


          
        </div>
        <footer className="login-foot">Institut de Tècniques Audiovisuals i de l'Espectacle de Barcelona</footer>
      </main>
    </div>
  );
}

/* ---------- Navegació de setmanes ---------- */
function useSetmana() {
  const [base, setBase] = useState(INICI_SETMANA);
  const loMon = mondayOf(CURS.ini), hiMon = mondayOf(CURS.fi);
  const shift = (n) => setBase((b) => { const nb = addDaysIso(b, n * 7); return nb < loMon ? loMon : nb > hiMon ? hiMon : nb; });
  return { dates: weekDates(base), base, shift, anar: () => setBase(INICI_SETMANA), canPrev: base > loMon, canNext: base < hiMon };
}
function WeekNav({ wk }) {
  return (
    <div className="weeknav">
      <button className="wbtn" disabled={!wk.canPrev} onClick={() => wk.shift(-1)} aria-label="Setmana anterior">‹</button>
      <div className="wlabel">{dfmt(wk.dates[0])} – {dfmt(wk.dates[wk.dates.length - 1])} {wk.dates[wk.dates.length - 1].slice(0, 4)}</div>
      <button className="wbtn" disabled={!wk.canNext} onClick={() => wk.shift(1)} aria-label="Setmana següent">›</button>
      <button className="wtoday" onClick={wk.anar}>Avui</button>
    </div>
  );
}

/* ---------- Reixa setmanal ---------- */
function WeekGrid({ entriesFor, hintFor, onCell, clickable, dates, holidayOf, compact, onEntrada, dies = DIES }) {
  const canClick = (di, f) => !!onCell && (!clickable || clickable(di, f));
  const holi = (di) => (dates && holidayOf ? holidayOf(dates[di]) : null);
  const cap = (di) => (di >= DIES.length ? " cap-setmana" : "");
  return (
    <div className={"gridwrap" + (compact ? " compact" : "")}>
      <table className="week">
        <thead><tr><th className="hcol">Hora</th>{dies.map((d, di) => {
          const iso = dates ? dates[di] : null; const h = holi(di);
          return (
            <th key={d} className={(h ? "festiu-h " + h.tipus : "") + cap(di)}>
              <div className="thn">{compact ? (ABREV[d] || d.slice(0, 2)) : d}</div>
              {iso && <div className="thd">{diaMes(iso)}</div>}
              {h && <div className="thf">{h.label}</div>}
            </th>
          );
        })}</tr></thead>
        <tbody>
          {FRANGES.map((f) => (
            <tr key={f.ini} className={f.pati ? "pati" : f.migdia ? "migdia" : ""}>
              <td className="hcol">{f.ini}<span className="fdash">–{f.fi}</span></td>
              {f.pati || f.migdia
                ? dies.map((d, di) => <td key={d} className={"brk" + (holi(di) ? " festiu " + holi(di).tipus : "") + cap(di)}>{f.pati ? "Pati" : "—"}</td>)
                : dies.map((d, di) => {
                  const h = holi(di);
                  if (h) return <td key={d} className={"festiu " + h.tipus}></td>;
                  const es = entriesFor(di, f);
                  const hint = hintFor && hintFor(di, f);
                  const clic = canClick(di, f);
                  return (
                    <td key={d} className={(hint ? "reservable " : "") + (clic ? "clik" : "") + cap(di)} onClick={clic ? () => onCell(di, f) : undefined}>
                      {es.map((e, i) => (e.r && onEntrada
                        ? <button key={i} className="chip clicable" style={{ borderColor: e.color, color: e.tcolor || e.color }}
                            title="Clica per veure, editar o anul·lar la reserva"
                            onClick={(ev) => { ev.stopPropagation(); onEntrada(e.r); }}>{e.label}</button>
                        : <span key={i} className="chip" style={{ borderColor: e.color, color: e.tcolor || e.color }}>{e.label}</span>))}
                      {clic && es.length === 0 && <span className="lliure">{hint ? "Reservable +" : "+"}</span>}
                    </td>
                  );
                })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

/* ---------------- INICI ---------------- */
function Inici({ reserves, rol, usuari, onEditarReserva, pendentsMeus = [], onVeurePendents }) {
  // Salutació segons l'hora, amb el nom real de qui ha entrat
  const h = new Date().getHours();
  const salutacio = h < 14 ? "Bon dia" : h < 21 ? "Bona tarda" : "Bona nit";
  const nom = (usuari || "").trim().split(/\s+/)[0] || "";
  const wk = useSetmana();
  const perDia = useMemo(() => {
    const mat = wk.dates.map(() => []); const esp = wk.dates.map(() => []);
    for (const r of reserves) {
      if (!esActiva(r)) continue;
      wk.dates.forEach((d, di) => {
        if (d >= r.data && d <= (r.dataFi || r.data)) (r.tipus === "material" ? mat : esp)[di].push(r);
      });
    }
    return { mat, esp };
  }, [reserves, wk.dates]);
  const rang = (r) => (esMultidia(r) ? ` · ${diaMes(r.data)}→${diaMes(finDe(r))}` : "");
  const matFor = (di, f) => perDia.mat[di].filter((r) => marcaEn(r, wk.dates[di], f))
    .map((r) => ({ label: `${r.refNom}${r.quantitat ? " ×" + r.quantitat : ""}${rang(r)}`, ...colorDe(r), r }));
  const espFor = (di, f) => perDia.esp[di].filter((r) => marcaEn(r, wk.dates[di], f))
    .map((r) => ({ label: `${r.ref} · ${r.sol}${rang(r)}`, ...colorDe(r), r }));
  return (
    <div>
      <div className="hero">
        <h1>{salutacio}{nom ? `, ${nom}` : ""}.</h1>
        <p>Resum setmanal sobre l'horari del centre. Mou-te pel curs 2026-27 amb les fletxes; els festius apareixen marcats.</p>
      </div>
      {pendentsMeus.length > 0 && (
        <button className="avis-pendents" onClick={onVeurePendents}>
          <span className="avis-num">{pendentsMeus.length}</span>
          <span>
            <b>{pendentsMeus.length === 1 ? "Tens una sol·licitud pendent de validar" : `Tens ${pendentsMeus.length} sol·licituds pendents de validar`}</b>
            <span className="avis-det">{[...new Set(pendentsMeus.map((r) => r.refNom || r.ref))].slice(0, 3).join(" · ")}{pendentsMeus.length > 3 ? "…" : ""}</span>
          </span>
          <span className="avis-anar">Revisa-les →</span>
        </button>
      )}
      <div className="legend"><span><i style={{ background: BRAND.blau }} /> Confirmada</span><span><i style={{ background: LILA }} /> En préstec</span><span><i style={{ background: BRAND.groc }} /> Pendent</span><span><i style={{ background: "#fbeaea" }} /> Festiu</span><span><i style={{ background: "#eef2fb" }} /> Vacances</span></div>
      <WeekNav wk={wk} />
      <div className="dualcal">
        <div className="calcol">
          <h2 className="h2">Reserves de material</h2>
          <WeekGrid entriesFor={matFor} dates={wk.dates} holidayOf={festiu} compact dies={DIES_SETMANA} onEntrada={onEditarReserva} />
        </div>
        <div className="calcol">
          <h2 className="h2">Reserves d'espais</h2>
          <p className="nota" style={{ margin: "-6px 0 8px" }}>Només reserves fetes pel professorat i l'alumnat. No inclou l'horari lectiu.</p>
          <WeekGrid entriesFor={espFor} dates={wk.dates} holidayOf={festiu} compact dies={DIES_SETMANA} onEntrada={onEditarReserva} />
        </div>
      </div>
    </div>
  );
}

/* ---------------- MATERIAL (llista) ---------------- */
const MRow = memo(function MRow({ m, lliures, onAdd }) {
  const rep = m.estat === "Reparació" || m.estat === "Perdut";
  const bloq = rep || lliures === 0;
  return (
    <button className={"mrow" + (bloq ? " rep" : "")} aria-disabled={bloq} onClick={() => !bloq && onAdd(m)}>
      <span className="mcodi">{m.codi}</span>
      <span className="mnom">{m.nom}<span className="mmeta"> · {m.marca} · {m.ubic}{m.maleta ? " · préstec fora d'horari" : ""}</span></span>
      <span className="mstock"><b style={{ color: lliures ? TEXT.blau : "#b0000d" }}>{lliures}</b>/{m.unitats}</span>
      <Estat estat={rep ? m.estat : lliures > 0 ? "Disponible" : "Prestat"} />
    </button>
  );
});

const LlistaMaterial = memo(function LlistaMaterial({ material, ocupacio, onAdd, cerca, cat }) {
  const visibles = useMemo(() => {
    const q = cerca.trim().toLowerCase();
    let base = cat === "*" ? material : material.filter((m) => m.cat === cat);
    if (q) base = base.filter((m) => m.nom.toLowerCase().includes(q) || m.codi.toLowerCase().includes(q) || (m.marca || "").toLowerCase().includes(q));
    return base;
  }, [material, cerca, cat]);

  // Categories amb el seu material i el recompte d'unitats lliures
  const grups = useMemo(() => {
    const g = new Map();
    visibles.forEach((m) => { if (!g.has(m.cat)) g.set(m.cat, []); g.get(m.cat).push(m); });
    return [...g.entries()].map(([c, items]) => ({
      cat: c, items,
      lliures: items.reduce((a, m) => a + ((m.estat === "Reparació" || m.estat === "Perdut") ? 0 : Math.max(0, m.unitats - (ocupacio.get(m.codi) || 0))), 0),
    }));
  }, [visibles, ocupacio]);

  const [obertes, setObertes] = useState(() => new Set());
  const cercant = cerca.trim().length > 0 || cat !== "*";
  // En cercar o filtrar per categoria, s'obren soles per veure els resultats
  useEffect(() => { if (cercant) setObertes(new Set(grups.map((g) => g.cat))); else setObertes(new Set()); }, [cerca, cat]);

  const alterna = (c) => setObertes((o) => { const n = new Set(o); n.has(c) ? n.delete(c) : n.add(c); return n; });
  const totes = () => setObertes(new Set(grups.map((g) => g.cat)));
  const cap = () => setObertes(new Set());

  return (
    <>
      <div className="catbar">
        <span className="nota" style={{ margin: 0 }}>{visibles.length} referències en {grups.length} categories</span>
        <div className="toolbar">
          <button className="btn ghost sm" onClick={totes}>Desplega-ho tot</button>
          <button className="btn ghost sm" onClick={cap}>Plega-ho tot</button>
        </div>
      </div>
      <div className="accord">
        {grups.map(({ cat: c, items, lliures }) => {
          const obert = obertes.has(c);
          return (
            <div key={c} className={"accitem" + (obert ? " on" : "")}>
              <button className="acchead" onClick={() => alterna(c)} aria-expanded={obert}>
                <span className={"accfletxa" + (obert ? " on" : "")}>›</span>
                <span className="accnom">{c}</span>
                <span className="acccount">{items.length} refs</span>
                <span className="acclliures"><b style={{ color: lliures ? TEXT.blau : "#b0000d" }}>{lliures}</b> lliures</span>
              </button>
              {obert && (
                <div className="mlist accbody">
                  {items.map((m) => <MRow key={m.codi} m={m} lliures={Math.max(0, m.unitats - (ocupacio.get(m.codi) || 0))} onAdd={onAdd} />)}
                </div>
              )}
            </div>
          );
        })}
      </div>
      {visibles.length === 0 && <Buit>Cap material coincideix amb la cerca.</Buit>}
    </>
  );
});

function Material({ material, reserves, crearReserves, rol, usuari, profes, alumnes, assignatures, assigProfs = {}, scan, setScan, notifica }) {
  const [data, setData] = useState(avui());
  const [dataFi, setDataFi] = useState(avui());
  const [ini, setIni] = useState("09:00");
  const [fi, setFi] = useState("10:50");
  const ocupacio = useMemo(() => ocupacioPeriode(reserves, data, dataFi, ini, fi), [reserves, data, dataFi, ini, fi]);
  const cats = useMemo(() => [...new Set(material.map((m) => m.cat))], [material]);
  const lliuresDe = useCallback((m) => Math.max(0, m.unitats - (ocupacio.get(m.codi) || 0)), [ocupacio]);
  const [cerca, setCerca] = useState("");
  const [catSel, setCatSel] = useState("*");
  const [cart, setCart] = useState([]);
  const [assig, setAssig] = useState("");
  const [profs, setProfs] = useState([]);
  const [profsRec, setProfsRec] = useState([]);
  const [respAlumne, setRespAlumne] = useState(null);
  const [motiu, setMotiu] = useState("");
  const esAlumne = rol === "Alumne";

  const afegir = useCallback((m) => {
    const max = Math.max(0, m.unitats - (ocupacio.get(m.codi) || 0));
    if (max <= 0) return notifica("Sense unitats lliures.");
    setCart((C) => { const i = C.findIndex((x) => x.codi === m.codi); if (i >= 0) { const c = [...C]; c[i] = { ...c[i], q: Math.min(max, c[i].q + 1) }; return c; } return [...C, { codi: m.codi, nom: m.nom, maleta: !!m.maleta, q: 1, max }]; });
    notifica(`Afegit a la cistella: ${m.codi}`);
  }, [ocupacio, notifica]);
  // Si es canvia el període, es recalculen els màxims de la cistella
  useEffect(() => {
    setCart((C) => {
      if (!C.length) return C;
      let avis = false;
      const nou = C.map((x) => {
        const m = material.find((y) => y.codi === x.codi);
        const max = m ? Math.max(0, m.unitats - (ocupacio.get(x.codi) || 0)) : 0;
        if (x.q > max) avis = true;
        return { ...x, max, q: Math.min(x.q, Math.max(1, max)) };
      }).filter((x) => x.max > 0);
      if (nou.length < C.length || avis) notifica("S'han ajustat les quantitats a la disponibilitat del nou període.");
      return nou;
    });
  }, [ocupacio]);
  const setQ = (codi, q) => setCart((C) => C.map((x) => (x.codi === codi ? { ...x, q: Math.max(1, Math.min(x.max, q)) } : x)));
  const treu = (codi) => setCart((C) => C.filter((x) => x.codi !== codi));
  const total = cart.reduce((a, x) => a + x.q, 0);
  const enviar = async () => {
    if (!cart.length) return notifica("La cistella és buida.");
    if (esAlumne && !assig) return notifica("Tria l'assignatura, o «Treball personal» si no és de cap.");
    if (esAlumne && !profs.length) return notifica("Indica com a mínim un professor/a.");
    const ok = await crearReserves(cart, { data, dataFi, torn: ini < "15:00" ? "mati" : "tarda", ini, fi, assignatura: assig, professors: profs, professor: profs[0] || "", profsRecollida: profsRec, responsable: respAlumne || undefined, motiu });
    // Si la base de dades ho rebutja, la cistella es conserva per poder-la corregir
    if (ok) { setCart([]); setMotiu(""); setRespAlumne(null); }
  };
  const ferScan = () => {
    let q = scan.trim(); if (q.toUpperCase().startsWith(QR_PREFIX)) q = q.slice(QR_PREFIX.length); q = q.toLowerCase();
    const m = material.find((x) => x.codi.toLowerCase() === q || (x.codiBarres && x.codiBarres.toLowerCase() === q));
    if (m) afegir(m); else notifica("Codi no trobat a l'inventari.");
    setScan("");
  };

  return (
    <div className="cartcols">
      <div>
        <div className="rowhead">
          <h2 className="h2">Inventari de material</h2>
          <div className="scan"><span className="scan-ic">▣</span>
            <input placeholder="CODI o codi de barres…" value={scan} onChange={(e) => setScan(e.target.value)} onKeyDown={(e) => e.key === "Enter" && ferScan()} />
            <button onClick={ferScan}>Afegeix</button></div>
        </div>
        <div className="periode">
          <div className="per-t">Període de la reserva <span>la disponibilitat que veus és la d'aquestes dates</span></div>
          <div className="per-camps">
            <label>Del <input type="date" value={data} onChange={(e) => { const v = e.target.value; setData(v); if (v > dataFi) setDataFi(v); }} /></label>
            <label>al <input type="date" value={dataFi} min={data} onChange={(e) => setDataFi(e.target.value)} /></label>
            <label>{dataFi > data ? "recollida" : "de"} <input type="time" value={ini} onChange={(e) => setIni(e.target.value)} /></label>
            <label>{dataFi > data ? "retorn" : "a"} <input type="time" value={fi} onChange={(e) => setFi(e.target.value)} /></label>
            {dataFi > data && <span className="per-dies">{Math.round((new Date(dataFi) - new Date(data)) / 86400000) + 1} dies</span>}
          </div>
        </div>
        <div className="filtres">
          <input className="cercabox" placeholder="Cerca per nom, codi o marca…" value={cerca} onChange={(e) => setCerca(e.target.value)} />
          <select aria-label="Categoria" value={catSel} onChange={(e) => setCatSel(e.target.value)}>
            <option value="*">Totes les categories</option>
            {cats.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
        </div>
        <LlistaMaterial material={material} ocupacio={ocupacio} onAdd={afegir} cerca={cerca} cat={catSel} />
      </div>
      <aside className="cart">
        <div className="cart-h">Cistella ({total})</div>
        <div className="mlist">
          {cart.length === 0 && <div className="buit" style={{ border: 0 }}>Afegeix material tocant-lo a la llista.</div>}
          {cart.map((it) => (
            <div key={it.codi} className="elrow">
              <span className="mnom" style={{ flex: 1 }}>{it.nom}<span className="mmeta"> · {it.codi}</span></span>
              <span className="lqty"><button className="qbtn" onClick={() => setQ(it.codi, it.q - 1)}>−</button>{it.q}<button className="qbtn" onClick={() => setQ(it.codi, it.q + 1)}>+</button></span>
              <button className="x" onClick={() => treu(it.codi)}>✕</button>
            </div>
          ))}
        </div>
        {cart.length > 0 && (
          <div className="finalize">
            <Camp l="Assignatura"><AssigSelect assignatures={assignatures} value={assig} onChange={(v) => { setAssig(v); const p = (assigProfs[v] || []).slice(0, 3); setProfs(p); setProfsRec(p); }} /></Camp>
            <ProfPicker profes={profes} sel={profs} setSel={setProfs} label="Professor/a Entrega" />
            <ProfPicker profes={profes} sel={profsRec} setSel={setProfsRec} label="Professor/a Recollida" />
            {!esAlumne && <AlumnePicker alumnes={alumnes} sel={respAlumne} setSel={setRespAlumne} label="Alumne/a responsable de la reserva" />}
            <p className="nota" style={{ margin: "0 0 10px" }}>{data === dataFi ? `Dia ${dfmt(data)}` : `Del ${dfmt(data)} al ${dfmt(dataFi)}`} · {ini}–{fi}</p>
            <Camp l="Motiu"><textarea rows="2" value={motiu} onChange={(e) => setMotiu(e.target.value)} /></Camp>
            {esAlumne ? <p className="modal-note" style={{ margin: "0 0 10px" }}>Quedarà <b>pendent</b> de validació. {assig === TREBALL_PERSONAL
              ? "Com que és un treball personal, n'avisem per correu el teu tutor o tutora."
              : "N'avisem per correu el professorat de l'assignatura."}</p> : null}
            <button className="btn prim" style={{ width: "100%" }} onClick={enviar}>{esAlumne ? "Envia sol·licitud" : "Confirma reserva"}</button>
          </div>
        )}
      </aside>
    </div>
  );
}

function FormMaterial({ m, rol, usuari, onClose, onSubmit, reserves = [], profes = PROFES, assignatures = ASSIGNATURES, assigProfs = {} }) {
  const [q, setQ] = useState(1);
  const [data, setData] = useState(avui());
  const [dataFi, setDataFi] = useState(avui());
  const [ini, setIni] = useState("09:00");
  const [fi, setFi] = useState("10:50");
  const [motiu, setMotiu] = useState("");
  const [assig, setAssig] = useState("");
  const [profs, setProfs] = useState([]);
  const [profsRec, setProfsRec] = useState([]);
  const [error, setError] = useState("");
  const [enviant, setEnviant] = useState(false);
  const esAlumne = rol === "Alumne";
  // Disponibilitat de les dates triades (abans es mirava només la d'avui)
  const lliures = useMemo(() => {
    if (!data || !ini || !fi || errorDeDates({ data, dataFi, ini, fi })) return null;
    const ocup = ocupacioPeriode(reserves, data, dataFi || data, ini, fi).get(m.codi) || 0;
    return Math.max(0, m.unitats - ocup);
  }, [reserves, data, dataFi, ini, fi, m]);
  const envia = async () => {
    const n = Number(q);
    const err = errorDeDates({ data, dataFi, ini, fi }) || errorDataPassada(data)
      || (!Number.isInteger(n) || n < 1 ? "Indica quantes unitats vols (com a mínim 1)." : null)
      || (lliures !== null && n > lliures ? (lliures === 0 ? `${m.nom} ja està reservat en aquestes dates.` : `En aquestes dates només en queden ${lliures} lliures.`) : null)
      || (esAlumne && !assig ? "Tria l'assignatura, o «Treball personal» si no és de cap." : null);
    if (err) { setError(err); return; }
    setError(""); setEnviant(true);
    const ok = await onSubmit({ tipus: "material", ref: m.codi, refNom: m.nom, quantitat: n, data, dataFi, torn: ini < "15:00" ? "mati" : "tarda", ini, fi, motiu, assignatura: assig, professors: profs, professor: profs[0] || "", profsRecollida: profsRec, foraHorari: !!m.maleta });
    setEnviant(false);
    if (ok) onClose();
  };
  return (
    <Modal onClose={onClose} titol={`Reservar · ${m.nom}`}>
      <p className="modal-sub">{m.codi} · {m.marca} · {m.ubic}</p>
      <Camp l="Unitats"><input type="number" min="1" max={m.unitats} step="1" value={q} onChange={(e) => setQ(e.target.value)} /></Camp>
      <Camp l={m.maleta ? "Assignatura o treball personal" : "Assignatura"}><AssigSelect assignatures={assignatures} value={assig} onChange={(v) => { setAssig(v); const p = (assigProfs[v] || []).slice(0, 3); setProfs(p); setProfsRec(p); }} /></Camp>
      {m.maleta && assig !== TREBALL_PERSONAL && (
        <p className="nota" style={{ margin: "-6px 0 12px" }}>
          Si no és per a cap assignatura, tria{" "}
          <button type="button" className="enllac" onClick={() => { setAssig(TREBALL_PERSONAL); setProfs([]); setProfsRec([]); }}>{TREBALL_PERSONAL}</button>.
        </p>
      )}
      <ProfPicker profes={profes} sel={profs} setSel={setProfs} label="Professor/a Entrega" />
      <ProfPicker profes={profes} sel={profsRec} setSel={setProfsRec} label="Professor/a Recollida" />
      <div className="camp2"><Camp l="Del dia"><input type="date" value={data} min={avui()} onChange={(e) => { const v = e.target.value; setData(v); if (v > dataFi) setDataFi(v); }} /></Camp><Camp l="Fins al dia"><input type="date" value={dataFi} min={data} onChange={(e) => setDataFi(e.target.value)} /></Camp></div>
      <div className="camp2"><Camp l={dataFi > data ? "Hora de recollida" : "Inici"}><input type="time" value={ini} onChange={(e) => setIni(e.target.value)} /></Camp><Camp l={dataFi > data ? "Hora de retorn" : "Fi"}><input type="time" value={fi} onChange={(e) => setFi(e.target.value)} /></Camp></div>
      {lliures !== null && <p className={"nota" + (lliures === 0 ? " err" : "")} style={{ margin: "0 0 10px" }}>{lliures === 0 ? "No en queda cap de lliure en aquestes dates." : `Lliures en aquestes dates: ${lliures} de ${m.unitats}.`}</p>}
      {dataFi > data
        ? <p className="nota" style={{ margin: "0 0 10px" }}>Recollida el {dfmt(data)} a les {ini} i retorn el {dfmt(dataFi)} a les {fi} ({Math.round((new Date(dataFi) - new Date(data)) / 86400000) + 1} dies). El material queda ocupat tot el període.</p>
        : null}
      {m.maleta && dataFi === data
        ? <p className="nota" style={{ margin: "0 0 10px" }}>Per a un préstec de cap de setmana, posa «Fins al dia» al dia del retorn: així pots recollir-la divendres a la tarda i tornar-la dilluns al matí.</p>
        : null}
      <Camp l="Motiu"><textarea rows="2" value={motiu} placeholder={m.maleta ? "Projecte personal o lectiu…" : "Ús a l'aula…"} onChange={(e) => setMotiu(e.target.value)} /></Camp>
      {esAlumne
        ? <p className="modal-note">La petició quedarà <b>pendent</b> de validació. {assig === TREBALL_PERSONAL
            ? "Com que és un treball personal, n'avisem per correu el teu tutor o tutora."
            : "N'avisem per correu el professorat de l'assignatura."}</p>
        : <p className="modal-note">Com a {rol.toLowerCase()}, la reserva es <b>confirma automàticament</b>.</p>}
      {error && <p className="form-err" role="alert">{error}</p>}
      <div className="modal-act"><button className="btn ghost" onClick={onClose}>Cancel·la</button>
        <button className="btn prim" disabled={enviant} onClick={envia}>{enviant ? "Enviant…" : esAlumne ? "Envia sol·licitud" : "Confirma reserva"}</button>
      </div>
    </Modal>
  );
}

/* ---------------- ESCANEIG (càmera del mòbil) ---------------- */
function Escaneig({ material, reserves, crearReserves, rol, usuari, profes, alumnes, assignatures, assigProfs = {}, notifica }) {
  const videoRef = useRef(null); const streamRef = useRef(null); const rafRef = useRef(0); const lastRef = useRef({ code: "", t: 0 });
  const [estat, setEstat] = useState("init");
  const [msg, setMsg] = useState("Preparant la càmera…");
  const [manual, setManual] = useState("");
  const [llista, setLlista] = useState([]);
  const [data, setData] = useState(avui());
  const [dataFi, setDataFi] = useState(avui());
  const [ini, setIni] = useState("09:00");
  const [fi, setFi] = useState("10:50");
  const [assig, setAssig] = useState("");
  const [profs, setProfs] = useState([]);
  const [profsRec, setProfsRec] = useState([]);
  const [respAlumne, setRespAlumne] = useState(null);
  const [motiu, setMotiu] = useState("");
  const esAlumne = rol === "Alumne";
  const ocupacio = useMemo(() => ocupacioPeriode(reserves, data, dataFi, ini, fi), [reserves, data, dataFi, ini, fi]);
  const lliuresDe = (m) => Math.max(0, m.unitats - (ocupacio.get(m.codi) || 0));

  const afegir = (m) => {
    const max = lliuresDe(m);
    if (max <= 0) return notifica("Sense unitats lliures.");
    setLlista((L) => { const idx = L.findIndex((x) => x.codi === m.codi); if (idx >= 0) { const c = [...L]; c[idx] = { ...c[idx], q: Math.min(max, c[idx].q + 1) }; return c; } return [...L, { codi: m.codi, nom: m.nom, maleta: !!m.maleta, q: 1, max }]; });
    notifica(`Afegit a la cistella: ${m.codi}`);
  };
  const trobar = (code) => {
    let c = (code || "").trim(); if (c.toUpperCase().startsWith(QR_PREFIX)) c = c.slice(QR_PREFIX.length); c = c.toLowerCase(); if (!c) return;
    const m = material.find((x) => (x.codiBarres && x.codiBarres.toLowerCase() === c) || x.codi.toLowerCase() === c);
    if (m) afegir(m); else notifica("Codi no associat a cap material.");
  };
  // La càmera llegeix en un bucle que es crea una sola vegada: amb aquesta
  // referència sempre fa servir les dates i la disponibilitat del moment
  const trobarRef = useRef(trobar); trobarRef.current = trobar;
  const setQ = (codi, q) => setLlista((L) => L.map((x) => (x.codi === codi ? { ...x, q: Math.max(1, Math.min(x.max || 99, q)) } : x)));
  const treu = (codi) => setLlista((L) => L.filter((x) => x.codi !== codi));
  const total = llista.reduce((a, x) => a + x.q, 0);
  // Si es canvien les dates, es tornen a calcular les unitats que queden
  useEffect(() => {
    setLlista((L) => {
      if (!L.length) return L;
      let avis = false;
      const nou = L.map((x) => {
        const m = material.find((y) => y.codi === x.codi);
        const max = m ? lliuresDe(m) : 0;
        if (x.q > max) avis = true;
        return { ...x, max, q: Math.min(x.q, Math.max(1, max)) };
      }).filter((x) => x.max > 0);
      if (nou.length < L.length || avis) notifica("S'han ajustat les quantitats a la disponibilitat d'aquestes dates.");
      return nou;
    });
  }, [ocupacio]);
  const enviar = async () => {
    if (!llista.length) return notifica("La llista és buida.");
    if (esAlumne && !assig) return notifica("Tria l'assignatura, o «Treball personal» si no és de cap.");
    if (esAlumne && !profs.length) return notifica("Indica com a mínim un professor/a.");
    const ok = await crearReserves(llista, { data, dataFi, torn: ini < "15:00" ? "mati" : "tarda", ini, fi, assignatura: assig, professors: profs, professor: profs[0] || "", profsRecollida: profsRec, responsable: respAlumne || undefined, motiu }, "escaneig");
    if (ok) { setLlista([]); setMotiu(""); setRespAlumne(null); }
  };

  const atura = () => { if (rafRef.current) cancelAnimationFrame(rafRef.current); if (streamRef.current) { streamRef.current.getTracks().forEach((t) => t.stop()); streamRef.current = null; } };
  useEffect(() => {
    let cancelled = false; let detector = null;
    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { setEstat("error"); setMsg("Aquest navegador no permet accedir a la càmera. Fes servir l'entrada manual."); return; }
      try {
        const stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } });
        if (cancelled) { stream.getTracks().forEach((t) => t.stop()); return; }
        streamRef.current = stream;
        if (videoRef.current) { videoRef.current.srcObject = stream; try { await videoRef.current.play(); } catch (e) {} }
        setEstat("on");
        if ("BarcodeDetector" in window) {
          setMsg("Enfoca un codi QR o de barres; pots escanejar-ne diversos seguits.");
          detector = new window.BarcodeDetector();
          const loop = async () => {
            if (cancelled || !videoRef.current) return;
            try { const codes = await detector.detect(videoRef.current); if (codes && codes.length) { const val = codes[0].rawValue; const now = Date.now(); if (val !== lastRef.current.code || now - lastRef.current.t > 1500) { lastRef.current = { code: val, t: now }; trobarRef.current(val); } } } catch (e) {}
            rafRef.current = requestAnimationFrame(loop);
          };
          rafRef.current = requestAnimationFrame(loop);
        } else { setMsg("La detecció automàtica no està disponible en aquest navegador; escriu o enganxa el codi a sota."); }
      } catch (err) {
        setEstat("error");
        setMsg("No s'ha pogut obrir la càmera (a la previsualització sol estar bloquejada). A l'app instal·lada al mòbil funcionarà; mentrestant, fes servir l'entrada manual o la llista de sota.");
      }
    }
    start();
    return () => { cancelled = true; atura(); };
  }, []);

  const ambCodi = useMemo(() => material.filter((m) => m.codiBarres), [material]);
  return (
    <div>
      <div className="hero small" style={{ borderLeftColor: BRAND.blau }}>
        <h1>Reserva per escaneig</h1>
        <p>Escaneja diversos ítems per fer una llista. {esAlumne ? "Com a alumne, l'envies a validar al professorat, administració o consergeria." : `Com a ${rol.toLowerCase()}, pots convalidar la llista directament.`}</p>
      </div>
      <div className="scancols">
        <div>
          <div className="scanvideo">
            {estat === "on" ? <video ref={videoRef} playsInline muted /> : <div className="scanph" aria-hidden="true">{estat === "error" ? "📷✕" : "📷"}</div>}
            {estat === "on" && <div className="scanframe" />}
          </div>
          <p className={"nota" + (estat === "error" ? " err" : "")} style={{ marginTop: 10 }}>{msg}</p>
          <div className="scan">
            <span className="scan-ic">⌨</span>
            <input placeholder="Introdueix el codi manualment…" value={manual} onChange={(e) => setManual(e.target.value)} onKeyDown={(e) => e.key === "Enter" && (trobar(manual), setManual(""))} />
            <button onClick={() => { trobar(manual); setManual(""); }}>Afegeix</button>
          </div>
          {DEMO && ambCodi.length > 0 && (
            <div style={{ marginTop: 14 }}>
              <div className="cat-t">Materials amb codi associat (prova)</div>
              <div className="mlist">
                {ambCodi.map((m) => (
                  <button key={m.codi} className="mrow" onClick={() => trobar(m.codiBarres)}>
                    <span className="mcodi">{m.codi}</span>
                    <span className="mnom">{m.nom}<span className="mmeta"> · codi {m.codiBarres}</span></span>
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>
        <div>
          <div className="cat-t">Cistella ({total})</div>
          <div className="mlist">
            {llista.length === 0 && <div className="buit" style={{ border: 0 }}>Encara no has escanejat res.</div>}
            {llista.map((it) => (
              <div key={it.codi} className="elrow">
                <span className="mcodi">{it.codi}</span>
                <span className="mnom" style={{ flex: 1 }}>{it.nom}</span>
                <span className="lqty"><button className="qbtn" onClick={() => setQ(it.codi, it.q - 1)}>−</button>{it.q}<button className="qbtn" onClick={() => setQ(it.codi, it.q + 1)}>+</button></span>
                <button className="x" onClick={() => treu(it.codi)}>✕</button>
              </div>
            ))}
          </div>
          {llista.length > 0 && (
            <div className="finalize">
              <Camp l="Assignatura"><AssigSelect assignatures={assignatures} value={assig} onChange={(v) => { setAssig(v); const p = (assigProfs[v] || []).slice(0, 3); setProfs(p); setProfsRec(p); }} /></Camp>
              <ProfPicker profes={profes} sel={profs} setSel={setProfs} label="Professor/a Entrega" />
              <ProfPicker profes={profes} sel={profsRec} setSel={setProfsRec} label="Professor/a Recollida" />
              {!esAlumne && <AlumnePicker alumnes={alumnes} sel={respAlumne} setSel={setRespAlumne} label="Alumne/a responsable de la reserva" />}
              <div className="camp2"><Camp l="Del dia"><input type="date" value={data} onChange={(e) => { const v = e.target.value; setData(v); if (v > dataFi) setDataFi(v); }} /></Camp><Camp l="Fins al dia"><input type="date" value={dataFi} min={data} onChange={(e) => setDataFi(e.target.value)} /></Camp></div>
              <div className="camp2"><Camp l={dataFi > data ? "Hora de recollida" : "Inici"}><input type="time" value={ini} onChange={(e) => setIni(e.target.value)} /></Camp><Camp l={dataFi > data ? "Hora de retorn" : "Fi"}><input type="time" value={fi} onChange={(e) => setFi(e.target.value)} /></Camp></div>
              <Camp l="Motiu"><textarea rows="2" value={motiu} onChange={(e) => setMotiu(e.target.value)} /></Camp>
              <button className="btn prim" style={{ width: "100%" }} onClick={enviar}>{esAlumne ? "Envia a validar" : "Confirma la llista (convalida)"}</button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

/* ---------------- ESPAIS ---------------- */
function Espais({ espais, reserves, crearReserva, rol, usuari, email, profes, assignatures, assigProfs = {}, protocols = PROTOCOLS, horari = HORARI_LECTIU, onEditarReserva }) {
  const wk = useSetmana();
  const [selNom, setSelNom] = useState(espais.length ? espais[0].nom : "");
  const [obrirForm, setObrirForm] = useState(false);
  const [preset, setPreset] = useState(null);
  const sel = espais.length ? (espais.find((e) => e.nom === selNom) || espais[0]) : null;
  const nomSel = sel ? sel.nom : "";
  const dadesEspai = useMemo(() => {
    // Dissabte i diumenge no tenen horari lectiu, però han de tenir columna
    const lect = DIES_SETMANA.map((dia) => horari.filter((h) => h.espai === nomSel && h.dia === dia));
    const res = wk.dates.map((d) => reserves.filter((r) => r.tipus === "espai" && r.ref === nomSel && esActiva(r) && d >= r.data && d <= finDe(r)));
    return { lect, res };
  }, [nomSel, reserves, wk.dates, horari]);
  if (!sel) return <Buit>No hi ha espais. Afegeix-ne des d'"Edició pestanyes".</Buit>;
  const proto = protocols[sel.nom];
  const entriesFor = (di, f) => [
    ...dadesEspai.lect[di].filter((h) => solapa(h.ini, h.fi, f.ini, f.fi)).map((h) => ({ label: h.label, color: BRAND.negre })),
    ...dadesEspai.res[di].filter((r) => marcaEn(r, wk.dates[di], f)).map((r) => ({ label: `${r.sol} · ${r.motiu || "reserva"}${esMultidia(r) ? ` · ${diaMes(r.data)}→${diaMes(finDe(r))}` : ""}`, ...colorDe(r), r })),
  ];
  const hintFor = proto ? (di, f) => proto.slots.some((s) => s.dia === DIES[di] && solapa(s.ini, s.fi, f.ini, f.fi)) : null;
  // Una franja amb classe lectiva queda bloquejada: no es pot reservar.
  // El cap de setmana no es reserva des de la graella: cal fer-ho amb "Reservar".
  const ocupadaLectiu = (di, f) => dadesEspai.lect[di].some((h) => solapa(h.ini, h.fi, f.ini, f.fi));
  const clickable = (di, f) => di < DIES.length && !ocupadaLectiu(di, f) && (proto ? hintFor(di, f) : true);
  const onCell = (di, f) => {
    if (proto) { const idx = proto.slots.findIndex((s) => s.dia === DIES[di] && solapa(s.ini, s.fi, f.ini, f.fi)); if (idx < 0) return; setPreset({ slotIdx: idx }); }
    else setPreset({ data: wk.dates[di], ini: f.ini, fi: f.fi });
    setObrirForm(true);
  };

  return (
    <div className="espais-layout">
      <aside className="espais-side">
        {espais.map((e) => (
          <button key={e.nom} className={"espai-row" + (e.nom === selNom ? " on" : "")} onClick={() => { setSelNom(e.nom); setObrirForm(false); }}>
            <span className="espai-nom">{e.nom}</span>
            {e.foraHorari && <span className="badge" style={{ background: BRAND.groc }}>Fora horari</span>}
          </button>
        ))}
      </aside>
      <section className="espais-detail">
        <div className="rowhead">
          <div><h2 className="h2" style={{ margin: "2px 0 2px" }}>{sel.nom}</h2><div className="card-meta">{sel.equipament}{sel.foraHorari ? " · reservable fora d'horari" : ""}</div></div>
          <button className="btn prim" onClick={() => { setPreset(null); setObrirForm(true); }}>Reservar</button>
        </div>
        <div className="legend">
          <span><i style={{ background: BRAND.negre }} /> Lectiu</span>
          <span><i style={{ background: BRAND.blau }} /> Confirmada</span>
          <span><i style={{ background: BRAND.groc }} /> Pendent</span>
          {proto && <span><i style={{ background: "#fdf0c9", border: "1px solid " + BRAND.groc }} /> Franja reservable</span>}
        </div>
        <p className="nota" style={{ margin: "0 0 8px" }}>Clica una franja lliure per reservar-hi{proto ? " (només les marcades)" : ""}. Clica una reserva existent per <b>editar-la o anul·lar-la</b>. Les classes lectives no es poden seleccionar.</p>
        <WeekNav wk={wk} />
        <WeekGrid entriesFor={entriesFor} hintFor={hintFor} onCell={onCell} clickable={clickable} dates={wk.dates} holidayOf={festiu} dies={DIES_SETMANA} onEntrada={onEditarReserva} />
        {proto
          ? <p className="nota" style={{ marginTop: 10 }}>Fora d'horari només es pot reservar a les franges marcades. {proto.nota}</p>
          : <p className="nota" style={{ marginTop: 10 }}>Les franges amb classe lectiva apareixen en negre i no es poden reservar.</p>}
        {obrirForm && <FormEspai e={sel} rol={rol} usuari={usuari} email={email} preset={preset} reserves={reserves} horari={horari} profes={profes} assignatures={assignatures} assigProfs={assigProfs} protocols={protocols} onClose={() => setObrirForm(false)} onSubmit={crearReserva} />}
      </section>
    </div>
  );
}

function FormEspai({ e, rol, usuari, email = "", preset, onClose, onSubmit, reserves = [], horari = [], profes = PROFES, assignatures = ASSIGNATURES, assigProfs = {}, protocols = PROTOCOLS }) {
  const proto = protocols[e.nom];
  const fora = !!proto;
  const esAlumne = rol === "Alumne";
  // Qui la confirma directament: l'administració, el responsable d'un espai
  // fora d'horari, i el personal del centre en els espais dins d'horari
  const confirmaDirecte = rol === "Administrador" || (fora ? email && email === e.responsable : !esAlumne);
  const [error, setError] = useState("");
  const [enviant, setEnviant] = useState(false);
  const responsableNom = e.responsable ? ((profes.find((p) => p.email === e.responsable) || {}).nom || e.responsable) : "";
  const initSlot = fora ? (preset?.slotIdx ?? 0) : 0;
  const [slotIdx, setSlotIdx] = useState(initSlot);
  const slot = fora ? proto.slots[slotIdx] : null;
  // Els protocols demanen 7 dies d'antelació: s'hi proposa la primera data vàlida
  const [data, setData] = useState(fora ? nextDateForDay(DIES.indexOf(proto.slots[initSlot].dia), ANTELACIO_DIES) : (preset?.data ?? avui()));
  const [ini, setIni] = useState(fora ? proto.slots[initSlot].ini : (preset?.ini ?? "09:00"));
  const [fi, setFi] = useState(fora ? proto.slots[initSlot].fi : (preset?.fi ?? "10:50"));
  const [persones, setPersones] = useState(2);
  const [periodica, setPeriodica] = useState(false);
  const [motiu, setMotiu] = useState("");
  const [assig, setAssig] = useState("");
  const [profs, setProfs] = useState([]);
  const triaSlot = (idx) => { setSlotIdx(idx); const s = proto.slots[idx]; setIni(s.ini); setFi(s.fi); setData(nextDateForDay(DIES.indexOf(s.dia), ANTELACIO_DIES)); setError(""); };
  const envia = async () => {
    const err = errorEspai({ espai: e.nom, fora, slot, max: proto && proto.max, data, ini, fi, persones, esAlumne, reserves, horari });
    if (err) { setError(err); return; }
    setError(""); setEnviant(true);
    const ok = await onSubmit({ tipus: "espai", ref: e.nom, refNom: e.nom, periodica, persones: fora ? +persones : undefined, data, torn: ini < "15:00" ? "mati" : "tarda", ini, fi, motiu, assignatura: assig, professors: profs, professor: profs[0] || "", foraHorari: fora });
    setEnviant(false);
    if (ok) onClose();
  };
  return (
    <Modal onClose={onClose} titol={`Reservar · ${e.nom}`}>
      <p className="modal-sub">{e.equipament}</p>
      <Camp l="Assignatura"><AssigSelect assignatures={assignatures} value={assig} onChange={(v) => { setAssig(v); setProfs((assigProfs[v] || []).slice(0, 3)); }} /></Camp>
      <ProfPicker profes={profes} sel={profs} setSel={setProfs} label="Professor/a Entrega" />
      {fora ? (
        <>
          <Camp l="Franja disponible (segons protocol)">
            <select value={slotIdx} onChange={(ev) => triaSlot(+ev.target.value)}>
              {proto.slots.map((s, i) => <option key={i} value={i}>{s.dia} · {s.ini}–{s.fi}</option>)}
            </select>
          </Camp>
          <Camp l={`Data (ha de ser ${slot.dia.toLowerCase()})`}><input type="date" value={data} min={esAlumne ? addDaysIso(avui(), ANTELACIO_DIES) : avui()} onChange={(ev) => { setData(ev.target.value); setError(""); }} /></Camp>
          <Camp l={`Persones (màx. ${proto.max})`}><input type="number" min="1" max={proto.max} step="1" value={persones} onChange={(ev) => setPersones(ev.target.value)} /></Camp>
        </>
      ) : (
        <>
          <Camp l="Data"><input type="date" value={data} min={avui()} onChange={(ev) => { setData(ev.target.value); setError(""); }} /></Camp>
          <div className="camp2"><Camp l="Inici"><input type="time" value={ini} onChange={(ev) => { setIni(ev.target.value); setError(""); }} /></Camp><Camp l="Fi"><input type="time" value={fi} onChange={(ev) => { setFi(ev.target.value); setError(""); }} /></Camp></div>
          <label className="check"><input type="checkbox" checked={periodica} onChange={(ev) => setPeriodica(ev.target.checked)} /> Reserva periòdica (mateixa franja cada setmana)</label>
          {periodica && (() => { const n = setmanesFinsFiCurs(data).length; return (
            <p className="modal-note" style={{ margin: "0 0 10px" }}>Es reservarà cada <b>{DIES[(new Date(data + "T00:00:00").getDay() + 6) % 7] || "setmana"}</b> fins al final de curs ({dfmt(CURS.fi)}): <b>{n} setmanes</b>, sense festius ni vacances. Les setmanes que ja estiguin ocupades se saltaran.</p>
          ); })()}
        </>
      )}
      <Camp l="Motiu"><textarea rows="2" value={motiu} onChange={(ev) => setMotiu(ev.target.value)} /></Camp>
      {fora ? <p className="modal-note">Espai <b>fora d'horari</b>: la validarà {responsableNom ? <b>{responsableNom}</b> : "el professorat responsable de l'espai"}, responsable de l'espai, que en rebrà un avís per correu. {proto.nota}</p>
        : (esAlumne ? <p className="modal-note">Com a alumne no pots reservar espais dins d'horari lectiu. Contacta amb el professorat.</p> : <p className="modal-note">El professorat de l'assignatura confirma la reserva automàticament.</p>)}
      {error && <p className="form-err" role="alert">{error}</p>}
      <div className="modal-act"><button className="btn ghost" onClick={onClose}>Cancel·la</button>
        <button className="btn prim" disabled={(!fora && esAlumne) || enviant} onClick={envia}>{enviant ? "Enviant…" : confirmaDirecte ? "Confirma reserva" : "Envia sol·licitud"}</button>
      </div>
    </Modal>
  );
}

/* ---------------- FORA D'HORARI ---------------- */
function ForaHorari({ espais, material, reserves, crearReserva, rol, usuari, email, profes, assignatures, assigProfs = {}, protocols = PROTOCOLS, horari = [] }) {
  const aules = useMemo(() => espais.filter((e) => e.foraHorari), [espais]);
  const maletes = useMemo(() => material.filter((m) => m.maleta), [material]);
  // Disponibilitat d'avui, només com a orientació: el formulari comprova la
  // de les dates que es triïn
  const ocupacioFora = useMemo(() => ocupacioPeriode(reserves, avui(), avui(), "00:00", "23:59"), [reserves]);
  const [sel, setSel] = useState(null);
  const [selM, setSelM] = useState(null);
  return (
    <div>
      <div className="hero small" style={{ borderLeftColor: BRAND.groc }}>
        <h1>Reserves fora d'horari lectiu</h1>
        <p>Per a projectes personals i lectius. Espais: només a les franges dels protocols, i les valida el professorat responsable de cada espai. Maletes: validades pel tutor/professor.</p>
      </div>
      <h2 className="h2">Aules disponibles fora d'horari</h2>
      <div className="grid">
        {aules.map((e) => {
          const p = protocols[e.nom];
          const resp = e.responsable ? ((profes.find((x) => x.email === e.responsable) || {}).nom || e.responsable) : "";
          // Finestres del protocol: els blocs seguits es mostren com un sol tram,
          // i un dia amb dues finestres separades (matí i tarda) surt dues vegades
          const dies = p ? [...new Set(p.slots.map((s) => s.dia))].flatMap((d) => {
            const f = p.slots.filter((s) => s.dia === d).sort((a, b) => a.ini.localeCompare(b.ini));
            const trams = [];
            for (const s of f) {
              const ult = trams[trams.length - 1];
              if (ult && ult.fi === s.ini) ult.fi = s.fi;
              else trams.push({ ini: s.ini, fi: s.fi });
            }
            return trams.map((t) => `${ABREV[d] || d.slice(0, 2)} ${t.ini}–${t.fi}`);
          }).join(" · ") : "";
          return (
            <button key={e.nom} className={"card" + (p ? "" : " card-off")} disabled={!p} onClick={() => p && setSel(e)}>
              <div className="card-top"><span className="codi">Aula</span>{p && <span className="badge" style={{ background: BRAND.groc }}>Màx. {p.max}</span>}</div>
              <div className="card-nom">{e.nom}</div>
              <div className="card-meta">{p ? dies : "Pendent de protocol: encara no s'hi pot reservar"}</div>
              {resp && <div className="card-meta" style={{ marginTop: 4 }}>Valida: <b>{resp}</b></div>}
            </button>
          );
        })}
      </div>
      <h2 className="h2" style={{ marginTop: 26 }}>Maletes en préstec</h2>
      <div className="grid">
        {maletes.map((m) => {
          const lliures = Math.max(0, m.unitats - (ocupacioFora.get(m.codi) || 0));
          return (
            <button key={m.codi} className="card" onClick={() => setSelM(m)}>
              <div className="card-top"><span className="codi">{m.codi}</span><Estat estat={lliures ? "Disponible" : "Prestat"} /></div>
              <div className="card-nom">{m.nom}</div><div className="stock"><b style={{ color: lliures ? TEXT.blau : BRAND.vermell }}>{lliures}</b> / {m.unitats} lliures avui</div>
            </button>
          );
        })}
      </div>
      {sel && <FormEspai e={sel} rol={rol} usuari={usuari} email={email} reserves={reserves} horari={horari} profes={profes} assignatures={assignatures} assigProfs={assigProfs} protocols={protocols} onClose={() => setSel(null)} onSubmit={crearReserva} />}
      {selM && <FormMaterial m={selM} rol={rol} usuari={usuari} reserves={reserves} profes={profes} assignatures={assignatures} assigProfs={assigProfs} onClose={() => setSelM(null)} onSubmit={crearReserva} />}
    </div>
  );
}

/* ---------------- SOL·LICITUDS ---------------- */
function Solicituds({ pendents, enPrestec, potAprovar, resolReserva, resolMolts, registrarRetorn, rol, validadorDe = () => "" }) {
  const meves = pendents.filter(potAprovar);
  const altres = pendents.filter((r) => !potAprovar(r));
  const grups = []; const perLot = {};
  meves.forEach((r) => {
    if (r.lot) { if (!perLot[r.lot]) { perLot[r.lot] = { lot: r.lot, items: [] }; grups.push(perLot[r.lot]); } perLot[r.lot].items.push(r); }
    else grups.push({ lot: null, items: [r] });
  });
  return (
    <div>
      <h2 className="h2">Sol·licituds pendents</h2>
      <p className="nota">Com a <b>{rol}</b> pots resoldre {meves.length} sol·licitud(s). Les llistes es poden aprovar senceres o ítem per ítem.</p>
      <div className="list">
        {grups.map((g) => {
          if (g.items.length > 1) {
            const first = g.items[0]; const ids = g.items.map((x) => x.id);
            return (
              <div key={g.lot} className="lot">
                <div className="lot-h">
                  <div className="lot-t">Llista de {first.sol} · {rangDates(first)}{first.assignatura ? ` · ${first.assignatura}` : ""}{(first.professors && first.professors.length) ? ` · ${first.professors.join(", ")}` : first.professor ? ` · ${first.professor}` : ""}<span className="lot-n">{g.items.length} ítems</span></div>
                  <div className="sol-act"><button className="btn danger-ghost sm" onClick={() => resolMolts(ids, "rebutjada")}>Rebutja tota</button><button className="btn prim sm" onClick={() => resolMolts(ids, "confirmada")}>Aprova tota la llista</button></div>
                </div>
                {g.items.map((r) => (
                  <div key={r.id} className="lot-item">
                    <span className="lot-dot" style={{ background: BRAND.blau }} />
                    <span className="lot-nom">{r.refNom}{r.quantitat ? ` ×${r.quantitat}` : ""}</span>
                    <div className="sol-act"><button className="btn ghost sm" onClick={() => resolReserva(r.id, "rebutjada")}>Rebutja</button><button className="btn prim sm" onClick={() => resolReserva(r.id, "confirmada")}>Aprova</button></div>
                  </div>
                ))}
              </div>
            );
          }
          const r = g.items[0];
          return (
            <div key={r.id} className="sol">
              <div className="sol-info"><FilaReserva r={r} inline /><div className="sol-sub">Sol·licitant: {r.sol} ({r.rol}){(r.professors && r.professors.length) ? ` · ${r.professors.join(", ")}` : r.professor ? ` · ${r.professor}` : ""}{(r.profsRecollida && r.profsRecollida.length) ? ` · recollida: ${r.profsRecollida.join(", ")}` : ""}{r.responsable ? ` · responsable: ${r.responsable.nom} (${r.responsable.email})` : ""}{r.assignatura ? ` · ${r.assignatura}` : ""}{r.persones ? ` · ${r.persones} persones` : ""}</div></div>
              <div className="sol-act"><button className="btn ghost" onClick={() => resolReserva(r.id, "rebutjada")}>Rebutja</button><button className="btn prim" onClick={() => resolReserva(r.id, "confirmada")}>Aprova</button></div>
            </div>
          );
        })}
        {meves.length === 0 && <Buit>No tens sol·licituds pendents de resoldre.</Buit>}
      </div>
      {altres.length > 0 && <>
        <h2 className="h2" style={{ marginTop: 24 }}>Altres pendents (consulta)</h2>
        <p className="nota">Les resol una altra persona. Els espais fora d'horari els valida el professorat responsable de cada espai.</p>
        <div className="list">{altres.map((r) => (
          <div key={r.id} className="sol">
            <div className="sol-info"><FilaReserva r={r} inline />
              {r.tipus === "espai" && r.foraHorari && <div className="sol-sub">Pendent de <b>{validadorDe(r) || "el professorat responsable de l'espai"}</b></div>}
            </div>
          </div>
        ))}</div></>}
      <Devolucions {...{ enPrestec, potAprovar, registrarRetorn }} />
    </div>
  );
}

function Devolucions({ enPrestec, potAprovar, registrarRetorn }) {
  const meus = enPrestec.filter(potAprovar);
  const grups = []; const perLot = {};
  meus.forEach((r) => {
    if (r.lot) { if (!perLot[r.lot]) { perLot[r.lot] = { lot: r.lot, items: [] }; grups.push(perLot[r.lot]); } perLot[r.lot].items.push(r); }
    else grups.push({ lot: null, items: [r] });
  });
  return (
    <>
      <h2 className="h2" style={{ marginTop: 28 }}>Material en préstec · devolucions</h2>
      <p className="nota">Quan es retorni el material, registra la devolució. Si està trencat o ha desaparegut, cal indicar el motiu i el material queda fora de circulació.</p>
      <div className="list">
        {grups.length === 0 && <Buit>No hi ha material en préstec pendent de retornar.</Buit>}
        {grups.map((g) => {
          const first = g.items[0]; const ids = g.items.map((x) => x.id); const llista = g.items.length > 1;
          return (
            <div key={g.lot || first.id} className="lot prestec">
              <div className="lot-h">
                <div className="lot-t">{llista ? "Llista de " : ""}{first.sol} · {rangDates(first)}{first.assignatura ? ` · ${first.assignatura}` : ""}
                  {llista ? <span className="lot-n">{g.items.length} ítems</span> : <span className="lot-n">{first.refNom}{first.quantitat ? ` ×${first.quantitat}` : ""}</span>}</div>
                <AccionsRetorn ids={ids} registrarRetorn={registrarRetorn} etiqueta="tot" />
              </div>
              {llista && g.items.map((r) => (
                <div key={r.id} className="lot-item">
                  <span className="lot-dot" style={{ background: "#7a5cc4" }} />
                  <span className="lot-nom">{r.refNom}{r.quantitat ? ` ×${r.quantitat}` : ""}</span>
                  <AccionsRetorn ids={[r.id]} registrarRetorn={registrarRetorn} />
                </div>
              ))}
            </div>
          );
        })}
      </div>
    </>
  );
}

function AccionsRetorn({ ids, registrarRetorn, etiqueta }) {
  const [mode, setMode] = useState(null);
  const [motiu, setMotiu] = useState("");
  if (mode) {
    const tit = mode === "trencat" ? "Motiu del desperfecte" : "Què ha passat amb el material";
    return (
      <div className="retmotiu">
        <div className="retmotiu-t">{mode === "trencat" ? "Marcar com a TRENCAT" : "Marcar com a DESAPAREGUT"}{etiqueta ? " · tota la llista" : ""}</div>
        <textarea rows="2" placeholder={tit + "…"} value={motiu} onChange={(e) => setMotiu(e.target.value)} autoFocus />
        <div className="retmotiu-a">
          <button className="btn ghost sm" onClick={() => { setMode(null); setMotiu(""); }}>Cancel·la</button>
          <button className="btn danger sm" disabled={!motiu.trim()} onClick={() => { registrarRetorn(ids, mode, motiu.trim()); setMode(null); setMotiu(""); }}>Confirma</button>
        </div>
        {!motiu.trim() && <p className="nota" style={{ margin: "6px 0 0" }}>Cal indicar el motiu per continuar.</p>}
      </div>
    );
  }
  return (
    <div className="sol-act">
      <button className="btn danger-ghost sm" onClick={() => setMode("perdut")}>Desaparegut</button>
      <button className="btn danger-ghost sm" onClick={() => setMode("trencat")}>Trencat</button>
      <button className="btn ok sm" onClick={() => registrarRetorn(ids, "retornada")}>Retornat{etiqueta ? " correctament" : ""}</button>
    </div>
  );
}

/* ---------------- HISTORIAL + EDICIÓ/ANUL·LACIÓ ---------------- */
function Reparacions({ incidencies, setMaterial, notifica }) {
  const [filtre, setFiltre] = useState("tots");
  const llista = incidencies.filter((m) => filtre === "tots" || (filtre === "rep" ? m.estat === "Reparació" : m.estat === "Perdut"));
  const resoldre = (codi) => {
    setMaterial((ms) => ms.map((m) => (m.codi === codi ? { ...m, estat: "Disponible", incidencia: undefined } : m)));
    notifica("Incidència resolta: el material torna a estar disponible.");
    if (!DEMO) db.actualitzaMaterial(codi, { estat: "Disponible", incidencia: null }).catch((e) => notifica("Error desant: " + e.message));
  };
  const canviaEstat = (codi, estat) => {
    setMaterial((ms) => ms.map((m) => (m.codi === codi ? { ...m, estat } : m)));
    if (!DEMO) db.actualitzaMaterial(codi, { estat }).catch((e) => notifica("Error desant: " + e.message));
  };
  // La nota es desa un moment després de deixar d'escriure. Abans el
  // temporitzador es perdia a cada tecla i s'enviava una escriptura per lletra.
  const temps = useRef({});
  const nota = (codi, v) => {
    const m0 = incidencies.find((m) => m.codi === codi);
    const nova = { ...((m0 && m0.incidencia) || {}), nota: v };
    setMaterial((ms) => ms.map((m) => (m.codi === codi ? { ...m, incidencia: nova } : m)));
    if (DEMO) return;
    clearTimeout(temps.current[codi]);
    temps.current[codi] = setTimeout(() => db.actualitzaMaterial(codi, { incidencia: nova }).catch((e) => notifica("No s'ha desat la nota: " + e.message)), 800);
  };
  const nRep = incidencies.filter((m) => m.estat === "Reparació").length;
  const nPer = incidencies.filter((m) => m.estat === "Perdut").length;
  return (
    <div>
      <div className="rowhead">
        <h2 className="h2">Reparacions i incidències</h2>
        <div className="toolbar">
          {[["tots", `Tots (${incidencies.length})`], ["rep", `En reparació (${nRep})`], ["per", `Desapareguts (${nPer})`]].map(([k, l]) => (
            <button key={k} className={"btn sm " + (filtre === k ? "prim" : "ghost")} onClick={() => setFiltre(k)}>{l}</button>
          ))}
        </div>
      </div>
      <p className="nota">Material fora de circulació. Quan estigui reparat o recuperat, marca'l com a resolt i tornarà a estar disponible per reservar.</p>
      <div className="list">
        {llista.length === 0 && <Buit>No hi ha material en reparació ni desaparegut.</Buit>}
        {llista.map((m) => (
          <div key={m.codi} className={"rep-row" + (m.estat === "Perdut" ? " perdut" : "")}>
            <div className="rep-main">
              <div className="rep-t">{m.nom} <span className="mmeta">· {m.codi} · {m.marca} · {m.ubic}</span></div>
              <div className="rep-sub">
                <Estat estat={m.estat} />
                {m.incidencia && <span className="mmeta"> {m.incidencia.tipus === "perdut" ? "Desaparegut" : "Trencat"} el {m.incidencia.data}{m.incidencia.per ? ` · últim ús: ${m.incidencia.per}` : ""}</span>}
              </div>
              <input className="cell repnota" placeholder="Nota de seguiment (pressupost, enviat a reparar…)" value={(m.incidencia && m.incidencia.nota) || ""} onChange={(e) => nota(m.codi, e.target.value)} />
            </div>
            <div className="sol-act">
              {m.estat === "Perdut"
                ? <button className="btn ghost sm" onClick={() => canviaEstat(m.codi, "Reparació")}>Passa a reparació</button>
                : <button className="btn ghost sm" onClick={() => canviaEstat(m.codi, "Perdut")}>Marca desaparegut</button>}
              <button className="btn ok sm" onClick={() => resoldre(m.codi)}>Resolt · torna a disponible</button>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function Historial({ reserves, onEdit }) {
  const [limit, setLimit] = useState(60);
  const mostra = reserves.slice(0, limit);
  return (
    <div>
      <h2 className="h2">Historial i traçabilitat</h2>
      <p className="nota">Clica una reserva per veure'n el detall; si la gestiones tu, també la pots editar o anul·lar. {reserves.length} registres.</p>
      <div className="tblwrap"><table className="tbl"><thead><tr><th>Tipus</th><th>Referència</th><th>Assignatura</th><th>Sol·licitant</th><th>Data</th><th>Franja</th><th>Estat</th></tr></thead>
        <tbody>{mostra.map((r) => (
          <tr key={r.id} className="trclic" onClick={() => onEdit && onEdit(r)}><td>{r.tipus === "material" ? "Material" : "Espai"}{r.foraHorari ? " · fora" : ""}</td><td>{r.refNom}{r.quantitat ? ` ×${r.quantitat}` : ""}</td><td>{r.assignatura || "—"}</td><td>{r.sol}</td><td>{r.data}{(r.dataFi && r.dataFi !== r.data) ? ` → ${r.dataFi}` : ""}</td><td>{r.ini}–{r.fi}</td><td><Estat estat={estatVis(r.estat)} /></td></tr>
        ))}</tbody></table></div>
      {reserves.length > limit && <button className="btn ghost" style={{ width: "100%", marginTop: 12 }} onClick={() => setLimit((l) => l + 100)}>Mostra'n més ({reserves.length - limit} restants)</button>}
    </div>
  );
}

function EditReserva({ r, onClose, onSave, onAnular, espais = [], nomesLectura = false, esAlumne = false }) {
  const [ref, setRef] = useState(r.ref);
  const [quant, setQuant] = useState(r.quantitat || 1);
  const [data, setData] = useState(r.data);
  const [dataFi, setDataFi] = useState(r.dataFi || r.data);
  const [ini, setIni] = useState(r.ini);
  const [fi, setFi] = useState(r.fi);
  const [motiu, setMotiu] = useState(r.motiu || "");
  const [confirma, setConfirma] = useState(false);
  // Què es pot fer, d'acord amb el que permet la base de dades:
  //  · personal del centre: editar les reserves actives i anul·lar les que no s'han recollit
  //  · alumnat: només anul·lar les seves, pendents o aprovades; per canviar
  //    dates cal anul·lar-la i fer-ne una de nova (el professorat l'ha de tornar a validar)
  //  · una reserva tancada (retornada, rebutjada, trencada…) ja no es toca:
  //    és l'historial i, si hi va haver incidència, n'és el registre
  const activa = ["pendent", "confirmada", "prestec"].includes(r.estat);
  const potAnular = !nomesLectura && ["pendent", "confirmada"].includes(r.estat);
  const potEditar = !nomesLectura && !esAlumne && activa;
  const anul = !potEditar;
  return (
    <Modal onClose={onClose} titol={`${potEditar ? "Editar reserva" : "Detall de la reserva"} · ${r.refNom}`}>
      <p className="modal-sub">{r.tipus === "material" ? "Material" : "Espai"}{r.quantitat ? ` ×${r.quantitat}` : ""} · {r.sol} · <Estat estat={estatVis(r.estat)} /></p>
      {r.tipus === "espai" && espais.length > 0 && (
        <Camp l="Espai"><select value={ref} disabled={anul} onChange={(e) => setRef(e.target.value)}>
          {(espais.some((e) => e.nom === ref) ? espais : [{ nom: ref }, ...espais]).map((e) => <option key={e.nom}>{e.nom}</option>)}
        </select></Camp>
      )}
      {r.tipus === "material" && (
        <Camp l="Unitats"><input type="number" min="1" value={quant} disabled={anul} onChange={(e) => setQuant(Math.max(1, +e.target.value))} /></Camp>
      )}
      <div className="camp2"><Camp l="Del dia"><input type="date" value={data} disabled={anul} onChange={(e) => { const v = e.target.value; setData(v); if (v > dataFi) setDataFi(v); }} /></Camp><Camp l="Fins al dia"><input type="date" value={dataFi} min={data} disabled={anul} onChange={(e) => setDataFi(e.target.value)} /></Camp></div>
      <div className="camp2"><Camp l={dataFi > data ? "Hora de recollida" : "Inici"}><input type="time" value={ini} disabled={anul} onChange={(e) => setIni(e.target.value)} /></Camp><Camp l={dataFi > data ? "Hora de retorn" : "Fi"}><input type="time" value={fi} disabled={anul} onChange={(e) => setFi(e.target.value)} /></Camp></div>
      <Camp l="Motiu"><textarea rows="2" value={motiu} disabled={anul} onChange={(e) => setMotiu(e.target.value)} /></Camp>
      {confirma && <p className="modal-note" style={{ background: "#fdecec" }}>Segur que vols anul·lar aquesta reserva? L'espai o el material quedarà lliure per a una altra persona.</p>}
      {nomesLectura && <p className="modal-note">Aquesta reserva és d'una altra persona: la pots consultar, però no modificar.</p>}
      {!nomesLectura && esAlumne && activa && <p className="modal-note">{r.estat === "prestec"
        ? "Ja tens aquest material: quan el tornis, el professorat en registrarà la devolució."
        : "Per canviar dates o hores, anul·la-la i fes-ne una de nova: el professorat l'haurà de tornar a validar."}</p>}
      {!nomesLectura && !esAlumne && r.estat === "prestec" && <p className="modal-note">El material ja s'ha recollit: no s'anul·la, se'n registra la devolució a «Sol·licituds».</p>}
      {!nomesLectura && !activa && <p className="modal-note">Aquesta reserva està tancada ({estatVis(r.estat).toLowerCase()}): queda a l'historial i ja no es pot modificar.</p>}
      <div className="modal-act" style={{ justifyContent: "space-between" }}>
        {potAnular
          ? (confirma
            ? <button className="btn danger" onClick={onAnular}>Sí, anul·la</button>
            : <button className="btn danger-ghost" onClick={() => setConfirma(true)}>Anul·lar reserva</button>)
          : <span />}
        <div style={{ display: "flex", gap: 10 }}>
          <button className="btn ghost" onClick={onClose}>Tanca</button>
          {potEditar && <button className="btn prim" onClick={() => onSave({ data, dataFi, ini, fi, motiu, ...(r.tipus === "espai" ? { ref, refNom: ref } : { quantitat: quant }) })}>Desa canvis</button>}
        </div>
      </div>
    </Modal>
  );
}

/* ---------------- DADES: inventari editable + import/export ---------------- */
function Admin({ material, setMaterial, notifica }) {
  const [nou, setNou] = useState({ codi: "", nom: "", cat: "Vídeo", marca: "", unitats: 1, ubic: "", codiBarres: "" });
  const fileRef = useRef(null);
  const [qrItem, setQrItem] = useState(null);
  const [previsualitza, setPrevisualitza] = useState(null);
  const [cerca, setCerca] = useState("");
  const [limit, setLimit] = useState(50);
  const visibles = useMemo(() => {
    const q = cerca.trim().toLowerCase();
    if (!q) return material;
    return material.filter((m) => m.codi.toLowerCase().includes(q) || (m.nom || "").toLowerCase().includes(q) || (m.marca || "").toLowerCase().includes(q) || (m.ubic || "").toLowerCase().includes(q));
  }, [material, cerca]);
  // Les categories surten de l'inventari real (abans era una llista fixa que
  // no coincidia amb la de la base de dades)
  const cats = useMemo(() => [...new Set([...material.map((m) => m.cat).filter(Boolean), "Maletes préstec"])].sort((a, b) => a.localeCompare(b, "ca")), [material]);
  const ESTATS_MAT = ["Disponible", "Prestat", "Reparació", "Perdut"];
  const [perEsborrar, setPerEsborrar] = useState(null);

  const afegir = () => {
    const codi = nou.codi.trim(), nom = nou.nom.trim(), u = Number(nou.unitats);
    if (!codi || !nom) return notifica("Cal com a mínim CODI i nom.");
    if (material.some((m) => m.codi.toLowerCase() === codi.toLowerCase())) return notifica("Ja existeix aquest CODI.");
    if (!Number.isInteger(u) || u < 1) return notifica("Les unitats han de ser un nombre enter, com a mínim 1.");
    const nouMat = { ...nou, codi, nom, unitats: u, estat: "Disponible", maleta: nou.cat === "Maletes préstec" };
    setMaterial((m) => [nouMat, ...m]);
    setNou({ codi: "", nom: "", cat: nou.cat, marca: "", unitats: 1, ubic: "", codiBarres: "" }); notifica("Material afegit.");
    if (!DEMO) db.afegeixMaterial(nouMat).catch((e) => { setMaterial((m) => m.filter((x) => x.codi !== codi)); notifica("No s'ha afegit: " + e.message); });
  };
  const eliminar = (codi) => {
    const abans = material;
    setMaterial((m) => m.filter((x) => x.codi !== codi)); setPerEsborrar(null); notifica("Material eliminat.");
    if (!DEMO) db.esborraMaterial(codi).catch((e) => { setMaterial(abans); notifica("No s'ha esborrat: " + e.message); });
  };
  const upd = (codi, patch) => {
    const abans = material;
    setMaterial((m) => m.map((x) => (x.codi === codi ? { ...x, ...patch } : x)));
    if (!DEMO) db.actualitzaMaterial(codi, patch).catch((e) => { setMaterial(abans); notifica("No s'ha desat: " + e.message); });
  };
  const unitatsValides = (n) => (!Number.isInteger(n) || n < 0 ? "Les unitats han de ser un nombre enter (0 o més)." : null);

  const COLS = ["codi", "qr", "nom", "cat", "marca", "unitats", "ubic", "estat", "codiBarres"];
  const exportaCSV = async () => {
    const Papa = await carregaPapa();
    const csv = Papa.unparse(material.map((m) => Object.fromEntries(COLS.map((c) => [c, c === "qr" ? qrDe(m.codi) : (m[c] ?? "")]))));
    baixa("inventari_itaeb.csv", new Blob([csv], { type: "text/csv;charset=utf-8;" }));
  };
  const exportaXLSX = async () => {
    const XLSX = await carregaXLSX();
    const ws = XLSX.utils.json_to_sheet(material.map((m) => Object.fromEntries(COLS.map((c) => [c, c === "qr" ? qrDe(m.codi) : (m[c] ?? "")]))));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Inventari");
    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    baixa("inventari_itaeb.xlsx", new Blob([out], { type: "application/octet-stream" }));
  };
  const importa = async (file) => {
    const Papa = await carregaPapa();
    const XLSX = await carregaXLSX();
    const fin = (rows) => {
      // Una columna absent o una cel·la buida vol dir «no ho canviïs». Abans,
      // sense columna de categoria tot passava a «Altres», i sense columna
      // d'unitats tot el material passava a tenir 1 unitat.
      const txt = (x) => (x === undefined || x === null ? "" : String(x).trim());
      const nets = rows.filter((r) => txt(r.codi)).map((r) => {
        const u = txt(r.unitats) === "" ? undefined : Number(r.unitats);
        const est = ESTATS_MAT.find((s) => s.toLowerCase() === txt(r.estat).toLowerCase());
        return {
          codi: txt(r.codi), nom: txt(r.nom), cat: txt(r.cat), marca: txt(r.marca),
          unitats: Number.isInteger(u) && u >= 0 ? u : undefined, ubic: txt(r.ubic), estat: est || "", codiBarres: txt(r.codiBarres),
        };
      });
      if (!nets.length) return notifica("No s'han trobat files amb columna 'codi'.");
      const actuals = new Map(material.map((m) => [m.codi, m]));
      const codisNous = new Set(nets.map((n) => n.codi));
      const nous = nets.filter((n) => !actuals.has(n.codi));
      const actualitzats = nets.filter((n) => actuals.has(n.codi));
      const absents = material.filter((m) => !codisNous.has(m.codi));
      setPrevisualitza({ nets, nous: nous.length, actualitzats: actualitzats.length, absents: absents.map((m) => m.codi) });
    };
    if (file.name.toLowerCase().endsWith(".csv")) Papa.parse(file, { header: true, skipEmptyLines: true, complete: (res) => fin(res.data) });
    else {
      const reader = new FileReader();
      reader.onload = (ev) => { const wb = XLSX.read(ev.target.result, { type: "array" }); fin(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]])); };
      reader.readAsArrayBuffer(file);
    }
  };

  // Aplica la importació ACTUALITZANT PER CODI: no esborra l'inventari ni perd estats.
  const aplicaImportacio = () => {
    const { nets } = previsualitza;
    const perCodi = new Map(nets.map((n) => [n.codi, n]));
    // Es combina amb el que ja hi ha i s'envia el resultat sencer: el fitxer
    // només canvia el que porta escrit (una cel·la buida no esborra res)
    const combina = (m, n) => ({
      ...m,
      nom: n.nom || m.nom, cat: n.cat || m.cat, marca: n.marca || m.marca,
      unitats: n.unitats !== undefined ? n.unitats : m.unitats, ubic: n.ubic || m.ubic,
      estat: n.estat || m.estat, codiBarres: n.codiBarres || m.codiBarres,
    });
    const actualitzats = material.filter((m) => perCodi.has(m.codi)).map((m) => combina(m, perCodi.get(m.codi)));
    const existents = new Set(material.map((m) => m.codi));
    const afegits = nets.filter((n) => !existents.has(n.codi)).map((n) => ({
      ...n, nom: n.nom || n.codi, cat: n.cat || "Altres", marca: n.marca || "—", unitats: n.unitats !== undefined ? n.unitats : 1,
      ubic: n.ubic || "Magatzem", estat: n.estat || "Disponible", maleta: (n.cat || "").toLowerCase().includes("malet"),
    }));
    const perCodiNou = new Map(actualitzats.map((m) => [m.codi, m]));
    const abans = material;
    setMaterial((ms) => [...afegits, ...ms.map((m) => perCodiNou.get(m.codi) || m)]);
    setPrevisualitza(null);
    if (DEMO) return notifica(`Importació aplicada: ${afegits.length} nous, ${actualitzats.length} actualitzats.`);
    notifica("Desant la importació…");
    db.importaMaterial([...afegits, ...actualitzats])
      .then(() => notifica(`Importació desada: ${afegits.length} nous, ${actualitzats.length} actualitzats.`))
      .catch((e) => { setMaterial(abans); notifica("No s'ha desat la importació: " + e.message); });
  };

  return (
    <div>
      <div className="rowhead">
        <h2 className="h2">Inventari (edició)</h2>
        <div className="toolbar">
          <button className="btn ghost sm" onClick={() => fileRef.current && fileRef.current.click()}>Importa CSV/Excel</button>
          <button className="btn ghost sm" onClick={exportaCSV}>Exporta CSV</button>
          <button className="btn ghost sm" onClick={exportaXLSX}>Exporta Excel</button>
          <button className="btn ghost sm" onClick={() => imprimirQRs(material)}>Imprimeix etiquetes QR</button>
          <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }} onChange={(e) => { if (e.target.files[0]) importa(e.target.files[0]); e.target.value = ""; }} />
        </div>
      </div>
      <p className="nota">Edita qualsevol cel·la: es desa quan en surts o prems Retorn. En importar, l'inventari <b>s'actualitza per codi</b>: només canvia el que el fitxer porta escrit, es respecten els estats (prestat, reparació) i el que no aparegui al fitxer no s'esborra. Veuràs un resum abans d'aplicar.</p>
      <div className="addrow">
        <input aria-label="Codi del material nou" placeholder="CODI" value={nou.codi} onChange={(e) => setNou({ ...nou, codi: e.target.value })} />
        <input aria-label="Nom del material nou" placeholder="Nom" value={nou.nom} onChange={(e) => setNou({ ...nou, nom: e.target.value })} />
        <select aria-label="Categoria del material nou" value={nou.cat} onChange={(e) => setNou({ ...nou, cat: e.target.value })}>{[...new Set([nou.cat, ...cats])].map((c) => <option key={c}>{c}</option>)}</select>
        <input aria-label="Marca del material nou" placeholder="Marca" value={nou.marca} onChange={(e) => setNou({ ...nou, marca: e.target.value })} />
        <input aria-label="Unitats del material nou" type="number" min="1" step="1" style={{ width: 64 }} value={nou.unitats} onChange={(e) => setNou({ ...nou, unitats: e.target.value })} />
        <input aria-label="Ubicació del material nou" placeholder="Ubicació" value={nou.ubic} onChange={(e) => setNou({ ...nou, ubic: e.target.value })} />
        <input aria-label="Codi de barres del material nou" placeholder="Codi barres/QR" value={nou.codiBarres} onChange={(e) => setNou({ ...nou, codiBarres: e.target.value })} />
        <button className="btn prim sm" onClick={afegir}>Afegeix</button>
      </div>
      <div className="filtres">
        <input className="cercabox" aria-label="Cerca a l'inventari" placeholder="Cerca per nom, codi, marca o ubicació…" value={cerca} onChange={(e) => { setCerca(e.target.value); setLimit(50); }} />
        <span className="nota" style={{ margin: 0, alignSelf: "center" }}>{visibles.length} de {material.length}</span>
      </div>
      <div className="tblwrap">
        <table className="tbl"><thead><tr><th>CODI</th><th>Codi QR</th><th>Nom</th><th>Cat.</th><th>Marca</th><th>Uni.</th><th>Ubicació</th><th>Estat</th><th>Codi barres (opc.)</th><th><span className="sr">Esborra</span></th></tr></thead>
          <tbody>{visibles.slice(0, limit).map((m) => (
            <tr key={m.codi}>
              <td className="mono">{m.codi}</td>
              <td className="mono qrcell">{qrDe(m.codi)}<button className="qbtn" title="Veure/imprimir QR" aria-label={`QR de ${m.codi}`} onClick={() => setQrItem(m)}>▣</button></td>
              <td><CellaEditable valor={m.nom} valida={(v) => (v ? null : "El nom no pot quedar buit.")} onDesa={(v, err) => err ? notifica(err) : upd(m.codi, { nom: v })} /></td>
              <td><select className="cell" aria-label={`Categoria de ${m.codi}`} value={m.cat} onChange={(e) => upd(m.codi, { cat: e.target.value })}>{[...new Set([...cats, m.cat])].map((c) => <option key={c}>{c}</option>)}</select></td>
              <td><CellaEditable valor={m.marca} onDesa={(v) => upd(m.codi, { marca: v })} /></td>
              <td><CellaEditable tipus="number" valor={m.unitats} style={{ width: 52 }} valida={unitatsValides} onDesa={(v, err) => err ? notifica(err) : upd(m.codi, { unitats: v })} /></td>
              <td><CellaEditable valor={m.ubic} onDesa={(v) => upd(m.codi, { ubic: v })} /></td>
              <td><select className="cell" aria-label={`Estat de ${m.codi}`} value={m.estat} onChange={(e) => upd(m.codi, { estat: e.target.value })}>{ESTATS_MAT.map((s) => <option key={s}>{s}</option>)}</select></td>
              <td><CellaEditable valor={m.codiBarres || ""} placeholder="—" onDesa={(v) => upd(m.codi, { codiBarres: v })} /></td>
              <td><button className="x" aria-label={`Esborra ${m.codi}`} onClick={() => setPerEsborrar(m)}>✕</button></td>
            </tr>
          ))}</tbody></table>
      </div>
      {perEsborrar && <Confirma titol="Esborrar material" text={<>Segur que vols esborrar <b>{perEsborrar.nom}</b> ({perEsborrar.codi}) de l'inventari? No es pot desfer. Les reserves que en tingui es conserven a l'historial, però el material deixarà d'aparèixer per reservar.</>} onNo={() => setPerEsborrar(null)} onSi={() => eliminar(perEsborrar.codi)} />}
      {visibles.length > limit && (
        <button className="btn ghost" style={{ width: "100%", marginTop: 12 }} onClick={() => setLimit((l) => l + 100)}>
          Mostra'n més ({visibles.length - limit} restants)
        </button>
      )}
      {qrItem && <ModalQR m={qrItem} onClose={() => setQrItem(null)} />}
      {previsualitza && (
        <Modal titol="Confirmar importació" onClose={() => setPrevisualitza(null)}>
          <p className="modal-sub">Resum abans d'aplicar els canvis</p>
          <div className="list">
            <div className="fila"><span className="fila-dot" style={{ background: BRAND.blau }} /><div className="fila-main"><div className="fila-nom">{previsualitza.nous} referències noves</div><div className="fila-meta">S'afegiran a l'inventari</div></div></div>
            <div className="fila"><span className="fila-dot" style={{ background: BRAND.groc }} /><div className="fila-main"><div className="fila-nom">{previsualitza.actualitzats} actualitzades</div><div className="fila-meta">Nom, marca, unitats i ubicació. Es conserva l'estat (prestat, reparació…) i el codi de barres</div></div></div>
            <div className="fila"><span className="fila-dot" style={{ background: "#9aa0a6" }} /><div className="fila-main"><div className="fila-nom">{previsualitza.absents.length} no apareixen al fitxer</div><div className="fila-meta">{previsualitza.absents.length ? "NO s'esborraran; revisa-les manualment si cal donar-les de baixa" : "Cap"}</div></div></div>
          </div>
          {previsualitza.absents.length > 0 && <p className="modal-note">Codis absents: <span className="mono">{previsualitza.absents.slice(0, 12).join(", ")}{previsualitza.absents.length > 12 ? "…" : ""}</span></p>}
          <div className="modal-act"><button className="btn ghost" onClick={() => setPrevisualitza(null)}>Cancel·la</button><button className="btn prim" onClick={aplicaImportacio}>Aplica la importació</button></div>
        </Modal>
      )}
    </div>
  );
}

function ModalQR({ m, onClose }) {
  const val = qrDe(m.codi);
  const src = `https://api.qrserver.com/v1/create-qr-code/?size=220x220&data=${encodeURIComponent(val)}`;
  return (
    <Modal titol={`Codi QR · ${m.codi}`} onClose={onClose}>
      <p className="modal-sub">{m.nom}</p>
      <div style={{ textAlign: "center" }}>
        <img src={src} alt={`QR ${val}`} width="220" height="220" style={{ border: "1px solid #eee", borderRadius: 10, padding: 8 }} />
        <p className="mono" style={{ fontSize: 12, marginTop: 8 }}>{val}</p>
      </div>
      <p className="modal-note">Enganxa aquesta etiqueta al material. En escanejar-la des de "Reserva per escaneig", l'aplicació hi reconeixerà el codi <b>{m.codi}</b>.</p>
      <div className="modal-act"><button className="btn ghost" onClick={onClose}>Tanca</button><button className="btn prim" onClick={() => imprimirQRs([m])}>Imprimeix</button></div>
    </Modal>
  );
}

// El full d'etiquetes s'escriu com a HTML: el nom i el codi s'han d'escapar.
// Abans, un nom de material amb codi HTML s'executava dins la finestra,
// amb accés a la sessió de qui imprimia.
const escHTML = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
function imprimirQRs(items) {
  const cel = items.map((m) => {
    const val = qrDe(m.codi);
    const src = `https://api.qrserver.com/v1/create-qr-code/?size=150x150&data=${encodeURIComponent(val)}`;
    return `<div class="et"><img src="${escHTML(src)}" alt=""><div class="c">${escHTML(m.codi)}</div><div class="n">${escHTML((m.nom || "").slice(0, 34))}</div></div>`;
  }).join("");
  const w = window.open("", "_blank");
  if (!w) return;
  w.document.write(`<html><head><title>Etiquetes QR · ITAEB</title><style>
    body{font-family:Arial,sans-serif;margin:14px;display:flex;flex-wrap:wrap;gap:10px}
    .et{width:150px;border:1px solid #ddd;border-radius:8px;padding:8px;text-align:center;page-break-inside:avoid}
    .et img{width:120px;height:120px}
    .c{font-family:monospace;font-size:11px;font-weight:bold;margin-top:4px}
    .n{font-size:9px;color:#555;line-height:1.2}
  </style></head><body>${cel}</body></html>`);
  w.document.close();
}

/* ---------------- PROFESSORAT I ASSIGNATURES ---------------- */
function Persones({ profes, setProfes, alumnes, setAlumnes, assignatures, setAssignatures, espais, setEspais, notifica, rol, staff = [] }) {
  return (
    <div>
      <h2 className="h2">Edició pestanyes</h2>
      <p className="nota">Edita el professorat i les assignatures dels desplegables de reserva, i els espais que apareixen a "Reserva d'espais". Els canvis es desen a la base de dades.</p>
      <div className="two-col">
        <EditProfes profes={profes} setProfes={setProfes} notifica={notifica} rol={rol} />
        <EditAssignatures items={assignatures} setItems={setAssignatures} notifica={notifica} />
      </div>
      {rol === "Administrador" && <div style={{ marginTop: 22 }}><GestioAlumnat alumnes={alumnes} setAlumnes={setAlumnes} notifica={notifica} staff={staff} profes={profes} /></div>}
      <div style={{ marginTop: 22 }}><EditEspais espais={espais} setEspais={setEspais} notifica={notifica} /></div>
    </div>
  );
}

function GestioAlumnat({ alumnes, setAlumnes, notifica, staff = [], profes = [] }) {
  const fileRef = useRef(null);
  const COLS = ["nom", "email", "grup"];
  const exportaCSV = async () => {
    const Papa = await carregaPapa();
    const csv = Papa.unparse(alumnes.map((a) => Object.fromEntries(COLS.map((c) => [c, a[c] ?? ""]))));
    baixa("alumnat_itaeb.csv", new Blob([csv], { type: "text/csv;charset=utf-8;" }));
  };
  const exportaXLSX = async () => {
    const XLSX = await carregaXLSX();
    const ws = XLSX.utils.json_to_sheet(alumnes.map((a) => Object.fromEntries(COLS.map((c) => [c, a[c] ?? ""]))));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Alumnat");
    baixa("alumnat_itaeb.xlsx", new Blob([XLSX.write(wb, { bookType: "xlsx", type: "array" })], { type: "application/octet-stream" }));
  };
  const importa = async (file) => {
    const Papa = await carregaPapa();
    const XLSX = await carregaXLSX();
    const fin = (rows) => {
      const t = (x) => String(x ?? "").trim();
      const totes = rows.map((r) => ({ nom: t(r.nom || r.Nom), email: t(r.email || r.Email || r.correu).toLowerCase(), grup: t(r.grup || r.Grup) }))
        .filter((a) => a.nom && a.email);
      // Es descarten els correus de fora del centre (farien fallar tota la
      // importació) i els del personal: importar-los com a alumnes els
      // trauria els permisos de professorat o de consergeria.
      const personal = new Set([...staff, ...profes.map((p) => p.email)].map((e) => String(e).toLowerCase()));
      const deFora = totes.filter((a) => !/^[^@\s]+@itaeb\.cat$/.test(a.email));
      const dePersonal = totes.filter((a) => personal.has(a.email));
      const nets = totes.filter((a) => /^[^@\s]+@itaeb\.cat$/.test(a.email) && !personal.has(a.email));
      if (!nets.length) return notifica("No s'han trobat files vàlides amb columnes 'nom' i 'email' (@itaeb.cat).");
      const saltats = [deFora.length ? `${deFora.length} amb correu que no és @itaeb.cat` : "", dePersonal.length ? `${dePersonal.length} que són del personal del centre` : ""].filter(Boolean).join(" i ");
      // La llista de pantalla s'actualitza sense perdre qui no era al fitxer
      const perEmail = new Map(alumnes.map((a) => [a.email, a]));
      nets.forEach((a) => perEmail.set(a.email, a));
      setAlumnes([...perEmail.values()].sort((a, b) => a.nom.localeCompare(b.nom, "ca")));
      if (DEMO) return notifica(`Alumnat importat: ${nets.length} registres.${saltats ? ` Saltats: ${saltats}.` : ""}`);
      notifica(`Desant ${nets.length} registres…`);
      db.desaUsuaris(nets, "alumne")
        .then(() => notifica(`Alumnat desat: ${nets.length} registres.${saltats ? ` Saltats: ${saltats}.` : ""}`))
        .catch((e) => notifica("No s'ha desat l'alumnat: " + e.message));
    };
    if (file.name.toLowerCase().endsWith(".csv")) Papa.parse(file, { header: true, skipEmptyLines: true, complete: (res) => fin(res.data) });
    else { const rd = new FileReader(); rd.onload = (ev) => { const wb = XLSX.read(ev.target.result, { type: "array" }); fin(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]])); }; rd.readAsArrayBuffer(file); }
  };
  return (
    <div className="editlist">
      <div className="rowhead">
        <div className="cat-t" style={{ border: 0, margin: 0 }}>Alumnat ({alumnes.length})</div>
        <div className="toolbar">
          <button className="btn ghost sm" onClick={() => fileRef.current && fileRef.current.click()}>Importa CSV/Excel</button>
          <button className="btn ghost sm" onClick={exportaCSV}>Exporta CSV</button>
          <button className="btn ghost sm" onClick={exportaXLSX}>Exporta Excel</button>
          <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" style={{ display: "none" }} onChange={(e) => { if (e.target.files[0]) importa(e.target.files[0]); e.target.value = ""; }} />
        </div>
      </div>
      <p className="nota">Només administració. El fitxer ha de tenir les columnes <b>nom</b>, <b>email</b> i <b>grup</b>. Importar afegeix qui falti i actualitza el nom i el grup de qui ja hi consta: no esborra ningú. El grup és el que decideix a quina tutoria s'avisa dels treballs personals, i la llista alimenta el camp «Alumne/a responsable» de les reserves.</p>
      <div className="mlist" style={{ maxHeight: "40vh", overflow: "auto" }}>
        {alumnes.length === 0 && <div className="buit" style={{ border: 0 }}>Cap alumne carregat. Importa un CSV o Excel.</div>}
        {alumnes.map((a, i) => (
          <div key={i} className="elrow">
            <span className="mnom" style={{ flex: 1 }}>{a.nom}<span className="mmeta"> · {a.email}{a.grup ? ` · ${a.grup}` : ""}</span></span>
          </div>
        ))}
      </div>
    </div>
  );
}

function EditEspais({ espais, setEspais, notifica }) {
  const [nou, setNou] = useState({ nom: "", equipament: "", foraHorari: false });
  const afegir = () => {
    const nom = nou.nom.trim(); if (!nom) return notifica("Cal un nom d'espai.");
    if (espais.some((e) => e.nom.toLowerCase() === nom.toLowerCase())) return notifica("Ja existeix aquest espai.");
    const nouEspai = { nom, equipament: nou.equipament.trim(), foraHorari: nou.foraHorari };
    setEspais([...espais, nouEspai]);
    setNou({ nom: "", equipament: "", foraHorari: false });
    notifica(nou.foraHorari ? "Espai afegit. Recorda definir-ne les franges de protocol i el responsable a Supabase." : "Espai afegit.");
    if (!DEMO) db.desaEspais([nouEspai]).catch((e) => { setEspais((es) => es.filter((x) => x.nom !== nom)); notifica("No s'ha afegit: " + e.message); });
  };
  // Tots els canvis es desen. El nom d'un espai existent no es pot canviar
  // des d'aquí: n'hi pengen l'horari, els protocols i les reserves.
  const upd = (nom, patch) => {
    const abans = espais;
    const nou = { ...espais.find((e) => e.nom === nom), ...patch };
    setEspais(espais.map((e) => (e.nom === nom ? nou : e)));
    if (!DEMO) db.desaEspais([nou]).catch((err) => { setEspais(abans); notifica("No s'ha desat: " + err.message); });
  };
  const [perEsborrar, setPerEsborrar] = useState(null);
  const treu = (nom) => {
    const abans = espais;
    setEspais(espais.filter((e) => e.nom !== nom)); setPerEsborrar(null); notifica("Espai eliminat.");
    if (!DEMO) db.esborraEspai(nom).catch((e) => { setEspais(abans); notifica("No s'ha esborrat: " + e.message); });
  };
  return (
    <div className="editlist">
      <div className="cat-t">Espais ({espais.length})</div>
      <p className="nota">Desmarca "Reservable" per treure un espai de la llista de reserva sense esborrar-lo (conserva el seu horari). Marca "Fora h." només per a les aules amb protocol de reserva d'alumnat. L'equipament es desa quan en surts.</p>
      <div className="addrow" style={{ marginBottom: 10 }}>
        <input aria-label="Nom de l'espai nou" placeholder="Nom de l'espai…" value={nou.nom} onChange={(e) => setNou({ ...nou, nom: e.target.value })} style={{ flex: 1, minWidth: 160 }} />
        <input aria-label="Equipament de l'espai nou" placeholder="Equipament…" value={nou.equipament} onChange={(e) => setNou({ ...nou, equipament: e.target.value })} style={{ flex: 1.4, minWidth: 180 }} />
        <label className="check" style={{ margin: 0 }}><input type="checkbox" checked={nou.foraHorari} onChange={(e) => setNou({ ...nou, foraHorari: e.target.checked })} /> Fora d'horari</label>
        <button className="btn prim sm" onClick={afegir}>Afegeix</button>
      </div>
      <div className="mlist">
        {espais.map((e) => (
          <div key={e.nom} className="erow">
            <span className="cell nomfix" title="El nom no es pot canviar: en depenen l'horari i les reserves">{e.nom}</span>
            <CellaEditable className="cell eq" valor={e.equipament} placeholder="Equipament…" onDesa={(v) => upd(e.nom, { equipament: v })} />
            <label className="check mini" title="Apareix a la llista de reserva d'espais"><input type="checkbox" checked={e.reservable !== false} onChange={(ev) => upd(e.nom, { reservable: ev.target.checked })} /> Reservable</label>
            <label className="check mini" title="Reservable fora d'horari"><input type="checkbox" checked={!!e.foraHorari} onChange={(ev) => upd(e.nom, { foraHorari: ev.target.checked })} /> Fora h.</label>
            <button className="x" aria-label={`Esborra ${e.nom}`} onClick={() => setPerEsborrar(e.nom)}>✕</button>
          </div>
        ))}
      </div>
      {perEsborrar && <Confirma titol="Esborrar espai" boto="Esborra l'espai"
        text={<>Segur que vols esborrar <b>{perEsborrar}</b>? També s'esborraran <b>el seu horari lectiu i les franges de protocol</b>, i no es pot desfer. Si només vols que no es pugui reservar, desmarca «Reservable».</>}
        onNo={() => setPerEsborrar(null)} onSi={() => treu(perEsborrar)} />}
    </div>
  );
}

// Abans, afegir, canviar o treure professorat i assignatures només canviava
// la pantalla: no es desava mai i en tornar a entrar tot tornava a ser com abans.
function EditProfes({ profes, setProfes, notifica, rol }) {
  const [nou, setNou] = useState("");
  const [correu, setCorreu] = useState("");
  const [perTreure, setPerTreure] = useState(null);
  const admin = rol === "Administrador";
  const previst = correu.trim() || correuDe(nou);
  const afegir = () => {
    const nom = nou.trim(); if (!nom) return;
    const email = previst.toLowerCase();
    if (!/^[^@\s]+@itaeb\.cat$/.test(email)) return notifica("El correu ha de ser del centre (@itaeb.cat).");
    if (profes.some((p) => p.email === email)) return notifica("Aquest correu ja és a la llista.");
    const p = { nom, email };
    setProfes([...profes, p].sort((a, b) => a.nom.localeCompare(b.nom, "ca"))); setNou(""); setCorreu("");
    if (DEMO) return notifica("Professor/a afegit.");
    db.afegeixProfessor(p).then(() => notifica(`${nom} afegit/da. Ja pot entrar amb ${email}.`))
      .catch((e) => { setProfes((ps) => ps.filter((x) => x.email !== email)); notifica("No s'ha afegit: " + e.message); });
  };
  const treu = (p) => {
    setPerTreure(null);
    setProfes(profes.filter((x) => x.email !== p.email));
    if (DEMO) return notifica("Professor/a tret de la llista.");
    db.treuProfessor(p.email).then(() => notifica(`${p.nom} ja no surt al professorat.`))
      .catch((e) => { setProfes((ps) => [...ps, p]); notifica("No s'ha pogut treure: " + e.message); });
  };
  return (
    <div className="editlist">
      <div className="cat-t">Professorat ({profes.length})</div>
      <p className="nota">El correu es proposa a partir del nom (inicial + primer cognom @itaeb.cat){admin ? "; si no és aquest, escriu-lo" : ""}. Per corregir un nom, treu-lo i torna'l a afegir.</p>
      <div className="addrow" style={{ marginBottom: 10 }}>
        <input aria-label="Nom i cognom del professor/a" placeholder="Nom i cognom…" value={nou} onChange={(e) => setNou(e.target.value)} onKeyDown={(e) => e.key === "Enter" && afegir()} style={{ flex: 1 }} />
        {admin && <input aria-label="Correu (opcional)" placeholder={correuDe(nou) || "correu@itaeb.cat"} value={correu} onChange={(e) => setCorreu(e.target.value)} style={{ flex: 1 }} />}
        <button className="btn prim sm" onClick={afegir}>Afegeix</button>
      </div>
      {nou.trim() && <p className="nota" style={{ marginTop: -4 }}>Correu: <b>{previst}</b></p>}
      <div className="mlist">
        {profes.map((p) => (
          <div key={p.email} className="prow">
            <span className="cell nomfix">{p.nom}</span>
            <span className="cell mail nomfix">{p.email}</span>
            <button className="x" aria-label={`Treu ${p.nom}`} onClick={() => setPerTreure(p)}>✕</button>
          </div>
        ))}
      </div>
      {perTreure && <Confirma titol="Treure professor/a" boto="Treu-lo/la"
        text={<><b>{perTreure.nom}</b> deixarà de sortir al professorat i ja no podrà validar reserves. Les seves reserves es conserven. Es pot tornar a afegir més endavant.</>}
        onNo={() => setPerTreure(null)} onSi={() => treu(perTreure)} />}
    </div>
  );
}

function EditAssignatures({ items, setItems, notifica }) {
  const [nou, setNou] = useState("");
  const [filtre, setFiltre] = useState("");
  const [perTreure, setPerTreure] = useState(null);
  const afegir = () => {
    const v = nou.trim(); if (!v) return;
    if (items.some((x) => x.toLowerCase() === v.toLowerCase())) return notifica("Ja existeix a la llista.");
    setItems([...items, v].sort((a, b) => a.localeCompare(b, "ca"))); setNou("");
    if (DEMO) return notifica("Assignatura afegida.");
    db.afegeixAssignatura(v).then(() => notifica("Assignatura afegida. El professorat que la fa s'assigna a Supabase (taula assignatures)."))
      .catch((e) => { setItems((xs) => xs.filter((x) => x !== v)); notifica("No s'ha afegit: " + e.message); });
  };
  const treu = (v) => {
    setPerTreure(null);
    setItems(items.filter((x) => x !== v));
    if (DEMO) return notifica("Assignatura treta.");
    db.esborraAssignatura(v).then(() => notifica("Assignatura treta."))
      .catch((e) => { setItems((xs) => [...xs, v].sort((a, b) => a.localeCompare(b, "ca"))); notifica("No s'ha pogut treure: " + e.message); });
  };
  const q = senseAccents(filtre.trim().toLowerCase());
  const visibles = q ? items.filter((x) => senseAccents(x.toLowerCase()).includes(q)) : items;
  return (
    <div className="editlist">
      <div className="cat-t">Assignatures ({items.length})</div>
      <div className="addrow" style={{ marginBottom: 10 }}>
        <input aria-label="Nom de l'assignatura nova" placeholder="Nom de l'assignatura · grup" value={nou} onChange={(e) => setNou(e.target.value)} onKeyDown={(e) => e.key === "Enter" && afegir()} style={{ flex: 1 }} />
        <button className="btn prim sm" onClick={afegir}>Afegeix</button>
      </div>
      <input className="cercabox" aria-label="Cerca assignatures" placeholder="Cerca…" value={filtre} onChange={(e) => setFiltre(e.target.value)} style={{ width: "100%", marginBottom: 8 }} />
      <div className="mlist" style={{ maxHeight: "50vh", overflow: "auto" }}>
        {visibles.map((it) => (
          <div key={it} className="elrow">
            <span className="cell nomfix" style={{ flex: 1 }}>{it}</span>
            <button className="x" aria-label={`Treu ${it}`} onClick={() => setPerTreure(it)}>✕</button>
          </div>
        ))}
      </div>
      {perTreure && <Confirma titol="Treure assignatura" boto="Treu-la"
        text={<>Segur que vols treure <b>{perTreure}</b>? També es perd quin professorat la fa, i les sol·licituds noves d'aquesta assignatura ja no avisaran ningú per correu. Les reserves fetes es conserven.</>}
        onNo={() => setPerTreure(null)} onSi={() => treu(perTreure)} />}
    </div>
  );
}

/* ---------- Peces ---------- */
const ESTAT_LBL = { confirmada: "Confirmada", pendent: "Pendent", prestec: "En préstec", retornada: "Retornada", trencat: "Trencat", perdut: "Desaparegut", "anul·lada": "Anul·lada", rebutjada: "Rebutjada" };
const estatVis = (e) => ESTAT_LBL[e] || "Rebutjada";
function FilaReserva({ r, inline }) {
  return (
    <div className={"fila" + (inline ? " inline" : "")}>
      <span className="fila-dot" style={{ background: r.tipus === "material" ? BRAND.blau : BRAND.groc }} />
      <div className="fila-main"><div className="fila-nom">{r.refNom}{r.quantitat ? ` ×${r.quantitat}` : ""}</div><div className="fila-meta">{r.sol} · {rangDates(r)}{r.assignatura ? ` · ${r.assignatura}` : ""}{r.motiu ? ` · ${r.motiu}` : ""}</div></div>
      {!inline && <Estat estat={estatVis(r.estat)} />}
    </div>
  );
}
function Estat({ estat, label }) {
  // [vora, text]: la vora fa servir el color de marca; el text, una versió
  // prou fosca per llegir-se bé sobre blanc
  const map = { Disponible: [BRAND.blau, TEXT.blau], Confirmada: [BRAND.blau, TEXT.blau], Retornada: ["#1f9d55", "#17783f"], "En préstec": [LILA, TEXT.lila], Prestat: [BRAND.vermell, "#b0000d"], Trencat: [BRAND.vermell, "#b0000d"], Desaparegut: [BRAND.vermell, "#b0000d"], "Reparació": [BRAND.negre, BRAND.negre], Perdut: ["#8a6d3b", "#6e5530"], Pendent: [BRAND.groc, TEXT.groc], Rebutjada: [BRAND.vermell, "#b0000d"], "Anul·lada": ["#9aa0a6", TEXT.gris] };
  const [vora, text] = map[estat] || [BRAND.negre, BRAND.negre];
  return <span className="estat" style={{ color: text, borderColor: vora }}>{label || estat}</span>;
}
function AssigSelect({ assignatures, value, onChange }) {
  // Cercador amb suggeriments: escrius i va filtrant entre les 135 assignatures
  const [q, setQ] = useState("");
  const [obert, setObert] = useState(false);
  const [marcat, setMarcat] = useState(0);
  const parts = (a) => { const i = a.lastIndexOf(" · "); return i > 0 ? [a.slice(0, i), a.slice(i + 3)] : [a, ""]; };
  const sug = useMemo(() => {
    const t = senseAccents(q.trim().toLowerCase());
    const base = t ? assignatures.filter((a) => senseAccents(a.toLowerCase()).includes(t)) : assignatures;
    // primer les que comencen pel que s'escriu
    const llista = base.slice().sort((a, b) => {
      const A = senseAccents(parts(a)[0].toLowerCase()).startsWith(t) ? 0 : 1;
      const B = senseAccents(parts(b)[0].toLowerCase()).startsWith(t) ? 0 : 1;
      return A - B;
    }).slice(0, 12);
    // "Treball personal" sempre a dalt: és l'opció per als projectes que no són de cap assignatura
    const encaixa = !t || senseAccents(TREBALL_PERSONAL.toLowerCase()).includes(t) || "projecte personal".includes(t);
    return encaixa ? [TREBALL_PERSONAL, ...llista.filter((a) => a !== TREBALL_PERSONAL)] : llista;
  }, [assignatures, q]);
  useEffect(() => { setMarcat(0); }, [q]);

  if (value) {
    const [nom, gr] = parts(value);
    return (
      <div className="chips" style={{ marginBottom: 0 }}>
        <span className={"pchip " + (value === TREBALL_PERSONAL ? "personal" : "alum")}>{nom}{gr ? <em>{gr}</em> : null}<button onClick={() => { onChange(""); setQ(""); }} aria-label="Canvia d'assignatura">✕</button></span>
      </div>
    );
  }
  const tria = (a) => { onChange(a); setQ(""); setObert(false); };
  return (
    <div className="pwrap">
      <input value={q} placeholder="Escriu l'assignatura o el grup…"
        onChange={(e) => { setQ(e.target.value); setObert(true); }}
        onFocus={() => setObert(true)} onBlur={() => setTimeout(() => setObert(false), 350)}
        onKeyDown={(e) => {
          if (e.key === "ArrowDown") { e.preventDefault(); setMarcat((m) => Math.min(m + 1, sug.length - 1)); }
          else if (e.key === "ArrowUp") { e.preventDefault(); setMarcat((m) => Math.max(m - 1, 0)); }
          else if (e.key === "Enter" && sug[marcat]) { e.preventDefault(); tria(sug[marcat]); }
        }} />
      {obert && sug.length > 0 && (
        <div className="psugg">
          {sug.map((a, k) => { const [nom, gr] = parts(a); return (
            <button key={a} className={(k === marcat ? "on" : "") + (a === TREBALL_PERSONAL ? " opcio-personal" : "")} onMouseEnter={() => setMarcat(k)}
              onPointerDown={(e) => e.preventDefault()} onClick={() => tria(a)}>
              {nom} <em className="sugmail">{a === TREBALL_PERSONAL ? "projecte fora d'assignatura" : gr}</em>
            </button>
          ); })}
        </div>
      )}
      {obert && q.trim() && sug.length === 0 && <div className="psugg"><button disabled>Cap assignatura coincideix. Esborra el text per triar «{TREBALL_PERSONAL}».</button></div>}
    </div>
  );
}

function AlumnePicker({ alumnes, sel, setSel, label }) {
  const [q, setQ] = useState("");
  const [obert, setObert] = useState(false);
  const cerca = q.trim().toLowerCase();
  const sugg = alumnes.filter((a) => !cerca || a.nom.toLowerCase().includes(cerca) || a.email.toLowerCase().includes(cerca)).slice(0, 8);
  if (sel) {
    return (
      <div className="camp profpick">
        <span>{label}</span>
        <div className="chips"><span className="pchip alum">{sel.nom} <em>{sel.email}</em><button onClick={() => setSel(null)} aria-label="Treu">✕</button></span></div>
      </div>
    );
  }
  return (
    <div className="camp profpick">
      <span>{label}</span>
      <div className="pwrap">
        <input value={q} placeholder="Cerca per nom o correu…" onChange={(e) => { setQ(e.target.value); setObert(true); }}
          onFocus={() => setObert(true)} onBlur={() => setTimeout(() => setObert(false), 350)}
          onKeyDown={(e) => { if (e.key === "Enter" && sugg.length) { e.preventDefault(); setSel(sugg[0]); setQ(""); setObert(false); } }} />
        {obert && sugg.length > 0 && (
          <div className="psugg">
            {sugg.map((a) => <button key={a.email} onPointerDown={(e) => e.preventDefault()} onClick={() => { setSel(a); setQ(""); setObert(false); }}>{a.nom} <em className="sugmail">{a.email}{a.grup ? ` · ${a.grup}` : ""}</em></button>)}
          </div>
        )}
      </div>
    </div>
  );
}

function ProfPicker({ profes, sel, setSel, max = 3, label }) {
  const [q, setQ] = useState("");
  const [obert, setObert] = useState(false);
  const noms = nomsDe(profes);
  const cerca = q.trim().toLowerCase();
  const sugg = noms.filter((n) => !sel.includes(n) && (!cerca || n.toLowerCase().includes(cerca))).slice(0, 8);
  const ple = sel.length >= max;
  const afegeix = (n) => { if (!ple && !sel.includes(n)) setSel([...sel, n]); setQ(""); setObert(false); };
  return (
    <div className="camp profpick">
      <span>{label} <span className="pmax">{sel.length}/{max}</span></span>
      {sel.length > 0 && (
        <div className="chips">
          {sel.map((n) => (
            <span key={n} className="pchip">{n}<button onClick={() => setSel(sel.filter((x) => x !== n))} aria-label="Treu">✕</button></span>
          ))}
        </div>
      )}
      {!ple && (
        <div className="pwrap">
          <input value={q} placeholder="Escriu per cercar professorat…" onChange={(e) => { setQ(e.target.value); setObert(true); }}
            onFocus={() => setObert(true)} onBlur={() => setTimeout(() => setObert(false), 350)}
            onKeyDown={(e) => { if (e.key === "Enter" && sugg.length) { e.preventDefault(); afegeix(sugg[0]); } }} />
          {obert && sugg.length > 0 && (
            <div className="psugg">
              {sugg.map((n) => <button key={n} onPointerDown={(e) => e.preventDefault()} onClick={() => afegeix(n)}>{n}</button>)}
            </div>
          )}
        </div>
      )}
      {ple && <p className="nota" style={{ margin: "4px 0 0" }}>Màxim {max} professors.</p>}
    </div>
  );
}

function Camp({ l, children }) { return <label className="camp"><span>{l}</span>{children}</label>; }
function Buit({ children }) { return <div className="buit">{children}</div>; }
let _modalId = 0;
function Modal({ titol, children, onClose }) {
  // Esc tanca la finestra, i els lectors de pantalla la reconeixen com a diàleg
  const id = useMemo(() => "modal-t-" + ++_modalId, []);
  const ref = useRef(null);
  // onClose canvia a cada render; amb la referència, el teclat s'enganxa una
  // sola vegada i no es roba el focus del camp on s'està escrivint
  const tancaRef = useRef(onClose); tancaRef.current = onClose;
  useEffect(() => {
    const tecla = (e) => { if (e.key === "Escape" && tancaRef.current) tancaRef.current(); };
    document.addEventListener("keydown", tecla);
    const abans = document.activeElement;
    if (ref.current && !ref.current.contains(document.activeElement)) ref.current.focus();
    return () => { document.removeEventListener("keydown", tecla); if (abans && abans.focus && document.contains(abans)) abans.focus(); };
  }, []);
  return (
    <div className="overlay" onClick={onClose}>
      <div className="modal" role="dialog" aria-modal="true" aria-labelledby={id} tabIndex={-1} ref={ref} onClick={(e) => e.stopPropagation()}>
        <div className="modal-h"><h3 id={id}>{titol}</h3><button className="x" onClick={onClose} aria-label="Tanca">✕</button></div>
        {children}
      </div>
    </div>
  );
}
// Finestra de confirmació per a les accions que no es poden desfer
function Confirma({ titol, text, boto = "Esborra", onSi, onNo }) {
  return (
    <Modal titol={titol} onClose={onNo}>
      <p className="modal-note" style={{ background: "#fdecec", marginTop: 4 }}>{text}</p>
      <div className="modal-act"><button className="btn ghost" onClick={onNo}>Cancel·la</button><button className="btn danger" onClick={onSi}>{boto}</button></div>
    </Modal>
  );
}
// Cel·la editable que desa quan se'n surt (o amb Retorn), no a cada tecla:
// abans cada lletra era una escriptura a la base de dades, i podien arribar
// desordenades i deixar el nom a mitges.
function CellaEditable({ valor, onDesa, tipus = "text", className = "cell", placeholder, style, valida }) {
  const [v, setV] = useState(valor ?? "");
  useEffect(() => { setV(valor ?? ""); }, [valor]);
  const desa = () => {
    const nou = tipus === "number" ? (v === "" ? NaN : Number(v)) : String(v).trim();
    const err = valida ? valida(nou) : null;
    if (err) { setV(valor ?? ""); onDesa(null, err); return; }
    if (nou !== valor && !(tipus === "text" && nou === String(valor ?? "").trim())) onDesa(nou);
  };
  return <input className={className} type={tipus} value={v} placeholder={placeholder} style={style}
    onChange={(e) => setV(e.target.value)} onBlur={desa}
    onKeyDown={(e) => { if (e.key === "Enter") e.currentTarget.blur(); if (e.key === "Escape") { setV(valor ?? ""); } }} />;
}
function baixa(nom, blob) { const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = nom; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 1500); }
function LogoITAEB({ size = 120, ambText = true }) {
  // Reconstrucció vectorial fidel del logo del centre.
  const vb = ambText ? "30 60 640 710" : "138 68 420 420";
  return (
    <svg width={size} height={size * (ambText ? 710 / 640 : 1)} viewBox={vb} xmlns="http://www.w3.org/2000/svg"
      role="img" aria-label="Institut de Tècniques Audiovisuals i de l'Espectacle de Barcelona">
      <g fill="none" strokeWidth="14" strokeLinecap="square">
        <path d="M149 162 L266 205 L267 474 L148 361 Z" stroke={BRAND.blau} />
        <path d="M153 161 L376 78 L377 362 L157 360" stroke={BRAND.vermell} />
        <path d="M267 205 L545 250 L546 418 L268 475" stroke={BRAND.groc} />
        <path d="M378 358 L538 414" stroke={BRAND.negre} />
      </g>
      {ambText && (
        <g fill={BRAND.negre} textAnchor="middle" fontFamily="'Segoe UI', system-ui, sans-serif">
          <text x="347" y="560" fontSize="52">Institut de Tècniques</text>
          <text x="347" y="618" fontSize="52">Audiovisuals</text>
          <text x="347" y="676" fontSize="52">i de l'Espectacle</text>
          <text x="347" y="730" fontSize="44" fill="#555">de Barcelona</text>
        </g>
      )}
    </svg>
  );
}

function Cub() {
  return <svg width="34" height="34" viewBox="0 0 100 100" aria-hidden>
    <path d="M20 78 L20 32 L50 20 L50 66 Z" fill="none" stroke={BRAND.blau} strokeWidth="4" />
    <path d="M50 20 L80 32 L80 78 L50 66" fill="none" stroke={BRAND.groc} strokeWidth="4" />
    <path d="M20 32 L44 26 L74 38" fill="none" stroke={BRAND.vermell} strokeWidth="4" />
    <path d="M50 66 L80 78" fill="none" stroke={BRAND.negre} strokeWidth="4" />
  </svg>;
}

const css = `
* { box-sizing: border-box; }
.app { font-family:'Segoe UI', system-ui, -apple-system, sans-serif; color:${BRAND.negre}; background:#fff; min-height:100vh; }
.top { display:flex; justify-content:space-between; align-items:center; padding:14px 22px; border-bottom:1px solid #ececec; position:sticky; top:0; background:#fff; z-index:6; }
.brand { display:flex; align-items:center; gap:12px; }
.brand-t { font-weight:800; font-size:18px; letter-spacing:-.3px; }
.brand-s { font-size:12px; color:#6b6b6b; }
.whoami { display:flex; align-items:center; gap:10px; }
.who-name { font-size:13px; color:#555; }
.whoami select, .addrow select { padding:7px 10px; border:1px solid #ddd; border-radius:8px; font-size:13px; background:#fff; }
.tabs { display:flex; gap:4px; padding:0 16px; border-bottom:1px solid #ececec; overflow-x:auto; position:sticky; top:59px; background:#fff; z-index:5; }
.tab { border:0; background:none; padding:13px 14px; font-size:13.5px; color:#666; cursor:pointer; border-bottom:3px solid transparent; white-space:nowrap; }
.tab.on { color:${BRAND.negre}; font-weight:700; border-bottom-color:${BRAND.vermell}; }
.main { max-width:1060px; margin:0 auto; padding:22px; }
.hero { padding:20px 24px; border-left:5px solid ${BRAND.blau}; background:#fafafa; border-radius:0 12px 12px 0; margin-bottom:16px; }
.hero.small { padding:16px 20px; }
.hero h1 { margin:0 0 4px; font-size:22px; letter-spacing:-.5px; }
.hero p { margin:0; color:#666; font-size:14px; }
.h2 { font-size:15px; margin:6px 0 12px; font-weight:700; }
.nota { font-size:12.5px; color:#6b6b6b; margin:0 0 12px; }
.nota.err { color:${BRAND.vermell}; }
.legend { display:flex; gap:16px; margin:0 0 10px; font-size:12px; color:#666; flex-wrap:wrap; }
.legend span { display:flex; align-items:center; gap:6px; }
.legend i { width:11px; height:11px; border-radius:3px; display:inline-block; }
.rowhead { display:flex; justify-content:space-between; align-items:center; gap:16px; flex-wrap:wrap; }
.toolbar { display:flex; gap:8px; flex-wrap:wrap; }
.gridwrap { overflow-x:auto; border:1px solid #eee; border-radius:10px; }
.dualcal { display:grid; grid-template-columns:1fr 1fr; gap:16px; align-items:start; }
.calcol { min-width:0; }
.gridwrap.compact .week { min-width:0; width:100%; font-size:10.5px; }
.gridwrap.compact .week th:not(.hcol) { width:auto; padding:5px 3px; }
.gridwrap.compact .week th.hcol, .gridwrap.compact .week td.hcol { width:52px; font-size:9.5px; }
.gridwrap.compact .week td.hcol .fdash { display:none; }
.gridwrap.compact .week td { height:26px; padding:2px; }
.gridwrap.compact .chip { font-size:9px; padding:1px 3px; margin-bottom:2px; border-left-width:2px; }
.gridwrap.compact .week th .thd { font-size:9px; }
.gridwrap.compact .week th .thf { font-size:8.5px; }
.gridwrap.compact .lliure { display:none; }
.week { border-collapse:collapse; table-layout:fixed; font-size:12px; }
.week th { background:#fafafa; padding:8px 6px; border-bottom:2px solid #eee; font-size:11px; color:#6b6b6b; text-align:center; }
.week th:not(.hcol) { width:150px; }
.week th.hcol, .week td.hcol { width:78px; text-align:left; white-space:nowrap; color:#6b6b6b; font-variant-numeric:tabular-nums; }
.week td { border-bottom:1px solid #f2f2f2; border-left:1px solid #f4f4f4; padding:4px; vertical-align:top; height:34px; }
.week td.hcol .fdash { color:#6b6b6b; }
.week tr.pati td, .week tr.migdia td { background:#fbfbfb; }
.week td.brk { color:#6b6b6b; text-align:center; font-size:10.5px; }
.week td.reservable { background:#fffdf3; }
.week td.clik { cursor:pointer; }
.week td.clik:hover { box-shadow:inset 0 0 0 2px ${BRAND.blau}55; background:#eef7fd; }
.chip.clicable { cursor:pointer; text-align:left; width:100%; font-family:inherit; }
.chip.clicable:hover { filter:brightness(.92); box-shadow:0 0 0 2px currentColor inset; }
.chip { display:block; border:1px solid; border-left-width:3px; border-radius:5px; padding:2px 5px; margin-bottom:3px; font-size:10.5px; line-height:1.25; background:#fff; }
.lliure { font-size:10px; color:#cfcfcf; }
.week td.reservable .lliure { color:#c9a63a; }
.catblock { margin-top:18px; }
.cat-t { font-size:12px; font-weight:700; color:#6b6b6b; margin-bottom:8px; padding-bottom:4px; border-bottom:1px solid #f0f0f0; }
.grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(215px,1fr)); gap:12px; }
.card { text-align:left; border:1px solid #e8e8e8; border-radius:11px; padding:13px; background:#fff; cursor:pointer; transition:border-color .12s, box-shadow .12s; }
.card:hover { border-color:${BRAND.blau}; box-shadow:0 2px 10px rgba(0,0,0,.05); }
.avis-pendents { display:flex; align-items:center; gap:13px; width:100%; text-align:left; margin:0 0 16px; padding:13px 16px; border:1px solid ${BRAND.groc}; border-left:4px solid ${BRAND.groc}; border-radius:10px; background:#fffaec; cursor:pointer; font:inherit; font-size:13.5px; color:#101012; }
.avis-pendents:hover { background:#fff5db; }
.avis-num { flex:none; width:30px; height:30px; border-radius:50%; background:${BRAND.groc}; color:#fff; font-weight:800; display:flex; align-items:center; justify-content:center; }
.avis-pendents > span:nth-child(2) { flex:1; display:flex; flex-direction:column; gap:2px; }
.avis-det { font-size:12px; color:#6b6b6b; }
.avis-anar { flex:none; font-size:12.5px; font-weight:700; color:${TEXT.blau}; }
.pchip.personal { background:#eef6ff; border-color:${BRAND.blau}; color:#0b4f7a; }
.psugg button.opcio-personal { background:#f4faff; font-weight:600; }
.enllac { border:none; background:none; padding:0; font:inherit; color:${BRAND.blau}; font-weight:700; text-decoration:underline; cursor:pointer; }
.card-off { cursor:default; background:#fbfbfb; border-style:dashed; opacity:.7; }
.card-off:hover { border-color:#e8e8e8; box-shadow:none; }
.card-top { display:flex; justify-content:space-between; align-items:center; margin-bottom:7px; }
.codi { font-family:ui-monospace, monospace; font-size:11px; color:#6b6b6b; letter-spacing:.5px; }
.card-nom { font-weight:700; font-size:14px; line-height:1.25; }
.card-meta { font-size:11.5px; color:#6b6b6b; margin-top:4px; }
.stock { font-size:12px; color:#555; margin-top:8px; }
.badge { color:${BRAND.negre}; font-size:10px; font-weight:700; padding:2px 7px; border-radius:20px; }
.estat { font-size:10.5px; font-weight:700; padding:2px 8px; border:1px solid; border-radius:20px; text-transform:capitalize; white-space:nowrap; }
.mlist { border:1px solid #eee; border-radius:11px; overflow:hidden; }
.catbar { display:flex; justify-content:space-between; align-items:center; gap:12px; margin:10px 0; flex-wrap:wrap; }
.accord { display:flex; flex-direction:column; gap:8px; }
.accitem { border:1px solid #e9e9e9; border-radius:11px; overflow:hidden; background:#fff; }
.accitem.on { border-color:${BRAND.blau}55; box-shadow:0 1px 8px rgba(0,0,0,.04); }
.acchead { width:100%; display:flex; align-items:center; gap:12px; padding:13px 15px; border:0; background:#fff; cursor:pointer; text-align:left; }
.acchead:hover { background:#f6fbfe; }
.accitem.on .acchead { background:${BRAND.blau}0d; border-bottom:1px solid #f0f0f0; }
.accfletxa { color:#6b6b6b; font-size:19px; line-height:1; transition:transform .15s; flex:none; }
.accfletxa.on { transform:rotate(90deg); color:${BRAND.blau}; }
.accnom { flex:1; font-weight:700; font-size:14px; }
.acccount { font-size:11.5px; color:#6b6b6b; white-space:nowrap; }
.acclliures { font-size:12px; color:#6b6b6b; white-space:nowrap; min-width:74px; text-align:right; }
.accbody { border:0; border-radius:0; }
.mrow { width:100%; display:flex; align-items:center; gap:12px; padding:10px 14px; border:0; border-bottom:1px solid #f4f4f4; background:#fff; cursor:pointer; text-align:left; }
.mrow:last-child { border-bottom:0; }
.mrow:hover { background:#f6fbfe; }
.mrow.rep { opacity:.5; cursor:not-allowed; }
.mcodi { font-family:ui-monospace,monospace; font-size:11px; color:#6b6b6b; width:118px; flex:none; }
.mnom { flex:1; font-weight:600; font-size:13.5px; min-width:0; }
.mmeta { font-weight:400; color:#6b6b6b; font-size:12px; }
.mstock { font-size:12px; color:#6b6b6b; width:52px; text-align:right; flex:none; }
.espais-layout { display:flex; gap:18px; align-items:flex-start; }
.espais-side { width:224px; flex:none; border:1px solid #eee; border-radius:11px; overflow:auto; position:sticky; top:112px; max-height:calc(100vh - 130px); }
.espai-row { width:100%; display:flex; justify-content:space-between; align-items:center; gap:8px; padding:11px 13px; border:0; border-bottom:1px solid #f4f4f4; background:#fff; cursor:pointer; text-align:left; }
.espai-row:last-child { border-bottom:0; }
.espai-row:hover { background:#fafafa; }
.espai-row.on { background:${BRAND.blau}12; box-shadow:inset 3px 0 0 ${BRAND.blau}; }
.espai-nom { font-weight:600; font-size:13px; }
.espais-detail { flex:1; min-width:0; }
.list { display:flex; flex-direction:column; gap:8px; }
.fila { display:flex; align-items:center; gap:12px; border:1px solid #eee; border-radius:10px; padding:11px 14px; }
.fila.inline { border:0; padding:0; }
.fila-dot { width:9px; height:9px; border-radius:50%; flex:none; }
.fila-main { flex:1; }
.fila-nom { font-weight:600; font-size:14px; }
.fila-meta { font-size:12px; color:#6b6b6b; margin-top:2px; }
.sol { display:flex; align-items:center; gap:16px; border:1px solid #eee; border-left:4px solid ${BRAND.groc}; border-radius:10px; padding:12px 14px; }
.sol-info { flex:1; } .sol-sub { font-size:12px; color:#6b6b6b; margin-top:5px; } .sol-act { display:flex; gap:8px; }
.lot { border:1px solid #eee; border-left:4px solid ${BRAND.groc}; border-radius:10px; overflow:hidden; }
.lot.prestec { border-left-color:#7a5cc4; }
.btn.ok { background:#17783f; color:#fff; }
.profpick .pmax { color:#6b6b6b; font-weight:400; }
.chips { display:flex; flex-wrap:wrap; gap:6px; margin-bottom:6px; }
.pchip { display:inline-flex; align-items:center; gap:6px; background:${BRAND.blau}14; color:${BRAND.negre}; border:1px solid ${BRAND.blau}55; border-radius:20px; padding:3px 8px; font-size:12px; }
.pchip button { border:0; background:none; color:#6b6b6b; cursor:pointer; font-size:11px; padding:0; }
.pwrap { position:relative; }
.psugg { position:absolute; z-index:30; left:0; right:0; top:100%; margin-top:4px; background:#fff; border:1px solid #e2e2e2; border-radius:9px; box-shadow:0 8px 24px rgba(0,0,0,.12); max-height:190px; overflow:auto; }
.psugg button { display:block; width:100%; text-align:left; border:0; background:none; padding:8px 11px; font-size:13px; cursor:pointer; }
.psugg button:hover, .psugg button.on { background:#f4faff; }
.psugg button:disabled { color:#6b6b6b; cursor:default; background:none; }
.sugmail { color:#6b6b6b; font-style:normal; font-size:11.5px; }
.pchip.alum em { font-style:normal; color:#6b6b6b; font-size:11px; margin-left:2px; }
.rep-row { display:flex; align-items:center; gap:16px; border:1px solid #eee; border-left:4px solid ${BRAND.negre}; border-radius:10px; padding:12px 14px; flex-wrap:wrap; }
.rep-row.perdut { border-left-color:#8a6d3b; }
.rep-main { flex:1; min-width:220px; }
.rep-t { font-weight:600; font-size:13.5px; }
.rep-sub { display:flex; align-items:center; gap:8px; margin:6px 0 8px; font-size:12px; }
.repnota { width:100%; padding:6px 8px; border:1px solid #e6e6e6; border-radius:6px; font-size:12.5px; }
.retmotiu { border:1px solid ${BRAND.vermell}44; background:#fdf6f6; border-radius:10px; padding:10px 12px; min-width:280px; flex:1; }
.retmotiu-t { font-size:12px; font-weight:700; color:${BRAND.vermell}; margin-bottom:6px; }
.retmotiu textarea { width:100%; padding:8px 9px; border:1px solid #e2d2d2; border-radius:7px; font-size:12.5px; font-family:inherit; resize:vertical; }
.retmotiu-a { display:flex; justify-content:flex-end; gap:8px; margin-top:8px; }
.btn.danger.sm:disabled { background:#e6c9c9; cursor:not-allowed; }
.lot-h { display:flex; justify-content:space-between; align-items:center; gap:12px; padding:11px 14px; background:#fbfbfb; border-bottom:1px solid #f0f0f0; flex-wrap:wrap; }
.lot-t { font-size:13px; font-weight:600; }
.lot-n { color:#6b6b6b; font-weight:400; font-size:12px; margin-left:8px; }
.lot-item { display:flex; align-items:center; gap:10px; padding:9px 14px; border-bottom:1px solid #f5f5f5; }
.lot-item:last-child { border-bottom:0; }
.lot-dot { width:8px; height:8px; border-radius:50%; flex:none; }
.lot-nom { flex:1; font-size:13px; font-weight:600; }
.buit { padding:22px; text-align:center; color:#6b6b6b; border:1px dashed #ddd; border-radius:10px; font-size:13px; }
.tblwrap { overflow-x:auto; }
.tbl { width:100%; border-collapse:collapse; font-size:13px; }
.tbl th { text-align:left; padding:9px 10px; border-bottom:2px solid #eee; color:#6b6b6b; font-size:11px; font-weight:700; white-space:nowrap; }
.tbl td { padding:6px 8px; border-bottom:1px solid #f2f2f2; }
.tbl select.cell, .tbl input.cell { padding:5px 7px; border:1px solid #e3e3e3; border-radius:6px; font-size:12.5px; width:100%; min-width:80px; }
.trclic { cursor:pointer; } .trclic:hover { background:#f6fbfe; }
.mono { font-family:ui-monospace, monospace; font-size:12px; }
.qrcell { white-space:nowrap; color:#666; font-size:11px; }
.qrcell .qbtn { margin-left:6px; }
.addrow { display:flex; gap:8px; flex-wrap:wrap; margin-bottom:16px; align-items:center; }
.addrow input { padding:8px 10px; border:1px solid #ddd; border-radius:8px; font-size:13px; }
.x { border:0; background:none; color:#c00; cursor:pointer; font-size:14px; }
.two-col { display:grid; grid-template-columns:1fr 1fr; gap:22px; }
.editlist .mlist { max-height:60vh; overflow:auto; }
.elrow { display:flex; align-items:center; gap:8px; padding:6px 10px; border-bottom:1px solid #f4f4f4; }
.elrow:last-child { border-bottom:0; }
.elrow .cell { flex:1; padding:6px 8px; border:1px solid #e6e6e6; border-radius:6px; font-size:13px; }
.prow { display:flex; align-items:center; gap:6px; padding:6px 10px; border-bottom:1px solid #f4f4f4; }
.prow:last-child { border-bottom:0; }
.prow .cell { flex:1; padding:6px 8px; border:1px solid #e6e6e6; border-radius:6px; font-size:12.5px; min-width:0; }
.prow .cell.mail { flex:1.2; font-family:ui-monospace,monospace; font-size:11.5px; color:#555; }
.prow .cell:disabled { background:#f7f7f7; color:#6b6b6b; }
.erow { display:flex; align-items:center; gap:8px; padding:6px 10px; border-bottom:1px solid #f4f4f4; }
.erow:last-child { border-bottom:0; }
.erow .cell { flex:1; padding:6px 8px; border:1px solid #e6e6e6; border-radius:6px; font-size:12.5px; min-width:0; }
.erow .cell.eq { flex:1.6; color:#666; }
.check.mini { font-size:11.5px; color:#6b6b6b; gap:5px; white-space:nowrap; margin:0; }
.cartcols { display:grid; grid-template-columns:1fr 330px; gap:22px; align-items:start; }
.cart { border:1px solid #eee; border-radius:12px; padding:14px; position:sticky; top:112px; max-height:calc(100vh - 130px); overflow-y:auto; overscroll-behavior:contain; }
.cart::-webkit-scrollbar { width:8px; }
.cart::-webkit-scrollbar-thumb { background:#dcdcdc; border-radius:8px; }
.cart-h { position:sticky; top:0; background:#fff; padding-bottom:8px; z-index:2; }
.cart-h { font-weight:800; font-size:14px; margin-bottom:10px; }
.periode { border:1px solid ${BRAND.blau}44; background:${BRAND.blau}0a; border-radius:11px; padding:11px 14px; margin:12px 0 4px; }
.per-t { font-size:12.5px; font-weight:700; margin-bottom:8px; }
.per-t span { font-weight:400; color:#6b6b6b; }
.per-camps { display:flex; gap:14px; align-items:center; flex-wrap:wrap; font-size:13px; color:#555; }
.per-camps label { display:flex; align-items:center; gap:6px; }
.per-camps input { padding:7px 9px; border:1px solid #ddd; border-radius:8px; font-size:13px; background:#fff; }
.per-dies { background:${BRAND.blau}; color:#fff; font-size:11px; font-weight:700; padding:3px 9px; border-radius:20px; }
.filtres { display:flex; gap:8px; margin:10px 0 4px; flex-wrap:wrap; }
.cercabox { flex:1; min-width:180px; padding:9px 11px; border:1px solid #ddd; border-radius:9px; font-size:13px; }
.filtres select { padding:9px 10px; border:1px solid #ddd; border-radius:9px; font-size:13px; background:#fff; }
.cart .mlist { max-height:none; }
.scanwrap { max-width:560px; }
.scancols { display:grid; grid-template-columns:1fr 1fr; gap:22px; align-items:start; }
.scancols > div:last-child { position:sticky; top:112px; max-height:calc(100vh - 130px); overflow-y:auto; overscroll-behavior:contain; }
.lqty { display:flex; align-items:center; gap:7px; font-size:13px; }
.qbtn { width:24px; height:24px; border:1px solid #ddd; background:#fff; border-radius:6px; cursor:pointer; font-size:14px; line-height:1; }
.finalize { border:1px solid #eee; border-radius:12px; padding:14px 16px; margin-top:14px; }
.scanvideo { position:relative; width:100%; aspect-ratio:4/3; background:#0d0d0f; border-radius:14px; overflow:hidden; display:flex; align-items:center; justify-content:center; }
.scanvideo video { width:100%; height:100%; object-fit:cover; }
.scanph { font-size:44px; opacity:.5; }
.scanframe { position:absolute; inset:22% 18%; border:3px solid ${BRAND.blau}; border-radius:12px; box-shadow:0 0 0 4000px rgba(0,0,0,.15); }
.scan { display:flex; align-items:center; border:1px solid #ddd; border-radius:9px; overflow:hidden; }
.scan-ic { padding:0 8px 0 12px; color:${BRAND.blau}; font-size:16px; }
.scan input { border:0; padding:9px 8px; font-size:13px; width:250px; outline:none; flex:1; }
.scan button { border:0; background:${BRAND.negre}; color:#fff; padding:0 16px; cursor:pointer; font-size:13px; align-self:stretch; }
.overlay { position:fixed; inset:0; background:rgba(0,0,0,.45); display:flex; align-items:center; justify-content:center; z-index:20; padding:16px; }
.modal { background:#fff; border-radius:14px; padding:20px 22px; width:440px; max-width:100%; max-height:90vh; overflow:auto; }
.modal-h { display:flex; justify-content:space-between; align-items:center; margin-bottom:6px; }
.modal-h h3 { margin:0; font-size:17px; }
.modal-sub { font-size:12px; color:#6b6b6b; margin:0 0 14px; }
.modal-note { font-size:12.5px; color:#666; background:#faf8f2; border-radius:8px; padding:9px 11px; margin:10px 0 0; }
.modal-act { display:flex; justify-content:flex-end; gap:10px; margin-top:16px; }
.camp { display:block; margin-bottom:11px; }
.camp2 { display:grid; grid-template-columns:1fr 1fr; gap:10px; }
.camp > span { display:block; font-size:12px; color:#6b6b6b; margin-bottom:4px; font-weight:600; }
.camp input, .camp select, .camp textarea { width:100%; padding:9px 10px; border:1px solid #ddd; border-radius:8px; font-size:13px; font-family:inherit; }
.camp input:disabled, .camp textarea:disabled { background:#f6f6f6; color:#6b6b6b; }
.check { display:flex; align-items:center; gap:8px; font-size:13px; color:#555; margin:4px 0 11px; }
.btn { border:0; border-radius:9px; padding:10px 16px; font-size:13.5px; font-weight:600; cursor:pointer; }
.btn.sm { padding:7px 12px; font-size:12.5px; }
.btn.prim { background:${BRAND.vermell}; color:#fff; } .btn.prim:disabled { background:#ddd; cursor:not-allowed; }
.btn.ghost { background:#f2f2f2; color:#444; }
.btn.danger { background:${BRAND.vermell}; color:#fff; }
.btn.danger-ghost { background:#fff; color:${BRAND.vermell}; border:1px solid ${BRAND.vermell}; }
.login { display:grid; grid-template-columns:minmax(300px,42%) 1fr; min-height:100vh; }
.login-brand { background:#fafafa; border-right:1px solid #eee; padding:42px 40px; display:flex; flex-direction:column; justify-content:center; gap:26px; position:relative; }
.login-brand:before { content:""; position:absolute; left:0; top:0; bottom:0; width:6px; background:linear-gradient(180deg, ${BRAND.vermell} 0%, ${BRAND.groc} 50%, ${BRAND.blau} 100%); }
.login-claim h2 { margin:0 0 6px; font-size:20px; letter-spacing:-.4px; }
.login-claim p { margin:0; color:#6b6b6b; font-size:14px; line-height:1.5; }
.login-peu { font-size:12px; color:#6b6b6b; }
.login-form { display:flex; flex-direction:column; align-items:center; justify-content:center; padding:40px 24px; gap:24px; }
.login-box { width:100%; max-width:390px; }
.login-box h1 { margin:0 0 8px; font-size:26px; letter-spacing:-.6px; }
.login-sub { margin:0 0 26px; color:#6b6b6b; font-size:13.5px; line-height:1.55; }
.btn-google { width:100%; display:flex; align-items:center; justify-content:center; gap:11px; padding:13px 16px; border:1px solid #dcdcdc; background:#fff; border-radius:11px; font-size:14.5px; font-weight:600; cursor:pointer; transition:box-shadow .15s, border-color .15s; }
.btn-google:hover:not(:disabled) { border-color:#bdbdbd; box-shadow:0 2px 10px rgba(0,0,0,.07); }
.btn-google:disabled { opacity:.6; cursor:progress; }
.login-dom { margin-top:12px; font-size:12px; color:#6b6b6b; text-align:center; line-height:1.5; }
.login-sep { display:flex; align-items:center; gap:12px; margin:24px 0 18px; color:#6b6b6b; font-size:12px; }
.login-sep:before, .login-sep:after { content:""; flex:1; height:1px; background:#ececec; }
.login-link { width:100%; border:0; background:none; color:${BRAND.blau}; font-size:13.5px; font-weight:600; cursor:pointer; padding:6px; }
.login-link:hover { text-decoration:underline; }
.login-alt { border:1px solid #eee; border-radius:12px; padding:16px; }
.login-err { color:${BRAND.vermell}; font-size:12.5px; margin:-4px 0 10px; }
.login-ajuda { margin-top:26px; font-size:12px; color:#6b6b6b; text-align:center; line-height:1.6; }
.login-foot { font-size:11.5px; color:#6b6b6b; text-align:center; }
.bootload { min-height:100vh; display:flex; flex-direction:column; align-items:center; justify-content:center; gap:14px; color:#6b6b6b; font-size:13px; }
.pill { font-size:11px; font-weight:700; padding:3px 9px; border-radius:20px; background:#f2f2f2; color:#6b6b6b; white-space:nowrap; }
.pill.demo { background:${BRAND.groc}22; color:#6b6b6b; }
.pill.err { background:#fdecec; color:${BRAND.vermell}; cursor:help; }
.rolpill { font-size:12px; font-weight:700; padding:6px 11px; border-radius:8px; background:#f2f2f2; color:#555; }
.sortir { border:1px solid #e2e2e2; background:#fff; color:#666; border-radius:8px; padding:7px 11px; font-size:12.5px; cursor:pointer; }
.sortir:hover { border-color:${BRAND.vermell}; color:${BRAND.vermell}; }
@media (max-width:760px){ .login{grid-template-columns:1fr;} .login-brand{padding:30px 24px; gap:16px;} .login-brand svg{width:130px;height:auto;} }
.toast { position:fixed; bottom:22px; left:50%; transform:translateX(-50%); background:${BRAND.negre}; color:#fff; padding:12px 20px; border-radius:10px; font-size:13.5px; z-index:40; box-shadow:0 6px 24px rgba(0,0,0,.25); }
.weeknav { display:flex; align-items:center; gap:8px; margin:0 0 12px; }
.wbtn { width:34px; height:34px; border:1px solid #ddd; background:#fff; border-radius:9px; font-size:18px; line-height:1; cursor:pointer; color:${BRAND.negre}; }
.wbtn:disabled { opacity:.35; cursor:not-allowed; }
.wbtn:hover:not(:disabled) { border-color:${BRAND.blau}; color:${BRAND.blau}; }
.wlabel { font-weight:700; font-size:14px; min-width:160px; text-align:center; }
.wtoday { margin-left:6px; border:0; background:#f2f2f2; color:#444; border-radius:8px; padding:8px 12px; font-size:12.5px; cursor:pointer; font-weight:600; }
.week th .thn { font-weight:700; }
.week th .thd { font-size:10px; color:#6b6b6b; font-weight:400; }
.week th .thf { font-size:9.5px; color:${BRAND.vermell}; font-weight:700; margin-top:1px; }
.week th.festiu-h { background:#fdeeee; }
.week th.festiu-h.vac { background:#eef2fb; } .week th.festiu-h.vac .thf { color:#5b76c4; }
.week th.festiu-h.fora { background:#f4f4f4; } .week th.festiu-h.fora .thf { color:#6b6b6b; }
.week th.festiu-h.lliure .thf { color:#c9932a; }
.week th.cap-setmana { background:#f3f4f6; color:#6b6b6b; }
.week th.cap-setmana.festiu-h { background:#eef2fb; }
.week td.cap-setmana { background:#fcfcfd; }
.week tr.pati td.cap-setmana, .week tr.migdia td.cap-setmana { background:#f7f7f8; }
.week td.festiu { background:#fbeaea; }
.week td.festiu.vac { background:#eef2fb; }
.week td.festiu.fora { background:#f5f5f5; }
@media (max-width:820px){ .espais-layout{flex-direction:column;} .espais-side{width:100%; position:static; max-height:210px; display:flex; flex-wrap:wrap;} .espai-row{width:auto; border:1px solid #eee; border-radius:20px; margin:3px;} .espai-row.on{box-shadow:none; border-color:${BRAND.blau};} .two-col{grid-template-columns:1fr;} .dualcal{grid-template-columns:1fr;} .scan input{width:150px;} .scancols{grid-template-columns:1fr;} .cartcols{grid-template-columns:1fr;} .cart{position:static; max-height:none; overflow:visible;} .scancols > div:last-child{position:static; max-height:none; overflow:visible;} }

.sr { position:absolute; left:0; top:0; width:1px; height:1px; margin:-1px; padding:0; border:0; overflow:hidden; clip:rect(0 0 0 0); white-space:nowrap; }
.tblwrap { position:relative; }
.form-err { background:#fdecec; color:#9b0010; border-radius:8px; padding:9px 11px; font-size:13px; margin:10px 0 0; }
.banner-err { display:flex; gap:12px; align-items:center; justify-content:space-between; flex-wrap:wrap; background:#fdecec; color:#7a0010; border-bottom:1px solid #f5c2c7; padding:10px 22px; font-size:13px; }
.nota.err { color:#9b0010; }
.nomfix { display:block; padding:6px 8px; font-size:12.5px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; min-width:0; border:1px solid transparent; }
.modal:focus { outline:none; }
.qbtn, .x { min-width:28px; min-height:28px; }
@media (max-width:820px){ .espais-layout{ align-items:stretch; } .espais-detail{ width:100%; } }
@media (max-width:640px){
  .top { position:static; flex-wrap:wrap; gap:8px; padding:10px 14px; }
  .brand-s { display:none; }
  .whoami { flex-wrap:wrap; gap:6px; width:100%; justify-content:flex-end; min-width:0; }
  .whoami select { max-width:100%; flex:1 1 180px; min-width:0; }
  .who-name { flex:1 1 auto; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
  .tabs { top:0; padding:0 8px; }
  .main { padding:14px 12px; }
  .overlay { padding:10px; align-items:flex-start; }
  .modal { width:100%; padding:16px 14px; max-height:calc(100vh - 20px); }
  .camp2 { grid-template-columns:1fr; gap:0; }
  .modal-act { flex-wrap:wrap; }
  .modal-act .btn { flex:1 1 auto; }
  .erow, .prow { flex-wrap:wrap; }
  .erow .cell.eq { flex:1 1 100%; order:5; }
  .addrow { flex-wrap:wrap; }
  .addrow input, .addrow select { flex:1 1 140px; min-width:0; }
  .hero { padding:14px 16px; }
  .banner-err { padding:10px 14px; }
}
`;
