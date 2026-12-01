# ONEIROI / MELICERTES 견적 데이터 (10/30~12/01 누적). 단가 KRW, usd/eur는 원통화.
def Q(up=None, lt=None, org='정품', **k): d=dict(up=up, lt=lt, org=org); d.update(k); return d
def T(t): return dict(up=None, lt=None, org=None, text=t)
def R(desc, pn, qty, unit, note='', opt=False, force=False, **s): return dict(desc=desc, pn=pn, qty=qty, unit=unit, note=note, opt=opt, force=force, s=s)
def blk(vessel, maker, equip, note, rows, excl=()): return dict(vessel=vessel, maker=maker, equip=equip, note=note, rows=rows, excl=excl)
B=[]
M='MELICERTES'; O='ONEIROI'
# ================= MELICERTES =================
B.append(blk(M,'GREEN INSTRUMENTS','Aux boiler O2 analyzer G36a',
 'XINYUN 최저지만 다른 업체의 약 1/5 — 정품·사진 확인 필수(DDP CHINA) / 그 다음 S1(EUR)·한일 / 한일·RMS·S1 덴마크 출고(운송·통관 별도) / 옥슨 OEM 가장 비쌈',
 [R('O2 Analyzer for Aux Boiler','Serial 3600-9315 / Part ID 01243',4,'PCS','XINYUN USD 750 / S1 EUR 3,540.90 / S1: 현지 픽업·국제운송·통관 실비 별도',
    x=Q(usd=750,lt=5),o=Q(7475000,30,'OEM'),r=Q(5800000,7),s=Q(eur=3540.9,lt=20),h=Q(5659431,10)),
  R('Packing & handling fee (RMS)','',1,'TIME','RMS 별도 청구 — 비교금액에 포함',force=True,r=Q(160000,7))]))
B.append(blk(M,'SPECS','M/E oil mist detector',
 'XINYUN 최저(DDP CHINA, 5일) — Suction fan USD 20은 비정상적으로 낮아 확인 필요 / 포장비(3번)는 XINYUN 없음 → 비교금액은 1~2번 / RMS 4주, S1 6주, 옥슨 40일',
 [R('Oil mist detector for ME – sensor unit','SPDH-V3C001-R0',1,'PCS','S1: 보증 납품 기준 1년, 설치·시운전 제외',x=Q(usd=1368,lt=5),o=Q(2020000,40),r=Q(1985000,28),s=Q(usd=1376.1,lt=42)),
  R('Suction fan for oil mist detector','SF-02002',10,'PCS','',x=Q(usd=20,lt=5),o=Q(122400,40),r=Q(120000,28),s=Q(usd=83.6,lt=42)),
  R("Maker's handling & export packing charge",'HC',1,'TIME','',o=Q(161000,40),r=Q(175000,28),s=Q(usd=100,lt=42))]))
sk=[('Sanitary gasket (80A, silicon)','H20220602002-01',2),('Gland fitting (top)','-02',2),('Backup ring','-03',4),('O-ring','-04',4),('O-ring','-05',4),('Sponge','-06',4),
    ('Gland fitting (bottom)','-07',2),('U.V. lamp, quartz','-08',2),('Sleeve, quartz (SKUV-Q)','-09',3),('O-ring, silicon','-10',2),('Glass','-11',2)]
so=[115000,299000,40300,28800,28800,69000,299000,1000500,862500,28800,161000]; sr=[80500,207000,11500,5700,5700,92000,207000,554000,519000,5700,92300]
ss=[77000,198000,11000,5500,5500,88000,198000,528000,495000,5500,88000]; sh=[103000,267800,36050,25750,25750,61800,267800,896100,772500,25750,144200]
B.append(blk(M,'SAMKUN CENTURY','U.V. sterilizer JSA-5000','S1 최저(OEM, 정품 공장 동일제품) / RMS 정품이 근소한 차이 / 납기 모두 5일',
 [R(d,('H20220602002'+p if p.startswith('-') else p),q,'PCS','S1: OEM (정품 공장 동일제품)' if i==0 else '',o=Q(so[i],5),r=Q(sr[i],5),s=Q(ss[i],5,'OEM'),h=Q(sh[i],5)) for i,(d,p,q) in enumerate(sk)]))
hm=[('Steam trap (disc type)','DWG HSTDS-J01-R0',2),('Mechanical seal (mill pump)','LSP-1200-SIM-PLC-2Y-02-R0',1),('Casing O-ring (mill pump)','Pos.107',1),
    ('Suction cover O-ring (mill pump)','Pos.108',1),('Oil seal (mill pump)','Pos.118',2),('Seal cover O-ring (mill pump)','Pos.121',1),
    ('Oil pump – primary burner (SUNTEC AN77C)','',1),('Oil pump – secondary burner (DANFOSS BFP 21 L5)','',1),('Temp. sensor K(H1) water-proof 0.75 class','',2)]
ho=[253000,63300,1200,1200,2300,1200,109300,86300,115000]; hr=[253000,173000,2300,2300,5700,2300,115000,138000,263000]; hrl=[3,3,3,3,3,3,5,3,3]
hs=[214500,60500,7700,7700,9900,7700,104500,77000,385000]; hh=[506000,695750,69575,69575,56925,69575,948750,822250,1138500]
B.append(blk(M,'HANWHA OCEAN / HMMCO','Waste oil incinerator MAXI 1200 SL WS','옥슨(OEM) 최저 / RMS·S1 비슷(약 148만) / 한일만 크게 높음 / 한일: 스팀트랩 10K-15A 기준',
 [R(d,p,q,'PCS',{0:'S1: MILL PUMP MOTOR 명판 사진 요청',7:'S1: DANFOSS BFP 기준'}.get(i,''),o=Q(ho[i],5,'OEM'),r=Q(hr[i],hrl[i]),s=Q(hs[i],10,'OEM' if i<8 else '정품'),h=Q(hh[i],20)) for i,(d,p,q) in enumerate(hm)]))
B.append(blk(M,'HERIANA','Air temp & humidity transmitter BTH-1300','한일 최저 / 4곳 모두 20일',
 [R('Air temperature & humidity transmitter (S/N NA235680)','BTH-1300',1,'PCS','',o=Q(1552500,20),r=Q(1558000,20),s=Q(1485000,20),h=Q(1433700,20))]))
B.append(blk(M,'HANJIN FILTER','D/G micro pilot F.O. filter (6 µm)','옥슨·RMS 같은 단가 / S1은 국산 카피품',
 [R('Micro pilot fuel oil filter','',20,'PCS','S1: IMITATION (Made in Korea)',o=Q(92000,5,'미기재'),r=Q(92000,5),s=Q(96800,7,'카피품(국산)'))]))
B.append(blk(M,'SEJIN','Vacuum toilet WT-0994','RMS·옥슨 비슷(RMS 최저) / 한일 가장 비싸고 35일',
 [R('Water valve','5004005',2,'PCS','',o=Q(468100,20,'미기재'),r=Q(469000,21),h=Q(565008,35)),
  R('Vacuum breaker R1/2','6001015',2,'PCS','',o=Q(94300,20,'미기재'),r=Q(95000,21),h=Q(113835,35)),
  R('Controller','1509633',4,'PCS','옥슨 최종 견적서 2EA 기재 → 4EA 환산',o=Q(676200,20,'미기재'),r=Q(670000,21),h=Q(816277,35))]))
B.append(blk(M,'CONSILIUM MARINE','Fire detection – SOLO tester','옥슨 KIT 최저(약 1/2, 3일) / 한일·RMS 비슷 (RMS 포장비 100,500 포함)',
 [R('SOLO 461 cordless heat detector tester (head)','SOLO461',1,'PCS','옥슨 KIT: 460 head 1, 770 baton 2, 727 charger 1 (2~4번 포함)',o=Q(1942400,3),r=Q(1860000,28),h=Q(1909122,25)),
  R('Ex SOLO heat detector, bag + heat element','5101516-00A',1,'PCS','',o=T('1번 포함'),r=Q(1460000,28),h=Q(1501314,25)),
  R('SOLO battery baton','SOLO 760',1,'PCS','760 단종 → 770 대체',o=T('1번 포함'),r=Q(610000,28),h=Q(623630,25)),
  R('SOLO fast charger','SOLO 726',1,'PCS','726 단종 → 727 대체',o=T('1번 포함'),r=Q(350000,28),h=Q(358130,25)),
  R('Packing & handling fee (RMS)','',1,'TIME','RMS 별도 청구 — 비교금액에 포함',force=True,r=Q(100500,28)),
  R('[옵션] Fibreglass telescopic pole 4.5m','SOLO 100',1,'PCS','옥슨 추가 제안',opt=True,o=Q(1000500,3)),
  R('[옵션] Fibreglass telescopic pole 2.2m','SOLO 108',1,'PCS','옥슨 추가 제안',opt=True,o=Q(588800,3))]))
B.append(blk(M,'MARINECOM','Radar magnetron','RMS 최저 + 1~2 영업일',
 [R('Magnetron for X-band radar','MG5436',2,'PCS','',o=Q(2530000,3,'미기재'),r=Q(2350000,2),h=Q(2832000,3)),
  R('Magnetron for S-band radar','MG5223F',1,'PCS','',o=Q(3795000,3,'미기재'),r=Q(3520000,2),h=Q(4012000,3))]))
B.append(blk(M,'HANLA IMS','Tank gauging FLT-100R','한일 최저 + 10일',[R('R/I converters','',3,'PCS','',o=Q(862500,15),r=Q(865000,15),h=Q(803000,10))]))
B.append(blk(M,'LUXCO (WESTRONICS)','Alarm monitoring system','옥슨 최저 / RMS 가장 빠름(1~2 영업일) / 옥슨 결제 3개월',
 [R('Group annunciator card (steering gear alarm, ECR/WH)','',2,'PCS','',o=Q(50000,15),r=Q(67000,2),h=Q(55775,15))]))
B.append(blk(M,'DONGHWA PNEUTEC','Control air compressor – EL motor','RMS 약 25% 저렴(임펠러 포함) / 옥슨 60일, RMS 8주 / S1은 임펠러만 7,150,000 견적 → 비교 제외(확인 필요) / 최근 요청 수량: 임펠러 2개',
 [R('EL motor','',1,'PCS','옥슨 금액은 임펠러 포함',o=Q(12735100,60),r=Q(9200000,56),s=T('N/A')),
  R('Impeller for EL motor (item 6)','',1,'PCS','S1 7,150,000 — 모터 포함 가격인지 확인 필요 / 최근 요청 2개',o=T('1번 포함'),r=Q(345000,56),s=Q(7150000,3))],excl=('s',)))
B.append(blk(M,'WAGO','M/E EGR O2 sensor SD card','S1 최저 / AFS는 다른 P/N(000-000, 1GB) / 최근 요청 수량 1개',
 [R('SD card for EGR O2 sensors','758-879/000-001',3,'PCS','RMS: 견적서 KRW 칸에 245.05 → USD로 보고 환산 / AFS: 1GB(000-000) EUR 174.41',r=Q(usd=245.05,lt=75,org='OEM'),s=Q(231000,21),a=Q(eur=174.41,lt=42))]))
B.append(blk(M,'MRC','Telephone system','한일 최저 / RMS는 전화기 ASSY 호환품(범위 다름)',
 [R('Handset with cord (LVD-115D)','',2,'PCS','RMS: 전화기 ASSY 호환품, IP·ID·PW 확인 필요',r=Q(390000,10,'호환품'),h=Q(118000,15))]))
B.append(blk(M,'HI AIR KOREA','AC package HIP-10WDE – BLDC motor driver','DINTEC 저렴 / RMS는 모터·드라이버·센서 세트라 범위 다름',
 [R('Driver for BLDC motor','HDR004F100',5,'SET','RMS: 1 SET = BLDC motor + front driver + hall sensor / DINTEC: 드라이버 단품',r=Q(1725000,14),d=Q(1160000,35))]))
B.append(blk(M,'DR. E. HORN','D/G oil mist detector MEV282','옥슨만 단가 / RMS 명판 사진 필요 / 단종 → MEV283 대체, EXW DENMARK',
 [R('Oil mist detector for GE','MEV282 → MEV283',2,'PCS','',o=Q(13500000,60),r=T('명판 사진 필요')),
  R("Maker's handling & export packing charge",'',1,'TIME','',o=Q(100000,60))]))
B.append(blk(M,'ALFA LAVAL','Aux boiler OS-TCI / Purifier S938 / FWG salinometer','노즐 2종은 아직 단가 없음(옥슨 사진 요청, RMS 견적 불가, AFS 회신 대기) / 3~5번 옥슨만, 중국산(EQ) EXW CHINA',
 [R('Nozzle heating element (TAG 1F187)','',2,'PCS','',o=T('사진 필요'),r=T('견적 불가'),a=T('회신 대기')),
  R('Oil nozzle (Tag S-F1-3, DWG 8610000162)','',1,'PCS','',o=T('사진 필요'),r=T('견적 불가'),a=T('회신 대기')),
  R('Purifier S938 inspection kit','8610000162',2,'PCS','옥슨: 중국산 비품',o=Q(95000,10,'대체(EQ)'),r=T('견적 불가')),
  R('Purifier S938 overhaul kit','9020058-01',1,'PCS','옥슨: 중국산 비품',o=Q(540000,10,'대체(EQ)'),r=T('견적 불가')),
  R('FWG salinometer DS-23 electrode unit','9020064-02',1,'PCS','옥슨: 로고 없는 정품',o=Q(1810000,10),r=T('견적 불가'))]))
B.append(blk(M,'NORGREN','M/E EGR air filter element','RMS만 견적 / 90일',[R('Air filter element – service kit F05G 40mic','3653-28',100,'PCS','',r=Q(99500,90,'OEM'))]))
B.append(blk(M,'DANFOSS','M/E pressure transmitter','RMS만 견적 / 90일',
 [R('MBS3350 0~6 bar','060G6727',1,'PCS','구매 진행중',r=Q(261500,90)),R('MBS3300 -1~15 bar','060G6736',1,'PCS','',r=Q(250000,90)),R('MBS9300 -0.1~0.2 bar','064G5260',1,'PCS','',r=Q(430000,90))]))
B.append(blk(M,'SIEMENS','M/E SIPART PS2 I/P converter','RMS 최저(60일) / AFS는 2주, 유럽 출고, 반품 불가',
 [R('I/P converter SIPART PS2','C73451-A430-D80',2,'PCS','지멘스 컨택중. / AFS EUR 855.33',r=Q(870000,60,'OEM'),a=Q(eur=855.33,lt=14))]))
B.append(blk(M,'VEGA','M/E EGR VEGABAR 83','AFS만 견적(8일, 반품 불가) / RMS 견적 불가',
 [R('Diff. press transmitter MASTER (S/N 6290676)','B83.AMDUSGGMSXKI1XX',1,'PCS','AFS EUR 1,441.63',r=T('견적 불가'),a=Q(eur=1441.63,lt=8)),
  R('Diff. press transmitter SLAVE (S/N 60392712)','B83.AMDUSGGMHXKI1AX',1,'PCS','AFS EUR 1,696.66',r=T('견적 불가'),a=Q(eur=1696.66,lt=8))]))
aq=[('Sediment filter','AIPRO-20M-QM',22.79),('RO membrane','AISTRO-2-QM',41.02),('Pre carbon cartridge','AICRO-3-QM',27.35),('Post carbon cartridge','AICRO-4-QM',27.35),('UF membrane','UF MEMBRANE',41.02)]
B.append(blk(M,'AQUAFILTER','Water fountain filter EXCITO-5-B','RMS만 견적 / 호환품 / 견적서 KRW 칸의 금액을 USD로 보고 환산(확인 필요)',
 [R(d,p,6,'PCS',f'RMS 견적서 단가 {u}',r=Q(usd=u,lt=10,org='호환품')) for d,p,u in aq]))
B.append(blk(M,'GME','M/E shaft torque meter GT 2000','RMS만 견적 / 교정 엔지니어 출장 포함, 항공·숙박 실비 별도 / 30 영업일',
 [R('Shaft torque meter GT 2000 – transducer in rotor','',1,'PCS','납기 30 영업일',r=Q(4300000,42)),
  R('Service engineer – initial calibration (basic daily rate)','',1,'DAY','',r=Q(1430000,None)),
  R('Service engineer – travel time / waiting','',1,'DAY','',r=Q(716000,None)),
  R('Travel expenses / accommodation','',1,'LOT','실비',r=T('실비'))]))
B.append(blk(M,'HIMSEN','D/G MP high pressure pump (H35DF)','견적 낸 업체 없음 (RMS N/A)',
 [R('MP high pressure pump','Doc M6988021 Pos.2-5',1,'PCS','',r=T('N/A')),
  R('O-ring for MP high pressure pump','DWG M5257027X Pos.3',4,'PCS','',r=T('N/A')),
  R('O-ring for MP high pressure pump','DWG M5257025X Pos.4',4,'PCS','',r=T('N/A'))]))
B.append(blk(M,'PHOENIX CONTACT','EGR valves – solid state relay (MLC_R02)','AFS만 견적 / 2~3일 / 터미널은 SSR에 기본 포함',
 [R('Solid state relay PLC-OPT 28.8V DC push-in','2900398',3,'PCS','AFS EUR 97.76',a=Q(eur=97.76,lt=3)),
  R('Terminal for solid state relay','',1,'PCS','SSR 완제품 모듈에 베이스 터미널 포함',a=T('SSR에 포함')),
  R('Jumper – PLC-RSC accessory (red), 5pcs/bag','',2,'BAG','요청 8개 → 5개입 2봉',a=Q(eur=9.17,lt=3))]))
B.append(blk(M,'BATTERY','Lifeboat / emergency generator battery (MLC_R06)','AFS만 견적 / 구명정 배터리 DELCO 대체 제안 / 비상발전기 배터리는 정보 요청',
 [R('Battery for lifeboat 12V 70AH (요청 Varta 6-QW-70)','',6,'PCS','AFS: DELCO 12V 70AH, 납기 미기재',a=Q(eur=87.27,lt=None,org='대체품')),
  R('Battery for emergency generator (Daejin PNB 12200 400AH)','',4,'PCS','AFS: 사진·메이커 정보 요청',a=T('정보 요청'))]))
B.append(blk(M,'TOTALENERGIES / KLÜBER','Lube oil & grease (MLC_R10)','AFS만 견적 / 3일 / 그리스 요청 20kg → 25kg 팩 kg당 단가',
 [R('Barelf SM 46 (20L pail)','',200,'L','',a=Q(eur=9.63,lt=3)),R('Barelf CH 100 (20L pail)','',200,'L','',a=Q(eur=14.42,lt=3)),
  R('Visga 68 (20L pail)','',100,'L','',a=Q(eur=6.71,lt=3)),R('Klüberquiet BOH 72-102 grease (25kg pack)','',25,'KG','요청 20kg',a=Q(eur=198.59,lt=3)),
  R('[옵션] Klüberquiet BOH 72-102 grease (1kg pack)','',1,'PKG','',opt=True,a=Q(eur=449.04,lt=3))]))
# ================= ONEIROI =================
B.append(blk(O,'PARKER / ATOS','Ballast hyd. solenoid valve (HYD.VRC)','PARKER는 DINTEC 최저(65일), 옥슨 EXW CHINA 10일 / ATOS는 DINTEC 최저(5일, 신형 DHWL8), RMS 견적 불가 / 한일 85일',
 [R('Solenoid valve D1VW4CNJWF (THR type)','DWG VO61-W2008-9',3,'PCS','옥슨 EXW CHINA / RMS 신형 D1VW004CNJW',o=Q(273700,10),r=Q(500000,90),h=Q(1444575,85),d=Q(250000,65)),
  R('Solenoid valve D1VW20DNJWF (O/S type)','DWG VO61-W2008-10',3,'PCS','옥슨 EXW CHINA / RMS 신형 D1VW020DNJW',o=Q(354200,10),r=Q(649000,90),h=Q(1444575,85),d=Q(250000,65)),
  R('Solenoid valve ATOS DHW-0713P','DWG VO61-W2008-6',3,'PCS','단종 → 옥슨 DHWL-8-0713H, DINTEC 신형 DHWL8',o=Q(2690000,3),r=T('견적 불가'),h=Q(4928550,85),d=Q(2538000,5)),
  R('Solenoid valve ATOS DHW-0751/2','DWG VO61-W2008-7',3,'PCS','단종 → 옥슨 DHWL-8-0751/2',o=Q(2740000,3),r=T('견적 불가'),h=Q(4928550,85),d=Q(2587000,5))]))
B.append(blk(O,'HI AIR KOREA','Shaft generator room A/C – fan & motor','한일 최저(RMS와 2,700원 차) / RMS 14일, 한일·옥슨 40일',
 [R('Fan & motor for shaft gen. A/C unit (ECA-133BL)','DWG HIP-20WD-02-1',1,'UNIT','',o=Q(2472500,40),r=Q(2050000,14),h=Q(2047300,40),d=T('추후 제시'))]))
B.append(blk(O,'SEBANG GLOBAL BATTERY (ROCKET)','Water mist pump starter battery','옥슨 약 3% 저렴 / 위험물(해외탁송 불가)',
 [R('Rocket AGM starter battery AGM 60L2 12V 60Ah','',2,'PCS','',o=Q(125350,3,'미기재'),h=Q(129492,3))]))
B.append(blk(O,'HACCP MASTER','Galley – electric cooking range ER641','RMS 최저(3일) / DINTEC 재고 즉시 / 한일 가장 비쌈',
 [R('Cooking range hot plate','A4-210X297-5',4,'PCS','DINTEC: 재고(STK), 신형 11.33460.344',r=Q(320000,3),h=Q(708000,7),d=Q(582500,1))]))
B.append(blk(O,'FLUKE','Loop calibrator','한일 최저 / DINTEC USD',[R('FLUKE 707','',1,'PCS','DINTEC USD 1,320',h=Q(1619490,3),d=Q(usd=1320,lt=3))]))
jd=[('OH-radical lamp','1',2,960000,7,'OEM',519000,4,2150),('Flap valve base','2220153001',1,639600,20,'정품',615000,21,521),('Nut M6','2220153100',4,20400,20,'정품',19500,21,17),
    ('O-ring','2220153091',4,28800,20,'정품',27500,21,24),('O-ring','2220153088',4,28800,20,'정품',27500,21,24),('O-ring','2220153087',4,28800,20,'정품',27500,21,24),
    ('O-ring','2220153090',4,28800,20,'정품',27500,21,24),('Shaft seal','2220153031',2,482400,20,'정품',464000,21,393),('Shaft seal','2220153020',2,38400,20,'정품',36900,21,32),
    ('Sleeve','2220153017',4,20400,20,'정품',19500,21,17),('Plate','2220153015',2,39600,20,'정품',38000,21,33)]
B.append(blk(O,'JONGHAP / VACDRAIN','STP AEROB-45N / vacuum pump','RMS 최저 / DINTEC USD / RMS 램프 Ballast 옵션 별도',
 [R(d,p,q,'PCS','RMS: 램프만' if i==0 else '',o=Q(ou,ol,oo),r=Q(ru,rl),d=Q(usd=du,lt=3 if i==0 else 20,org='미기재')) for i,(d,p,q,ou,ol,oo,ru,rl,du) in enumerate(jd)]
 +[R('[옵션] Ballast for OH-radical lamp (RMS)','',2,'EA','RMS 사진 보고 제안',opt=True,r=Q(275000,4))]))
B.append(blk(O,'HF SCIENTIFIC','BWTS TRO port side cooler (HYUNDAI 4S-LP-H)','S1 최저(일괄 7일) / RMS 3일 / DINTEC 파워서플라이 60일, 품목 확인 요청',
 [R('Cooling chamber (CLX-XT)','HF28365MS',1,'SET','S1: cooling chamber + PWR supply 일괄',r=Q(2980000,3),s=Q(3969900,7),d=Q(3800000,10)),
  R('Power supply & temp. control assy','HF28360',1,'SET','',r=Q(1090000,3),s=T('1번 포함'),d=Q(1740000,60))]))
me=[('4/3-way proportional valve','4272-2012-0002-369',2,T('견적중')),('Screw','4272-2012-0002-382',12,T('견적중')),('Pressure transducer WIKA IS-3','4272-2012-0002-142',5,Q(1265000,60,'미기재')),
    ('Oxygen sensor A (set)','5672-0260-0001-248',20,Q(1725000,60,'미기재')),('Oxygen sensor B','5672-0260-0001-320',20,T('A에 포함')),('Pressure transmitter B','5672-0260-0001-261',2,T('명판사진 필요')),
    ('Pressure transmitter A','5672-0260-0001-273',2,T('명판사진 필요')),('Air filter complete NORGREN F05G-2AN-AM3','5672-0260-0001-057',8,Q(517500,10,'미기재')),
    ('pH sensor E+H CPS11D (new type)','CPS11D-7BT21',8,Q(1265000,10,'미기재')),('PMI sensor HSME','VIHBW-M20-W27-S4',1,T('견적중')),('pH 4 buffer solution 250mL','',1,Q(149500,10,'미기재')),
    ('pH 7 buffer solution 250mL','',1,Q(149500,10,'미기재')),('WAGO module for EGR','750-8216/040-00',1,T('견적중')),('3/2-way solenoid valve','3472-0200-0017-102',2,T('명판사진 필요')),
    ('Pressure transducer KISTLER','2272-1000-0023-28',2,Q(7370000,10,'미기재')),('Packing','2272-1000-0023-16',4,Q(11000,10,'미기재')),('Indicator valve','2272-1000-0023-185',2,T('견적중'))]
B.append(blk(O,'HANWHA MAN B&W','M/E 5G70ME-C10.5','옥슨만 견적(17개 중 9개 단가) / 다수 견적중·명판사진 필요 / DINTEC 현대엔진 부품 견적 불가 / 결제 3개월',
 [R(d,p,q,'EA','RMS: 상세 사진 필요' if 'PMI' in d else '',o=v) for d,p,q,v in me]))
B.append(blk(O,'STORE','Security seal / silica gel','옥슨만 견적 / 3일',
 [R('Security seal plastic L 200mm','61 52 05',200,'EA','옥슨: 380mm로 제안',o=Q(300,3,'미기재')),R('Security seal plastic L 400mm','61 52 05',200,'EA','옥슨: 380mm로 제안',o=Q(300,3,'미기재')),
  R('Silica gel 200g (100ea/box)','55 09 51',1,'BOX','',o=Q(81600,3,'미기재'))]))
B.append(blk(O,'NORGREN','M/E EGR air filter element','단가 없음 — RMS 명판·상세 확인 필요, DINTEC 견적 불가',
 [R('Air filter element – service kit F05G 40mic','3653-28',100,'EA','',r=T('명판 확인 필요'),d=T('견적 불가'))]))
B.append(blk(O,'GRUNDFOS','M/E EGR WTS water supply pump','RMS만 견적 / 7 영업일',
 [R('Impeller','A-99574543',1,'PCS','',r=Q(34000,7)),R('M/Seal','A-99574543',1,'PCS','',r=Q(290000,7))]))
cr=[('Pump complete (with motor)','',1,'SET',1996560),('O-ring','CRN3-7-37',4,'EA',16638),('Chamber','CRN3-7-4',8,'EA',44368),('Chamber with bearing','CRN3-7-4A',2,'EA',49914),
    ('Spacing pipe','CRN3-7-64',7,'EA',9982.8),('Spacing pipe','CRN3-7-64A',2,'EA',6655.2),('Spacing pipe','CRN3-7-64C',2,'EA',27730),('Packing for impeller','CRN3-8',14,'EA',None),
    ('Impeller','CRN3-7-49',8,'EA',33276),('Impeller, special','CRN3-7-49G',2,'EA',None),('Washer','CRN3-7-66',4,'EA',14419.6),('Nut','CRN3-7-67',2,'EA',8873.6),
    ('M/Seal','',2,'SET',288392),('Bearing ring','CRN3-7-47A',2,'EA',33276)]
B.append(blk(O,'GRUNDFOS CRN3-7','M/E EGR WTS pump','RMS만 견적 / 10 영업일 / 2품목 공급 불가',
 [R(d,p,q,u,'모터 포함 (3x220-255D/380-440Y V, 60Hz)' if i==0 else '',r=(Q(v,10) if v else T('N/A'))) for i,(d,p,q,u,v) in enumerate(cr)]))
B.append(blk(O,'UNITOR','IGG N2 / regulator / aqua filter cartridge','AFS 3품목 모두 견적(1~2일) / 레귤레이터 DINTEC USD 3,235 vs AFS EUR 196 — 같은 모델인지 확인 필요',
 [R('Nitrogen 99.999% (10L)','589069',1,'PCS','AFS 옵션1',a=Q(eur=426.20,lt=2),d=T('추후 제시')),
  R('Regulator','593632',1,'PCS','AFS 납기 미기재',a=Q(eur=196.19,lt=None),d=Q(usd=3235,lt=5,org='미기재')),
  R('Unitor 6M filter cartridge replacement pack','779260',10,'PCS','',a=Q(eur=629.15,lt=2),d=T('견적 불가')),
  R('[옵션] Nitrogen 99.999% (50L)','',1,'PCS','AFS 옵션2',opt=True,a=Q(eur=635.91,lt=2))]))
B.append(blk(O,'미제시 품목','TMC N2 generator / RIKEN gas detection','단가 없는 회신 모음',
 [R('TMC N2 generator & air feed comp. – drain kit, filter elements, water separator','',None,'','',r=T('회신 대기'),d=T('추후 제시')),
  R('RIKEN calibration gas CH4 / N2 cylinders','',None,'','',d=T('추후 제시')),
  R('RIKEN CH4 sensor SD-1RI ×10, O2 sensor SD-1OX ×1','',None,'','',d=T('견적 불가')),
  R('M/E parts (air filter element, repair kit, O-ring, packing, PMI sensor)','',None,'','현대엔진 부품 판매 정책',d=T('견적 불가'))]))
B.append(blk(O,'HANWHA OCEAN / EGR','EGR proximity sensor','XINYUN 최저(USD 170, 7일, DDP CHINA) / S1 3일',
 [R('Proximity sensor','DW-MS-703-P12G',2,'PC','XINYUN USD 170',x=Q(usd=170,lt=7),s=Q(627000,3))]))
B.append(blk(O,'SIEMENS','GCU motor thermistor','AFS만 견적 / 2주 / 반품 불가',[R('Thermistor motor protection relay','3RN2012-2BW30',3,'PCS','AFS EUR 243.27',a=Q(eur=243.27,lt=14))]))
B.append(blk(O,'DEIF','Insulation monitor with alarm SIM-Q','XINYUN만 견적 / 구형 단종 → 신형 / DDP SHANGHAI / 전액 선결제 후 5일',
 [R('Insulation monitor with alarm (upgraded type, AC220V)','SIM-Q',2,'PCS','USD 940',x=Q(usd=940,lt=5))]))
dd=[('Air filter element','FIL1200002-00',4,310000,'RMS 10/30 NELEUS 150,000'),('Oil separator element','FIL1200008-00',4,1028000,'RMS 10/30 NELEUS 900,000'),
    ('Oil separator gasket','GAS100058-00',8,62600,'RMS 10/30 NELEUS 23,000'),('Oil filter','FIL1300001-00',4,310000,'RMS 10/30 NELEUS 103,000'),('Air filter element','H300E',3,565000,'신규')]
B.append(blk(O,'DONGHWA PNEUTEC','Control air compressor NeX-55WB (RMS KQU-124206)','RMS만 견적 / 21 영업일 / NELEUS 건 RMS 10/30 단가보다 14~201% 비쌈',
 [R(d,p,q,'PCS',n,r=Q(u,21)) for d,p,q,u,n in dd]))
inc=[('Temp. sensor – primary chamber K(H1) 0.75','9',1,228000,'MELICERTES 건 263,000'),('Temp. sensor – secondary chamber K(H1) 0.75','11',1,228000,''),
     ('Flame detector','13',1,323000,'모델 2종 — 사진 필요'),('Pressure switch – combustion air','14',1,75000,''),('Pressure switch – combustion chamber','15',1,75000,''),
     ('Oil seal','9',4,5700,''),('Motor','1',1,634000,''),('Electrode unit','77S4062',2,11500,''),('Oil seal','118',6,5700,''),('Casing O-ring','107',4,2300,''),
     ('Suction cover O-ring','109',4,2300,''),('Double mechanical seal','106',1,173000,''),('Steam trap (disc type)','',2,253000,'')]
B.append(blk(O,'HMMCO (INCINERATOR)','Waste oil incinerator spares (RMS KQU-124209)','RMS만 견적 / 3 영업일 / 일부 품목은 MELICERTES 건과 같은 단가',
 [R(d,p,q,'PCS',n,r=Q(u,3)) for d,p,q,u,n in inc]))
B.append(blk(O,'(품목 확인 필요)','Oil filter / suction filter (RMS KQU-124207)','RMS만 견적 / 10 영업일',
 [R('Oil filter element','A406300401',4,'PCS','',r=Q(77500,10)),R('Suction filter assy (element)','A406302502',4,'PCS','',r=Q(225000,10))]))
B.append(blk(O,'(품목 확인 필요)','Silver carbon wound filter (RMS KQU-124208)','RMS만 견적 / 5 영업일 / 인증서 포함',
 [R('Silver carbon wound filter','SKPM-SML-077-01',2,'PCS','',r=Q(253000,5))]))
