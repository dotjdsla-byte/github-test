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

# ======================================================================
# 12/08 갱신: 신규 견적 반영 + 요청서 확인 결과 반영 + AEOLUS/NELEUS 재구성
# ======================================================================
def find(vessel, maker, equip=None):
    for b in B:
        if b['vessel']==vessel and b['maker']==maker and (equip is None or equip in b['equip']): return b
    raise KeyError((vessel, maker, equip))
def addnote(row, t): row['note']=(row['note']+' / ' if row['note'] else '')+t
A='AEOLUS'; N='NELEUS'; U='미확인'
# ---------- MELICERTES ----------
b=find(M,'GREEN INSTRUMENTS'); addnote(b['rows'][0],'XINYUN 이전 버전(11/25 15:13): USD 3,750/대, COPY PART, 12일 — 최신(15:22)은 USD 750 GENUINE 5일')
b['note']='XINYUN 최신 견적(USD 750, 정품, 5일)이 다른 업체의 약 1/5 — 같은 번호(XY-2026112312)의 이전 버전은 USD 3,750 COPY PART(12일)이라 어느 쪽이 맞는지 확인 필수'
b=find(M,'DR. E. HORN'); b['rows'][0]['s']['x']=Q(usd=4875,lt=40); addnote(b['rows'][0],'XINYUN: MEV283 신형, USD 4,875/대, DDP CHINA, 40일')
b['note']='XINYUN 최저(약 658만원/대, 신형 MEV283, 40일) vs 옥슨 1,350만원/대(60일) / RMS 명판 사진 필요 / 단종 → MEV283 대체, 옥슨은 EXW DENMARK(운송·통관 별도)'
b['rows'][1]['s']={'o':Q(100000,60)}
for r_,(a_,l_) in zip(find(M,'AQUAFILTER')['rows'],((12.82,3),(13.94,3),(13.94,3),(13.94,3),(33.06,3))): r_['s']['a']=Q(eur=a_,lt=l_)
find(M,'AQUAFILTER')['note']='AFS 최저(€12.82~33.06, 2~3일, 반품 불가) / RMS는 견적서 KRW 칸의 금액을 USD로 보고 환산(확인 필요) / 호환품(RMS)'
b=find(M,'VEGA'); b['equip']='M/E EGR VEGABAR 83 (B83 H형 / S형)'
b['rows']=[R('VEGABAR 83 B83.AMDUSGGMHXKI1AX (H형: 4~20mA HART, 표시창)','B83.AMDUSGGMHXKI1AX',1,'PCS',
   '요청서 SLAVE(S/N 60392712)로 AFS는 H형을, KOSSCO는 MASTER(S/N 60290676)를 H형으로 견적 — MASTER/SLAVE ↔ 형식 매칭 본선 명판 확인 필요',
   a=Q(eur=1696.66,lt=8),k=Q(1630000,35)),
  R('VEGABAR 83 B83.AMDUSGGMSXKI1XX (S형: 차압용 보조 전자부)','B83.AMDUSGGMSXKI1XX',1,'PCS','요청서 MASTER(S/N 6290676)로 AFS는 S형을, KOSSCO는 SLAVE(S/N 60392712)를 S형으로 견적(같은 사유)',
   a=Q(eur=1441.63,lt=8),k=Q(1430000,35))]
b['note']='KOSSCO 최저 — 단 DDP·VAT 별도, 4~5주 / AFS 8일(반품 불가) / RMS 견적 불가 / KOSSCO 견적서는 다른 선박분(S/N 60392748, 61414087×2, 61414231×2 = 5대, 총 10,610,000원 + VAT 10%)까지 한 장에 포함'
B.append(blk(M,'EL. STORE (RS PRO 외)','Electric store – cable, tape, tools (AFS 0000129926)','AFS만 견적 / 27품목 합계 €5,322.76 / 5일(장갑 2주) / 반품 불가 / 8번 PVC 테이프는 AFS가 단가 €0.24로 견적 — 단위 확인 필요',
 [R(d,'',q,'PCS',n,a=Q(eur=u,lt=l)) for d,q,u,l,n in [
  ('Flexicon FPAS conduit 10mm black 50m',1,213.77,5,''),('RS PRO brass cable gland PG9 (IP68)',20,4.76,5,''),('RS PRO cable tie 450×8 black PA66',2,20.23,5,''),
  ('RS PRO cable tie 150×3.6 black PA66',5,88.81,5,''),('RS PRO cable tie 142×2.5 black nylon',3,3.64,5,''),('3M Scotch 35 yellow PVC tape 19mm×20m',10,18.92,5,''),
  ('3M 33+ black PVC tape 19mm×20m',10,18.69,5,''),('PVC insulation tape 19mm blue 10m',10,0.24,5,'AFS: 이 품목으로 견적했으니 확인 요청'),('3M Scotch 35 white PVC tape 19mm×20m',10,19.97,5,''),
  ('RS PRO red PVC tape 19mm×33m',10,8.18,5,''),('DeWalt tool bag 1680D with shoulder strap',1,259.11,5,''),('WAGO 221 lever connector set (2/3/5-way)',1,99.67,5,''),
  ('Klein Tools ratcheting crimper for insulated terminals',1,83.95,5,''),('Wera insulated screwdriver set 17pc',1,208.85,5,''),('Stanley FMHT66719-0 electric screwdriver 0.9Nm USB',1,107.77,5,''),
  ('HellermannTyton halogen-free heat shrink 3mm×1.2m',5,22.55,5,''),('TE heat shrink 4mm×1.2m 4:1',5,18.58,5,''),('TE heat shrink 6mm×1.2m 3:1',5,20.00,5,''),
  ('Vishay 534 5kΩ rotary potentiometer 10-turn',2,78.41,5,''),('Legrand Plexo junction box IP55 105mm',1,23.64,5,''),('MG Chemicals lead-free flux paste 50ml',1,27.57,5,''),
  ('Weller lead-free solder wire 300µm',1,76.59,5,''),('XL A670 cut F13 PU glove black',20,9.17,14,''),('XXL A780 FR arc cut D13 level 2 glove',6,23.23,14,''),
  ('Peli IECEx LED torch yellow rechargeable 110lm',10,147.84,5,''),('RS PRO ATEX magnetic field detector 0.3mT',1,147.08,5,''),('Unilite LED hand lamp rechargeable',2,280.24,5,'')]]))
B.append(blk(M,'FRANCIS SEARCHLIGHTS','Bridge / ice search light lamp (AFS 0000130733)','AFS만 견적 / 단가 €14.05 / 납기 미기재 / 요청서(36번)는 Xenon 램프 D20195 ×2인데 AFS는 Halogen 램프 230V 2000W GY16 CP43 ×3 견적 — 램프 종류·수량 확인 필요',
 [R('Searchlight lamp 230V 2000W GY16 CP43 (Halogen)','',3,'PCS','요청서: Bridge Search Light LX480RC 2000W Xenon lamp D20195 ×2',a=Q(eur=14.05,lt=None,org='대체품'))]))
B.append(blk(M,'EMERSON (AVENTICS)','Air regulator 1/2" G 10 bar (AFS 0000130404)','AFS만 견적 / 5일 / 반품 불가',
 [R('Air regulator 1/2" G, 10 bar, R412007121 AS3-RGS (5200 L/min)','R412007121',2,'PCS','',a=Q(eur=226.55,lt=5))]))
# ---------- ONEIROI ----------
B.append(blk(O,'MAN B&W (ME 5G70ME-C10.5-GA)','M/E flow switch / temperature sensor + control signal PCB (요청 24번)','XINYUN만 견적 / 2세트 USD 2,516/세트(품목 1·2를 1세트로 묶음) / DDP SHANGHAI / 본선 입항 CHINA 12/15 — 긴급',
 [R('Flow switch / temperature sensor (TE8113/FS8114) + control signal PCB – 1 SET','EA-01-6550-0001 / -0005 (book 5 p.12)',2,'SET','요청: 센서 2개 + PCB 2개 = 2세트 / XINYUN USD 2,516 / 납기 미기재 / 매뉴얼에 메이커·모델 없음 — 첨부 참조',x=Q(usd=2516,lt=None))]))
B.append(blk(O,'REXROTH (gas bleed valve)','Seat valve R900214055 M-3SED6CK1X/350CG24N9K4QMAG24 (AFS 0000129910)','AFS만 견적 / 약 7일 / 반품 불가 / Gas bleed valve 예비품',
 [R('Seat valve M-3SED6CK1X/350CG24N9K4QMAG24','R900214055',2,'PCS','AFS €1,894.20',a=Q(eur=1894.2,lt=7))]))
b=find(O,'NORGREN'); b['note']='RMS: 명판·상세 사진 필요 / DINTEC 견적 불가'
b=find(O,'(품목 확인 필요)','Oil filter'); b['maker']='DONGHWA PNEUTEC (MAIN AIR COMP. H-274)'; b['equip']='Main air compressor – oil filter / suction filter (RMS KQU-124207)'
b['note']='RMS만 견적 / 10 영업일 / 본선 요청(11/27, Routine): 싱가포르 12월 입항'
b=find(O,'(품목 확인 필요)','Silver carbon'); b['maker']='SAMKUN CENTURY (F.W. STERILIZER)'; b['equip']='F.W. sterilizer – silver carbon wound filter (RMS KQU-124208)'
b['note']='RMS만 견적 / 5 영업일 / 인증서 포함 / 본선 요청(11/27, Routine): 싱가포르 12월 입항'
b=find(O,'HMMCO (INCINERATOR)'); b['note']='RMS만 견적 / 3 영업일 / 안전장치(온도센서·화염감지기·압력스위치)는 본선 예비 없음 — 없으면 소각기 운전 불가 / 요청 11/27(Routine) 싱가포르 12월 / 일부 품목은 MELICERTES 건과 같은 단가'
find(O,'DONGHWA PNEUTEC')['note']='RMS만 견적 / 21 영업일 / NELEUS 건 RMS 10/30 단가보다 14~201% 비쌈 / 5번 H300E는 JEMACO / 본선 요청 11/27(Routine) 싱가포르 12월'
find(O,'DONGHWA PNEUTEC')['equip']='Service/control air compressor NeX-55WB (RMS KQU-124206)'
b=find(O,'미제시 품목'); b['equip']='TMC N2 generator / RIKEN gas detection'
tmc=[('Oil filter','705050',6,'pc'),('Shaft seal kit','302763',1,'pc'),('Elastic ring','304375',1,'pc'),('Coupling half','304376',1,'pc'),('Oil separator','700230',4,'pc'),
     ('O-ring','302507',4,'pc'),('O-ring','302508',4,'pc'),('Condensate drain','302839',1,'pc'),('Air filter (Maritime Protection AS)','704150',4,'pc')]
b['rows']=[R('[TMC N2 generator] '+d,p,q,u,'본선 요청 11/27(Routine, 연간 소모품) / 견적 낸 업체 없음',r=T('회신 대기'),d=T('추후 제시')) for d,p,q,u in tmc]+b['rows'][1:]
# ---------- AEOLUS ----------
B.append(blk(A,'EATON UPS','Custody transfer UPS battery (9SX3000IM)','옥슨 최저(ES9-12 대체품, 3일) / 정품이면 S1 451,000원(3일) 또는 한일 610,060원(5일)',
 [R('Custody transfer system battery 12V 9Ah ×8 (replacement for 9SX3000IM)','744-A4313',1,'SET','옥슨: ES9-12 / 한일: EATON 정품 / S1: UPS 본체 1대분 12V 9AH 8CELL / 납기 2027.03',o=Q(190000,3,'미기재'),s=Q(451000,3),h=Q(610060,5))]))
B.append(blk(A,'DONGHWA PNEUTEC','Control air compressor NeX-55WB – temperature sensor','S1 최저(OEM 7일) / RMS 4일 / 옥슨 3일 / DINTEC 정품 30일',
 [R('Temperature sensor','NXW55-480R Part 18',1,'EA','',o=Q(247800,3),r=Q(161000,4),s=Q(99000,7,'OEM'),d=Q(250000,30))]))
B.append(blk(A,'SEBANG GLOBAL BATTERY (ROCKET)','Ship\'s batteries (대체품)','한일 약 5% 저렴 / 옥슨 3일 / 위험물(해외탁송 불가) / Radio 배터리는 사양·수량이 달라 비교 제외',
 [R('General battery 2V (MSB600) 600Ah','KT-20723',12,'EA','옥슨 1SET(=12PCS) 3,726,000 → 셀당 환산',o=Q(310500,3,'대체품'),h=Q(297000,5,'대체품')),
  R('Main UPS battery 12V 200Ah (ESP200)','DH-BC-12-ESP-0200-01',20,'EA','옥슨 "1 SET×411,700" 기재(NOT SET) → 블록 단가로 환산, 확인 필요',o=Q(411700,3,'대체품'),h=Q(392040,5,'대체품')),
  R('IAS UPS battery 12V 150Ah (ESP150)','H2523-SP-4001',40,'EA','옥슨 "2 SET×351,900" 기재(NOT SET) → 블록 단가로 환산, 확인 필요',o=Q(351900,3,'대체품'),h=Q(332640,5,'대체품')),
  R('Starting battery for water mist 12V 60Ah (AGM60L2)','',2,'EA','',o=Q(125350,3,'대체품'),h=Q(118800,5,'대체품')),
  R('Radio battery 24V 200Ah (ESP200-12)','KT-20723',20,'EA','한일 12V 블록 20EA / 옥슨 2V 셀 12PCS=1SET 1,600,800 — 사양·수량 확인 필요',force=False,h=Q(392040,5,'대체품'),o=T('수량 확인'))]))
_me=[('Air filter complete NORGREN F05G-2AN-AM3','5672-0260-0001-57',8,'set',Q(517500,10,'정품'),Q(621000,5,'OEM')),
     ('Air filter element (service kit F05G 40mic)','3653-28',100,'pcs',Q(86300,70,'정품'),Q(99500,90,'OEM')),
     ('Oxygen sensor A (SET 판매)','5672-0260-0001-248',20,'set',Q(1725000,90,'정품'),None),('Oxygen sensor B (A에 포함)','5672-0260-0001-320',20,'set',T('A에 포함'),None),
     ('Pressure transmitter B','5672-0260-0001-261',2,'set',Q(517500,90,'정품'),None),('Pressure transmitter A','5672-0260-0001-273',2,'set',Q(322000,90,'정품'),None),
     ('3/2-way solenoid valve','3472-0200-0017-102',2,'set',Q(1127000,30,'정품'),None),('O-ring','3472-0200-0017-24',2,'pc',T('엔진메이커 견적 필요'),None),
     ('4/3-way proportional valve','4272-2012-0002-369',2,'set',T('중국업체 견적'),None),('Repair kit','4272-2012-0002-308',30,'set',T('엔진메이커 견적 필요'),None),
     ('Screw','4272-2012-0002-382',12,'pc',T('엔진메이커 견적 필요'),None),('Pressure transducer WIKA IS-3','4272-2012-0002-142',5,'pc',Q(1265000,60,'정품'),None),
     ('Packing','5472-0900-0255-242',4,'pc',T('엔진메이커 견적 필요'),None),('Packing','5472-0900-0255-421',2,'pc',T('엔진메이커 견적 필요'),None),
     ('Pressure transducer KISTLER','2272-1000-0023-28',2,'pc',Q(7705000,10,'정품'),None),('Packing','2272-1000-0023-16',4,'pc',Q(11500,10,'정품'),None),
     ('Indicator valve','2272-1000-0023-185',2,'pc',T('엔진메이커 견적 필요'),None),('EGR pH sensor CPS11D-7BY21 (new type)','EW-29-6549-0007-0',8,'pc',Q(1265000,10,'정품'),None)]
_rows=[]
for d,p,q,u,ov,rv in _me:
    s={'o':ov}
    if rv: s['r']=rv
    _rows.append(R(d,p,q,u,'',**s))
for d,p,q,u,ov,note in [('[중국 옵션] Oxygen sensor A','5672-0260-0001-248',20,'set',Q(354200,15,'정품'),''),('[중국 옵션] Oxygen sensor B','5672-0260-0001-320',20,'set',Q(354200,15,'정품'),''),
    ('[중국 옵션] Pressure transmitter B','5672-0260-0001-261',2,'set',Q(708400,15,'정품'),''),('[중국 옵션] Pressure transmitter A','5672-0260-0001-273',2,'set',Q(483000,15,'정품'),''),
    ('[중국 옵션] 4/3-way proportional valve','4272-2012-0002-369',2,'set',Q(5820000,120,'정품'),''),('[중국 옵션] Pressure transducer','4272-2012-0002-142',5,'pc',Q(1320200,60,'정품'),'')]:
    _rows.append(R(d,p,q,u,'옥슨 EXW CHINA 대안 — 소계 제외',opt=True,o=ov))
B.append(blk(A,'HANWHA MAN B&W','M/E 5G70ME-C10.5-GA (옥슨 IOB-AEL-26-1016)','비교금액은 RMS와 겹치는 Air filter 2품목 기준(옥슨 최저, RMS는 요소 90일) / 나머지는 옥슨만(일부 엔진메이커 견적 필요·중국 대안은 EXW CHINA) / 결제 3개월',_rows))
B.append(blk(A,'WAGO','M/E EGR system controller PFC200','S1 최저(2,082,300원·35일) / RMS 60일 / AFS €1,873.54(3~4주, EUR 1,550원 환산 시 가장 비쌈) / 옥슨은 엔진메이커 견적 필요',
 [R('WAGO controller for EGR system (PFC200, extreme version)','750-8216/040-00',1,'SET','S1: 2×Ethernet, RS-232/485, CAN, CANopen, PROFIBUS slave',o=T('견적 필요'),r=Q(2300000,60,'OEM'),s=Q(2082300,35),a=Q(eur=1873.54,lt=28))]))
B.append(blk(A,'ALFA LAVAL (FWG)','Fresh water generator AQUA – plate gaskets / ejector zinc anode','정품은 DINTEC 최저(3,450,000원, 15일) / RMS 3,717,500원 / 옥슨 475,000원은 중국산 대체품(EXW CHINA, 운송·통관 별도) / 아연 anode는 옥슨만 스케치 주면 제작 / DINTEC 최소 발주 60만원(미달 시 handling 10만원)',
 [R('Zinc anode for ejector pump CNL 66-65/160','6',20,'PCS','옥슨: 스케치 도면 주면 국내 제작 / RMS: 공급범위 아님 견적 불가',o=T('스케치 필요'),r=T('견적 불가'),d=T('추후 제시')),
  R('End plate, utility gasket','39007033-06',10,'PCS','',o=Q(19000,10,'대체(EQ)'),r=Q(148700,14),d=Q(138000,15)),
  R('End plate, start plate gasket','39007035-06',5,'PCS','',o=Q(19000,10,'대체(EQ)'),r=Q(148700,14),d=Q(138000,15)),
  R('Process plate gasket','39007034-06',10,'PCS','',o=Q(19000,10,'대체(EQ)'),r=Q(148700,14),d=Q(138000,15)),
  R('Handling & export packing charge','HC',1,'TIME','',o=Q(20000,10,'대체(EQ)'))]))
_bc=[('Diaphragm 50A – barrier secondary exhaust (BWDH 385)','25',232500,229900,230000),('Diaphragm disc 50A – barrier secondary exhaust','24',122400,121000,121000),
     ('Diaphragm 40A – barrier secondary supply (BWDP 434)','25 / 23',232500,193600,19400),('Diaphragm disc 40A – barrier secondary supply','24 / 22',122400,121000,121000),
     ('Diaphragm 80A – CG408/CG409 (BWDH 386)','25',232500,229900,230000),('Diaphragm disc 80A – CG408/CG409','24',122400,121000,121000)]
_r=[R(d,p,2,'PC','',o=Q(ou,30),s=Q(su,40),g=Q(gu,40)) for d,p,ou,su,gu in _bc]
addnote(_r[0],'S1·GMS: 1~4번은 오보급 방지를 위해 밸브 번호(CN103/CN203/CO303/CN403 등) 중 1개 본선 확인 필요'); addnote(_r[2],'GMS 19,400은 다른 사이즈(230,000) 대비 너무 낮아 194,000 오타 가능성')
B.append(blk(A,'BY CONTROL','Cargo PCV diaphragm (AEO-C-SP-26-V-0011)','GMS 최저(단 3번 단가 오타 의심 — 194,000이면 GMS 약 203만원) / 납기 옥슨 30일, S1·GMS 40일',_r))
_hi=[('Pusher complete','1301',18,187550,347700,46500,50,50,10),('O-ring','8402',18,1210,3500,2500,10,20,1),('O-ring','8404',36,1870,5300,4100,10,20,1),('O-ring','8403',9,1870,5300,2500,10,20,1),
     ('O-ring','8401',9,1210,3500,2500,10,20,1),('O-ring','8405',27,1870,5300,2500,10,20,1),('O-ring','8406',9,1540,5300,2500,10,20,1),('O-ring','8407',9,1540,5300,2500,10,20,1),
     ('Gasket','8801',27,770,3500,2500,10,20,40),('Gasket','8802',9,770,3500,2500,10,20,1)]
_r=[R(d,p,q,'PC','',s=Q(su,sl,'OEM'),g=Q(gu,gl,'대체(EQ)'),d=Q(du,dl)) for d,p,q,su,gu,du,sl,gl,dl in _hi]
addnote(_r[0],'DINTEC: Pusher complete(1301)는 N/A(MOQ 100) → Pusher body(1302) 44,000 + O-ring P34(8410) 2,500 = 46,500/세트로 환산, 구성 다름 / 재고 11개, 7개는 10일 / 9H35DF 기준')
B.append(blk(A,'HIMSEN','G/E HG2330 (H35DF) dual valve timing (AEO-E-SP-26-V-0017)','DINTEC 최저(정품, 대부분 재고) 단 Pusher complete 대안 / S1 OEM / GMS 대체품 / Pusher 납기 S1·GMS 50일',_r))
B.append(blk(A,'ALFA LAVAL (IGG)','Inert gas generator O2 analyzer panel – gas bottle','S1 330,000(30 영업일) vs GMS 340,000(3일) — 1만원 차이, 납기는 GMS가 훨씬 빠름',
 [R('Gas bottle (TAG 7050, 3.4L/6.5kg)','12',1,'EA','GMS: MSDS·용기 성적서 제공 / S1: 국문 성적서만 제공',s=Q(330000,30,'OEM'),g=Q(340000,3,'OEM'))]))
_sg=[('O-ring','323',3,3630,3300),('O-ring','116',3,5330,4900),('O-ring','117',3,22630,20600),('Main seal ring','118',3,302500,275000),('O-ring','107',3,118460,107700),('O-ring','142',3,20570,18700),
     ('O-ring','102',3,22630,20600),('O-ring (pilot valve)','129',20,6660,6100),('O-ring (pilot valve)','127',40,6660,6100),('O-ring (pilot valve)','126',40,4000,3700),('O-ring (pilot valve)','131',20,7990,7300),
     ('Valve seat','132',20,101160,92000),('Valve guide','125',2,186340,169400),('Drain nozzle','104',2,18640,17000),('O-ring – water chamber','708',10,5330,4900),('Packing – water chamber','711',5,4000,3700),
     ('Steel ball – vertical shaft','536',1,2670,2500),('Angular ball bearing – vertical shaft','532',2,53240,48400),('Collar – vertical shaft','538',1,41260,37600),('Cylindrical roller bearing – vertical shaft','529',2,134430,122300),
     ('Deep groove ball bearing – vertical shaft','511',2,99830,90800),('O-ring – vertical shaft','505',4,7990,7300),('O-ring – vertical shaft','517',2,4000,3700),('O-ring – vertical shaft','519',2,4000,3700),
     ('O-ring – vertical shaft','524',2,2670,2500),('Upper spring – vertical shaft (6EA=1SET)','508',1,327430,297700),('Oil seal – horizontal shaft','609',2,10650,9700),('Collar (2) – horizontal shaft','627',1,91840,83500),
     ('O-ring – horizontal shaft','610',2,11980,10900),('Deep groove ball bearing – horizontal shaft','602',4,21300,19400),('O-ring – horizontal shaft','624',2,7990,7300),('Oil seal – horizontal shaft','625',2,10650,9700),('Collar (1) – horizontal shaft','6170',1,91840,83500)]
_r=[R(d,p,q,'EA','',s=Q(su,14,'정품'),g=Q(gu,15,'정품')) for d,p,q,su,gu in _sg]
addnote(_r[25],'S1·GMS 모두 1SET(=6PC) 단위 공급 — 청구 수량 1이 1세트인지 확인')
B.append(blk(A,'SAMGONG','W.T.S purifier ONZ36+N37 (AEO-E-SP-26-V-0018)','GMS 최저(약 9%↓, 정품, 15일) / S1 14 영업일',_r))
B.append(blk(A,'SKF MARINE','Oily water separator E5310 – HycaSep long element','단가: 옥슨 230,000원/개(중국산 EQ, 15일, EXW CHINA) vs XINYUN USD 2,480/개(약 335만원, 정품, 18일, DDP CHINA) — XINYUN 단가가 옥슨의 약 15배라 확인 필요 / RMS 회신 대기',
 [R('HycaSep element (long filter) – 롱 엘리먼트 5PC (초도품 숏 10PC 수령)','245 (175912)',5,'PC','본선: 초도품으로 숏 엘리먼트(175913) 10pc가 와서 롱 엘리먼트 필요',o=Q(230000,15,'대체(EQ)'),x=Q(usd=2480,lt=18),r=T('회신 대기'))]))
B.append(blk(A,'WEIDMULLER','Generator ECS battery 24VDC/12Ah','옥슨만 견적 / 3일 / ES12-12 대체',
 [R('Generator ECS battery 24VDC/12Ah (BPS002117)','2789920000',4,'SET','옥슨: ES12-12 대체 제안',o=Q(40000,3,'미기재'))]))
B.append(blk(A,'HI BALLAST','BWTS rectifier PCB / IGBT / current sensors (AEO-C-SP-26-V-0013)','RMS만 일부 견적(전류센서 2종·IGBT) / PCB·IGBT 드라이버는 RMS 확인 중',
 [R('Rectifier PCB HIRS38-04','12',1,'PC','',r=T('확인 중')),R('IGBT driver unit HICK92-06','10',4,'PC','',r=T('확인 중')),
  R('Current sensor TM4A300-04DA15 (LOT 230102)','',3,'PC','',r=Q(33000,21)),R('Current sensor SMA100-04D15 (LOT 220930)','',3,'PC','',r=Q(24700,21)),R('IGBT FF200R 12KT4','5',2,'PC','RMS 납기 3 영업일',r=Q(191000,3))]))
B.append(blk(A,'HI BALLAST','BWTS hydraulic power pack (AEO-C-SP-26-V-0012)','DINTEC만 견적(5,590,000원, 정품, 55일, HIB NF-6500) / 다른 업체는 "현대마린솔루션 직구매 권유" 회신 — 직구매 가격 필요',
 [R("Hydraulic power pack for electro hyd. valve (FCV-1211/2211, N-EX, AVT1)",'10',1,'SET','다른 업체 회신: 현대마린솔루션에서 직구매 권유',d=Q(5590000,55))]))
B.append(blk(A,'KOBELCO','FG compressor lube oil pump GCC-R2T-93 (AEO-C-SP-26-V-0010)','옥슨만 견적 / EXW JAPAN(운송·통관 별도) / 30일',
 [R('Mechanical seal','520',1,'PCS','',o=Q(3100000,30)),R('O-ring','531',1,'PCS','',o=Q(70000,30)),R("Maker's handling & export packing charge",'HC',1,'TIME','',o=Q(100000,30))]))
B.append(blk(A,'JUNG-A MARINE','Wire rope 110M (availability check)','GMS만 견적 / 포장·운임 별도 / 7일',[R('Wire rope 110M','',1,'PC','포장·운임 별도',g=Q(770000,7))]))
# ---------- NELEUS ----------
_nd=[('Air suction valve','VAL1700080-00',3,2817040,3134000,20,15,1260000,473000),('Air filter element','FIL1200002-00',4,282440,296600,20,3,150000,39600),
     ('Oil filter element','FIL1300001-00',6,282440,296600,20,3,103000,79200),('Oil separator element','FIL1200008-00',6,936560,983400,20,3,900000,396000),
     ('Oil separator gasket','GAS100058-00',6,57040,63500,20,15,23000,4950),('Pressure sensor','SEN1100001-00',2,563040,591200,20,3,254000,198000),
     ('Temperature sensor','SEN1100002-01',2,203320,213500,20,3,160000,99000),('Thermostat V/V','VAL4500004-00',2,717600,798400,20,15,550000,None),
     ('3-way test valve','VAL1000002-00',2,78200,172000,20,15,138000,None),('Auto drain trap','VAL1900001-00',2,229080,254900,20,15,69000,None)]
_r=[]
for i,(d,p,q,hu,ou,hl,ol,ru,su) in enumerate(_nd):
    s={'h':Q(hu,hl),'o':Q(ou,ol),'r':Q(ru,15 if i==7 else 4)}
    s['s']=Q(su,None,'미기재') if su else T('N/A')
    _r.append(R(d,p,q,'PCS','S1: 규격(사양) 확인 필요' if i<4 else ('RMS: 데이터 동일 여부 확인 요청' if i in (0,7,8) else ''),**s))
B.append(blk(N,'DONGHWA PNEUTEC','GS & control air compressor NeX-55WB','RMS 최저(한일 대비 약 38%↓, 4일) / S1은 더 싸지만 납기·구분 미기재, 1~4번 규격 확인 필요 / 주의: 같은 P/N을 ONEIROI에서 RMS가 14~201% 더 비싸게 견적(12/08 ONEIROI 블록 참고) — 이 단가가 아직 유효한지 확인',_r))
B.append(blk(N,'BB BATTERY','UPS battery BB HR4.2-12FR 12V 4.5Ah','옥슨 약 2% 저렴 + 3일 / 위험물(해외탁송 불가)',[R('BB HR4.2-12FR 12V 4.5Ah','',8,'PCS','',o=Q(115000,3),h=Q(116820,10))]))
B.append(blk(N,'HF SCIENTIFIC','BWTS TRO analyzer – reagent kit total chlorine','S1 최저 3일 / RMS 3일 / 한일 5일',[R('Reagent kit – total chlorine (buffer 475ml, indicator 125ml×4, DPD×4)','9991',4,'KIT','',h=Q(849600,5),r=Q(795000,3),s=Q(759000,3))]))
B.append(blk(N,'SEANET / D&J WITH','CCTV system','카메라는 DINTEC 최저(2,700,000원, 50일) / 모터는 RMS 최저(1~2 영업일) / 모터 드라이버는 한일 N/A·DINTEC 추후 제시 → 비교 제외',
 [R('CCTV camera motor','BL3630L-06P+IG32 DC 12V 1/139',5,'PCS','한일: 모터+감속기 견적 / DINTEC: 모델명 재확인 요청',h=Q(100300,50),r=Q(80400,2),d=T('추후 제시')),
  R('CCTV camera motor driver','BLDC BL36301-12V PTZ PBC',5,'PCS','RMS: 모터만 단독 판매 안 됨(축 짧음) — 감속기 포함 구성 권장',h=T('N/A'),r=Q(41500,2),d=T('추후 제시')),
  R('SEANET camera (SFC-1002 complete, 단종 대체)','CTVS252521',1,'PCS','세팅용 카메라 넘버 필요',h=Q(4012000,50,'호환품'),r=Q(3450000,42),d=Q(2700000,50))]))
B.append(blk(N,'DANFOSS','Emission control pressure transmitter','RMS만 견적 / 90일',
 [R('MBS3350 0~10 bar','060G6529',2,'PCS','',r=Q(249000,90)),R('MBS3300 0~10 bar','060G6395',2,'PCS','',r=Q(180000,90))]))
B.append(blk(N,'NORGREN','M/E EGR air filter / service kit','단가 없음 — RMS 명판·상세 확인 필요',
 [R('Air filter F05G-2AN-AM3','5672-0260-0001 Part 57',6,'SET','',r=T('명판 확인 필요')),R('Service kit for air filter F05G 40mic','3653-28',40,'PCS','',r=T('명판 확인 필요'))]))
B.append(blk(N,'KEYSTONE (K-VALVE)','Butterfly valve lug type JIS 10K (SC/ALBC/SUS304/NBR, w/o actuator)','RMS 최저(INL보다 약 4%, KOSSCO보다 약 8% 저렴) / 납기 모두 9주 / KOSSCO만 DDP, RMS·INL은 EXW BUSAN / 모두 100% 선결제 / KOSSCO 견적서 RFQ#가 VEGABAR 83으로 잘못 표기',
 [R('Butterfly valve 350A (14") – DWG 002-000-027 Rev.5','FIG.2',1,'PCS','',r=Q(2290000,63),i=Q(2390000,63),k=Q(2480000,63)),
  R('Butterfly valve 550A (22") – DWG 002-000-016 Rev.7','FIG.2',1,'PCS','',r=Q(10200000,63),i=Q(10630000,63),k=Q(11070000,63)),
  R('Butterfly valve 600A (24") – DWG 002-000-016 Rev.7','FIG.2',1,'PCS','RMS 납기 9주(협의 가능)',r=Q(11700000,63),i=Q(12180000,63),k=Q(12680000,63))]))
# ---------- 선박 미확인 ----------
B.append(blk(U,'RMS 12/03 견적 (선박 미기재)','Limit switch / lifeboat compass / V-belt (QKPC03PC2612030055)','RMS만 견적 / 5~7 영업일 / 견적서에 선박 표기 없음("TBN") — 어느 선박 요청인지 확인 필요',
 [R('Limit switch up LX918-11L 316L','LX918-11L 316L',4,'PCS','',r=Q(64600,7)),
  R('Lifeboat compass with cover, CCS cert. 50mm (YUQIN YQ-50F) – "Compass, wheelmarked" 대체','101181',1,'EA','RMS: 대체품 제안',r=Q(96900,7,'대체품')),
  R('V-belt 380J-3 SIYANG SY000838 V13×1050','',2,'PCS','',r=Q(58000,7)),R('V-belt 380J-3 SIYANG SY000838 V13×1050','',1,'PCS','',r=Q(58000,7)),
  R('Handling cost','',1,'PCS','RMS 별도 청구',r=Q(280000,7))]))

# ======================================================================
# 12/09 보정: 1123 비교표 대조 결과 반영 (누락 복구, 명칭 통일)
# ======================================================================
b=find(M,'VEGA')
for r_ in b['rows']: r_['s']['r']=T('견적 불가')
b['note']+=' / RMS: 견적 불가(10/30)'
b=find(M,'GME')
b['rows']=[R('Shaft torque meter GT 2000 – transducer in rotor','Rotor transducer + service engineer calibration',1,'PCS','납기 30 영업일',r=Q(4300000,42)),
  R('Service engineer – initial calibration (basic daily rate)','',1,'DAY','',r=Q(1430000,None)),
  R('Service engineer – travel time / waiting','',1,'DAY','',r=Q(716000,None)),
  R('Travel expenses (airfare, ground transport)','',1,'LOT','실비 청구 (RMS 항공 등급 정책 확인)',r=T('실비')),
  R('Accommodation / hotel','',1,'LOT','실비 청구',r=T('실비'))]
for b_ in B:
    if b_['vessel']==O and b_['maker']=='STORE': b_['maker']='STORE (NONE)'
    if b_['vessel']==O and b_['maker']=='미제시 품목': b_['maker']='RMS·DINTEC 미제시 품목'

# ======================================================================
# 12/10 추가: S1 마린 ONEIROI 견적 3건 (S1M2612-088 / -089 / -090, 일자 2026-12-10)
# ======================================================================
b=find(O,'DONGHWA PNEUTEC','NeX-55WB')
for r_,(up,) in zip(b['rows'],[(43200,),(432000,),(5400,),(86400,),(132000,)]):
    r_['s']['s']=Q(up,7,'OEM')
addnote(b['rows'][0],'S1: OEM PART, 7영업일 / 1·2·4번은 표기 사이즈 기준')
b['note']='S1(OEM PART, 7영업일)이 RMS(정품, 21영업일)보다 훨씬 저렴 — 5개 합계 약 269만원 vs RMS 약 879만원 / S1은 \'정품\'이 아닌 OEM 표기이므로 동일 제품 여부 확인 필요 / 5번 H300E는 JEMACO / 본선 요청 11/27(Routine) 싱가포르 12월'
b=find(O,'DONGHWA PNEUTEC (MAIN AIR COMP. H-274)')
for r_,up in zip(b['rows'],[12000,15000]):
    r_['s']['s']=Q(up,3,'카피품(국산)')
addnote(b['rows'][0],'S1: IM PART(국산 제작품, 국내외 선사 실적 다수), 3영업일')
b['note']='S1(국산 IM PART, 3영업일)이 RMS(정품, 10영업일)보다 약 1/6~1/15 수준 — 정품이 아닌 국산 제작품이므로 사양 확인 필요 / 본선 요청 11/27(Routine) 싱가포르 12월'
b=find(O,'SAMKUN CENTURY (F.W. STERILIZER)')
b['rows'][0]['s']['s']=Q(252000,5,'OEM')
addnote(b['rows'][0],'S1: OEM PART(정품 공장 생산), 5영업일')
b['note']='RMS 253,000 vs S1 252,000 — 거의 동일(S1 1,000원 저렴) / 납기 둘 다 5영업일 / RMS는 인증서(CERT) 포함 / 본선 요청 11/27(Routine) 싱가포르 12월'

# ======================================================================
# 12/10 추가: 옥슨 ONEIROI 메인 에어컴프레서(H-274) 견적 IOB-ONR-26-1209 — 정품(GEN) / 비품(EQ) 2안
# ======================================================================
b=find(O,'DONGHWA PNEUTEC (MAIN AIR COMP. H-274)')
og=[73400,213400]; oe=[15000,20000]
opts=[]
for r_,g,e in zip(b['rows'],og,oe):
    r_['s']['o']=Q(g,3,'정품')
    opts.append(dict(desc='[옵션] '+r_['desc']+' – 비품(EQ, 동등품)',pn=r_['pn'],qty=r_['qty'],unit=r_['unit'],
        note='옥슨 비품(EQUIVALENT) 제안 — S1 국산 제작품(IM PART)과 같은 급이므로 위 S1 단가와 비교',opt=True,force=False,s=dict(o=Q(e,3,'동등품(EQ)'))))
b['rows']+=opts
b['note']='정품: 옥슨 73,400·213,400원 vs RMS 77,500·225,000원 — 옥슨이 약 5% 저렴, 납기 3일(RMS 10일) / S1은 국산 제작품(IM PART) 12,000·15,000원으로 정품이 아님 — 같은 급인 옥슨 비품(EQ) 15,000·20,000원(옵션 행)과 비교 / 옥슨 결제 납품 후 3개월, 견적 유효 20일 / 본선 요청 11/27(Routine) 싱가포르 12월'

# ======================================================================
# 12/10 추가: 옥슨 ONEIROI 서비스/컨트롤 에어컴프레서(NeX-55WB) 견적 IOB-ONR-26-1209(AIR COMP) — 정품 / 비품 2안
# ======================================================================
b=find(O,'DONGHWA PNEUTEC','NeX-55WB')
og=[(299300,3),(992200,3),(64200,15),(299300,3),(189800,10)]
for r_,(g,l) in zip(b['rows'],og): r_['s']['o']=Q(g,l,'정품')
addnote(b['rows'][4],'옥슨: 정품만 가능(JEMACO H2526)')
eq=[('Air filter element',  'FIL1200002-00',4,Q(30000,10,'동등품(EQ)')),
    ('Oil separator element','FIL1200008-00',4,Q(430000,10,'동등품(EQ)')),
    ('Oil separator gasket', 'GAS100058-00', 8,T('2번 포함')),
    ('Oil filter',           'FIL1300001-00',4,Q(68000,10,'동등품(EQ)'))]
b['rows']+=[dict(desc='[옵션] '+d+' – 비품(EQ, 동등품)',pn=p,qty=q,unit='PCS',note='옥슨 비품(EQUIVALENT) 제안 — 정품이 아니므로 정품 행과 별도',opt=True,force=False,s=dict(o=o)) for d,p,q,o in eq]
b['note']='정품(5개 합계): 옥슨 7,446,200원 vs RMS 8,787,800원(약 15% 저렴), 납기 옥슨 3~15일 / RMS 21일 / S1은 OEM PART 2,685,600원(7영업일)으로 가장 저렴하나 \'정품\'이 아님 — 동일 제품 여부 확인 필요 / 옥슨 비품(EQ) 옵션 2,112,000원(10일, 가스켓은 오일 세퍼레이터 엘리먼트 가격에 포함), 5번 H300E(JEMACO)는 정품만 가능 / 옥슨 결제 납품 후 1개월, 견적 유효 20일 / 본선 요청 11/27(Routine) 싱가포르 12월'

# ======================================================================
# 12/10 추가: 옥슨 ONEIROI F.W. 살균기 은탄소 필터 IOB-ONR-26-1209(STERILIZER)
# ======================================================================
b=find(O,'SAMKUN CENTURY (F.W. STERILIZER)')
b['rows'][0]['s']['o']=Q(437000,5,'정품')
addnote(b['rows'][0],'옥슨: 정품(GEN), 인증서 포함, 5일 / 결제 납품 후 1개월, 유효 20일')
b['note']='S1 252,000 ≈ RMS 253,000(정품·인증서 포함)  <  옥슨 437,000원(정품·인증서 포함, 약 73% 높음) / 납기 3곳 모두 5일 / S1은 OEM(정품 공장 생산), 인증서 언급 없음 / RMS 견적 유효 10일(11/30 기준 12/10 만료) → 재확인 필요 / 본선 요청 11/27(Routine) 싱가포르 12월'
