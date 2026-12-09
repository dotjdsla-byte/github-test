# 동일 기기라도 업체가 제안한 구성(모델·세트 구성·규격)이 다른 견적은 같은 행에서 비교하지 않고 별도 행으로 분리한다.
import copy
def _T(t): return dict(up=None, lt=None, org=None, text=t)
# (vessel, maker, equip 일부, 행 인덱스, 옮길 업체 키, 새 행 품명, Part No., 수량, 단위, 비고, 원래 행에 남길 문구{업체:text})
RULES=[
 ('MELICERTES','WAGO','SD card',0,['a'],'[구성 상이] SD card 758-879/000-000 (1GB industrial grade)','758-879/000-000',3,'PCS','AFS 제안 — 요청 P/N은 000-001(2GB SLC-NAND) / 요청 수량은 최근 1개',{}),
 ('MELICERTES','HI AIR KOREA','AC package',0,['r'],'[구성 상이] BLDC motor + front driver + hall sensor 세트 (1 SET)','HDR004F100',5,'SET','RMS 제안(세트 가격) — DINTEC은 드라이버 단품',{}),
 ('MELICERTES','MRC','Telephone',0,['r'],'[구성 상이] 전화기 ASSY (호환품)','LVD-115D',2,'PCS','RMS 제안 — IP·ID·PW 확인 필요 / 한일은 핸드셋 단품',{}),
 ('AEOLUS','EATON UPS','Custody',0,['o'],'[구성 상이] ES9-12 12V 9Ah ×8 대체 배터리 (비정품)','ES9-12',1,'SET','옥슨 제안 — 한일·S1은 EATON 정품 744-A4313(9SX3000IM 교체용)',{}),
 ('AEOLUS','HIMSEN','G/E HG2330',0,['d'],'[구성 상이] Pusher body (1302) + O-ring P34 (8410) 대안 구성','HG2330-1302 + 8410',18,'SET','DINTEC 제안 — Pusher complete(1301)는 N/A(MOQ 100), 재고 11개·7개는 10일 / 9H35DF 기준',{'d':'N/A (MOQ 100)'}),
 ('ONEIROI','PARKER / ATOS','Ballast',3,['o','d'],'[구성 상이] ATOS 신형 DHWL-8-0751/2 (구형 DHW-0751/2 단종)','DHWL-8-0751/2',3,'PCS','옥슨·DINTEC 제안 신형 대체 모델 — 한일은 요청 모델(구형) 견적',{}),
 ('ONEIROI','PARKER / ATOS','Ballast',2,['o','d'],'[구성 상이] ATOS 신형 DHWL-8-0713H (구형 DHW-0713P 단종)','DHWL-8-0713H',3,'PCS','옥슨·DINTEC 제안 신형 대체 모델 — 한일은 요청 모델(구형) 견적',{}),
 ('ONEIROI','PARKER / ATOS','Ballast',1,['r','d'],'[구성 상이] PARKER 신형 D1VW020DNJW (구형 D1VW20DNJWF 단종)','D1VW020DNJW / D1VW20DNJW-91',3,'PCS','RMS·DINTEC 제안 신형 대체 모델 — 옥슨·한일은 요청 모델 견적',{}),
 ('ONEIROI','PARKER / ATOS','Ballast',0,['r','d'],'[구성 상이] PARKER 신형 D1VW004CNJW (구형 D1VW4CNJWF 단종)','D1VW004CNJW / D1VW4CNJW-91',3,'PCS','RMS·DINTEC 제안 신형 대체 모델 — 옥슨·한일은 요청 모델 견적',{}),
 ('NELEUS','SEANET / D&J WITH','CCTV',2,['d'],'[구성 상이] SEANET 카메라 (SEANET 원산, 모델 미기재)','CTVS252521',1,'PCS','DINTEC 제안 — 한일(호환품)·RMS(SFC-1002 complete)와 같은 모델인지 확인 필요 / 세팅용 카메라 넘버 필요',{}),
 ('NELEUS','SEANET / D&J WITH','CCTV',0,['h'],'[구성 상이] 모터 + 감속기 (BL3640A-12V + IG32 1/139)','BL3640A-12V+IG32 1/139',5,'PCS','한일 제안(모터+감속기) — RMS는 모터 단독(축이 짧아 감속기 포함 구성 권장)',{}),
]
def apply(B):
    done=0
    for vessel,maker,eq,idx,keys,desc,pn,qty,unit,note,leave in RULES:   # RULES는 행 인덱스 내림차순 정렬로 기술
        for b in B:
            if b['vessel']==vessel and b['maker']==maker and eq in b['equip']:
                row=b['rows'][idx]
                move={k:row['s'].pop(k) for k in keys if k in row['s']}
                if not move: continue
                for k,t in leave.items(): row['s'][k]=_T(t)
                new=dict(desc=desc,pn=pn,qty=qty,unit=unit,note=note,opt=False,force=False,s=move)
                b['rows'].insert(idx+1,new); done+=1
    return done
