import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter as L
wb=openpyxl.Workbook()
P=wb.active; P.title='Parametros'
hdr=['ID','Nome','Grupo','Base','Mín','Máx','Passo','Unidade','Tipo','Fonte / justificação','Conceito','Papel']
P.append(hdr)
rows=[
 ['INV','Investimento em equipamento','Investimento',100000,60000,160000,1000,'€','CONTROLÁVEL','Enunciado do caso','HO III, slide 27',''],
 ['V1','Vendas no ano 1','Mercado',80000,40000,120000,1000,'€','MERCADO','Enunciado do caso','HO III, slide 27',''],
 ['V2','Vendas a partir do ano 2','Mercado',100000,50000,140000,1000,'€','MERCADO','Enunciado do caso','HO III, slide 27',''],
 ['CV','Custos variáveis (% das vendas)','Custos',0.30,0.15,0.55,0.01,'%','CONTROLÁVEL','Enunciado do caso','HO III, slide 27',''],
 ['CF','Custos fixos anuais','Custos',20000,10000,40000,500,'€','CONTROLÁVEL','Enunciado do caso','HO III, slide 27',''],
 ['VIDA','Vida fiscal do equipamento','Investimento',5,3,8,1,'anos','ANALISTA','Depreciação linear','HO III, slide 27',''],
 ['VRV','Venda do equipamento no fim','Horizonte e valor final',10000,0,30000,500,'€','MERCADO','Enunciado do caso','HO III, slide 15',''],
 ['T','Taxa de IRC','Fiscal',0.21,0.17,0.25,0.01,'%','MERCADO','Enunciado do caso','HO III, slide 10',''],
 ['NFMP','NFM em % das vendas','Custos',0.10,0.0,0.25,0.01,'%','CONTROLÁVEL','Enunciado do caso','HO III, slide 14',''],
 ['R','Taxa de atualização','Avaliação',0.10,0.05,0.20,0.005,'%','MERCADO','Enunciado do caso','HO III, slide 20',''],
 ['N','Horizonte (anos de exploração)','Horizonte e valor final',5,3,10,1,'anos','ANALISTA','Vida útil do equipamento','HO III, slide 3','horizonte'],
 ['VRM','Valor final','Horizonte e valor final',1,1,2,1,'1=Venda do equipamento; 2=Perpetuidade','ANALISTA','Duas abordagens para comparar','HO III, slides 15 a 17','opcoes'],
 ['G','Crescimento na perpetuidade','Horizonte e valor final',0.0,0.0,0.03,0.005,'%','MERCADO','Só conta com perpetuidade','HO III, slide 17',''],
]
for r in rows: P.append(r)
ref={r[0]:f"Parametros!$D${i+2}" for i,r in enumerate(rows)}
for c in range(1,13): P.cell(1,c).font=Font(bold=True)
for i in range(2,len(rows)+2): P.cell(i,4).fill=PatternFill('solid',fgColor='FFF2CC')
M=wb.create_sheet('Modelo')
cols=11
M.cell(1,1,'Ano')
for t in range(cols): M.cell(1,t+2,t)
labels=['Ativo (1 se 1 ≤ t ≤ N)','Vendas','Custos variáveis','Custos fixos','EBITDA','Depreciações','EBIT','IRC sobre o EBIT','Cash-flow de exploração','Investimento','NFM','Investimento em NFM','Recuperação das NFM','Valor final','Cash-flow do projeto','Fator de atualização','Cash-flow atualizado','Acumulado atualizado','Acumulado simples','Cash-flow sem o investimento em capital fixo (atualizado)','Investimento em capital fixo (atualizado)']
for i,l in enumerate(labels): M.cell(i+2,1,l)
R=ref
for t in range(cols):
  c=L(t+2); p=L(t+1) if t>0 else None
  f={}
  f[2]=f"=IF(AND({c}$1>=1,{c}$1<={R['N']}),1,0)"
  f[3]=f"=IF({c}$1=1,{R['V1']},{R['V2']})*{c}2"
  f[4]=f"=-{R['CV']}*{c}3"
  f[5]=f"=-{R['CF']}*{c}2"
  f[6]=f"={c}3+{c}4+{c}5"
  f[7]=f"=-IF(AND({c}$1>=1,{c}$1<=MIN({R['VIDA']},{R['N']})),{R['INV']}/{R['VIDA']},0)"
  f[8]=f"={c}6+{c}7"
  f[9]=f"=-{R['T']}*{c}8"
  f[10]=f"={c}8+{c}9-{c}7"
  f[11]=f"=IF({c}$1=0,-{R['INV']},0)"
  f[12]=f"={R['NFMP']}*{c}3"
  f[13]=f"=-{c}12" if t==0 else f"=IF({c}$1<={R['N']},-({c}12-{p}12),0)"
  f[14]=f"=IF(AND({c}$1={R['N']},{R['VRM']}=1),{c}12,0)"
  f[15]=(f"=IF({c}$1={R['N']},IF({R['VRM']}=1,{R['VRV']}-({R['VRV']}-MAX(0,{R['INV']}-{R['INV']}/{R['VIDA']}*MIN({R['VIDA']},{R['N']})))*{R['T']},"
         f"{c}8*(1-{R['T']})*(1+{R['G']})/({R['R']}-{R['G']})),0)")
  f[16]=f"={c}10+{c}11+{c}13+{c}14+{c}15"
  f[17]=f"=1/(1+{R['R']})^{c}$1"
  f[18]=f"={c}16*{c}17"
  f[19]=f"={c}18" if t==0 else f"={p}19+{c}18"
  f[20]=f"={c}16" if t==0 else f"={p}20+{c}16"
  f[21]=f"=({c}16-{c}11)*{c}17"
  f[22]=f"={c}11*{c}17"
  for r,v in f.items(): M[f"{c}{r}"]=v
M.column_dimensions['A'].width=38
S=wb.create_sheet('Resultados')
S.append(['ID','Nome','Valor','Formato','Papel'])
last=L(cols+1)
cnt=f'COUNTIF(Modelo!B19:{last}19,"<0")'
S.append(['VAL','VAL',f'=SUM(Modelo!B18:{last}18)','eur','principal'])
S.append(['TIR','TIR',f'=IRR(Modelo!B16:{last}16)','pct','tir'])
S.append(['TAXA','Taxa de atualização',f"={R['R']}",'pct','taxa'])
S.append(['PRIA','Recuperação atualizada',f'=IF({cnt}>={R["N"]}+1,"não recupera",({cnt}-1)+ABS(INDEX(Modelo!B19:{last}19,{cnt}))/INDEX(Modelo!B18:{last}18,{cnt}+1))','anos','kpi'])
S.append(['IRP','IRP',f'=SUM(Modelo!B21:{last}21)/-SUM(Modelo!B22:{last}22)','num','kpi'])
S.append(['REC','Recupera o investimento dentro da vida do equipamento',f'=AND(ISNUMBER(C5),C5<={R["VIDA"]})','bool','restricao'])
for c in range(1,6): S.cell(1,c).font=Font(bold=True)
C=wb.create_sheet('Cenarios')
C.append(['ID','Pessimista','Base','Otimista'])
C.append(['Descrição','Procura fraca e custos altos','Valores do enunciado','Procura forte'])
C.append(['V1',60000,80000,95000]); C.append(['V2',80000,100000,115000]); C.append(['CV',0.35,0.30,0.28]); C.append(['CF',23000,20000,19000])
C.append(['Probabilidade',0.25,0.5,0.25])
Z=wb.create_sheet('Series')
Z.cell(1,1,'Série')
for t in range(cols): Z.cell(1,t+2,f'=Modelo!{L(t+2)}1')
Z.cell(2,1,'Cash-flow do projeto'); Z.cell(3,1,'Acumulado atualizado')
for t in range(cols): Z.cell(2,t+2,f'=Modelo!{L(t+2)}16'); Z.cell(3,t+2,f'=Modelo!{L(t+2)}19')
wb.save('lavandaria_src.xlsx')
