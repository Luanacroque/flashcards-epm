import openpyxl, hashlib, sys
wb=openpyxl.load_workbook(sys.argv[1]); ws=wb['Cartões']
h=[c.value for c in ws[1]]; col={k:i for i,k in enumerate(h)}
K=['Status de revisão','Pergunta revisada','Resposta revisada','Saiba mais','Pista visual','Imagens adicionais','Imagem frente (sem legenda / ajustada)','Imagem resposta (verso)']
ids=sys.argv[2].split(',')
for r in ws.iter_rows(min_row=2):
    if r[0].value in ids:
        s='\x1f'.join(str(r[col[k]].value or '') for k in K)
        print(r[0].value, hashlib.md5(s.encode()).hexdigest()[:8])
