#!/usr/bin/env python3
"""17/12: 6 cards novos (EPM-1380 a 1385), temas das provas R3 Especialidades Cirúrgicas EPM (treino, não caiu no Acesso Direto).
Uso: python3 n1712.py <planilha.xlsx>  (salva por cima). Imagens: Midias/P_138*, R_138*."""
import sys, openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink

ORIGEM = 'Imagem real (Wikimedia Commons) — tema das provas R3 Cirurgia EPM'
C = [
 dict(ID='EPM-1380', area='Cirurgia', tema='Cirurgia torácica', sub='Deformidades da parede torácica',
  p='❗️ Adolescente com o tórax "afundado", sem queixas. Qual a deformidade e como se mede a gravidade?',
  r='Pectus escavado — gravidade pelo índice de Haller na TC (> 3,25 = grave)',
  pista='Esterno deprimido em relação às costelas, na foto e na TC',
  sm='Deformidade mais comum da parede torácica; mais em meninos, piora no estirão. Associações: Marfan, Ehlers-Danlos.\nÍndice de Haller = maior diâmetro transverso interno ÷ menor distância esterno–coluna; normal ≈ 2,5; > 3,25 = grave.\nCirurgia não é obrigatória: indicar se grave com sintomas (dispneia ao esforço, compressão cardíaca) ou repercussão estética e psicológica importante. Técnicas: Nuss (barra metálica retroesternal guiada por videotoracoscopia, a mais usada) ou Ravitch (ressecção das cartilagens). Leve: observação, fisioterapia, ventosa (vacuum bell).\nPar: pectus carinatum (esterno projetado) → órtese compressiva.',
  fonte='Wikimedia Commons: "Pectus excavatum" (Gzzz, CC BY-SA 4.0) e "Pectus excavatum CT" (Stepshep, CC BY-SA 3.0)',
  obs='Tipo: Tangencial · Não caiu no Acesso Direto; tema das provas R3 Especialidades Cirúrgicas 2024 Q39 e 2025 Q35 (treino) · 17/12: card novo; frente = foto + TC lado a lado (texto do tomógrafo recortado)',
  frente='P_1380_pectus.jpg', verso=None),
 dict(ID='EPM-1381', area='Cirurgia', tema='Cirurgia torácica', sub='Nódulo pulmonar',
  p='❗️ Homem de 78 anos com nódulo pulmonar assintomático, estável há anos. TC e RX. Qual o diagnóstico mais provável?',
  r='Hamartoma pulmonar — nódulo liso com calcificação em "pipoca"',
  pista='Nódulo bem delimitado com calcificação grosseira; no verso, gordura dentro do nódulo',
  sm='Tumor benigno mais comum do pulmão (cartilagem, gordura, músculo liso); periférico, < 4 cm, cresce devagar.\nTC: gordura no nódulo (densidade negativa) e/ou calcificação em pipoca = praticamente diagnóstico.\nConduta: típico e assintomático → seguimento; dúvida, crescimento ou forma endobrônquica com sintomas → ressecção (enucleação ou segmentectomia).\nCalcificação benigna: difusa, central, laminada, em pipoca. Suspeito: espiculado, calcificação excêntrica ou pontilhada, crescimento → PET-TC ou biópsia.\nDiferencial: granuloma calcificado (tuberculose, histoplasmose).',
  fonte='Wikimedia Commons: "Hamartom der Lunge 78M - CT axial und CR" (Hellerhoff, CC BY-SA 4.0); verso "CT of a fat containing hamartoma" (Snoeckx et al., CC BY 4.0)',
  obs='Tipo: Tangencial · Não caiu no Acesso Direto; tema das provas R3 Especialidades Cirúrgicas 2025 Q41 e 2026 Q24 (treino) · 17/12: card novo',
  frente='P_1381_hamartoma.jpg', verso='R_1381_hamartoma_gordura.jpg'),
 dict(ID='EPM-1382', area='Cirurgia', tema='Cirurgia pediátrica', sub='Hérnia diafragmática',
  p='⚠️ Paciente assintomático com achado no RX de tórax. Qual o diagnóstico?',
  r='Hérnia de Morgagni — hérnia diafragmática anterior direita (alças no ângulo cardiofrênico)',
  pista='Opacidade no ângulo cardiofrênico direito com gás de alças dentro',
  sm='Defeito retroesternal anterior (forame de Morgagni), quase sempre à direita; conteúdo: omento, cólon transverso, estômago. Achado em criança maior ou adulto; pode dar sintomas digestivos ou respiratórios e encarcerar.\nDiagnóstico: RX em perfil (massa anterior) e TC. Tratamento: correção cirúrgica mesmo sem sintomas (risco de encarceramento), de preferência por videolaparoscopia.\nPar: Bochdalek = posterolateral esquerda, no recém-nascido, com hipoplasia pulmonar, abdome escavado e desconforto ao nascer.\nDiferencial sem gás: coxim gorduroso pericárdico, cisto pericárdico.',
  fonte='Wikimedia Commons: "Hernia de Morgani" (Joseaperez, CC BY 2.5)',
  obs='Tipo: Angular · Par da hérnia de Bochdalek (Multimídia 2023 Q8); Morgagni na prova R3 Especialidades Cirúrgicas 2026 Q3 (treino) · 17/12: card novo',
  frente='P_1382_morgagni.jpg', verso=None),
 dict(ID='EPM-1383', area='Pediatria', tema='Pneumologia pediátrica', sub='Malformações pulmonares',
  p='⚠️ Recém-nascido com desconforto respiratório. RX de tórax. Qual o diagnóstico?',
  r='Malformação adenomatoide cística (malformação congênita das vias aéreas pulmonares) — múltiplos cistos aéreos no pulmão esquerdo, com desvio do mediastino',
  pista='Vários cistos aéreos de tamanhos diferentes em um hemitórax, mediastino desviado; gás abdominal normal',
  sm='Malformação da via aérea terminal, em geral de um lobo; costuma ser vista no US pré-natal. Irrigação pela artéria pulmonar (≠ sequestro: artéria sistêmica, da aorta).\nQuadro: desconforto neonatal por efeito de massa ou, mais tarde, pneumonias de repetição no mesmo lugar (verso: TC com cisto e nível líquido).\nTratamento: lobectomia — sintomático logo; assintomático eletiva (risco de infecção e de malignização).\nDiferenciais: hérnia diafragmática (alças e sonda gástrica no tórax, abdome escavado), enfisema lobar congênito (lobo hiperinsuflado sem cistos), sequestro.',
  fonte='Wikimedia Commons: "Zystisch adenomatoide Malformation bei Neugeborenem" (Hellerhoff, CC BY-SA 3.0); verso "Computerized tomography of the chest of a patient with CCAM" (Morelli et al., CC BY 2.0)',
  obs='Tipo: Angular · Enfisema lobar congênito caiu (Multimídia 2021 Q37); malformação adenomatoide na prova R3 Especialidades Cirúrgicas 2024 Q38 (treino) · 17/12: card novo',
  frente='P_1383_MAC_RN.jpg', verso='R_1383_MAC_TC.jpg'),
 dict(ID='EPM-1384', area='Cirurgia', tema='Cirurgia torácica', sub='Estenose de traqueia',
  p='❗️ Adulto com dispneia progressiva e estridor inspiratório meses depois de intubação prolongada. Laringotraqueoscopia. Diagnóstico e tratamento definitivo?',
  r='Estenose laringotraqueal (subglótica) pós-intubação — ressecção do segmento com anastomose (traqueoplastia)',
  pista='Abaixo das cordas vocais, a luz da via aérea virou um orifício por cicatriz circunferencial',
  sm='Causa: isquemia da mucosa pelo balonete ou pelo tubo (pressão do cuff > 30 cmH₂O, intubação prolongada, tubo grosso) → cicatriz circunferencial; também no estoma da traqueostomia.\nClínica: dispneia e estridor que pioram ao esforço, semanas a meses depois da extubação; confundida com asma (não melhora com broncodilatador).\nDiagnóstico: broncoscopia (padrão-ouro) + TC. Classificação de Myer-Cotton: I ≤ 50% · II 51–70% · III 71–99% · IV sem luz.\nConduta: curta ou membranosa → dilatação broncoscópica ± laser (pode recidivar); complexa ou recidivante → ressecção com anastomose término-terminal. Urgência: traqueostomia abaixo da estenose.\nPrevenção: cuff 20–30 cmH₂O.',
  fonte='Wikimedia Commons: "Subglottic stenosis 02" (Essam A Eid, CC BY 2.0; estenose subglótica Myer-Cotton III)',
  obs='Tipo: Tangencial · Não caiu no Acesso Direto; tema das provas R3 Especialidades Cirúrgicas 2024 Q42–43 e 2026 Q22 (treino) · 17/12: card novo; a foto original não informa a causa (cenário clínico do card)',
  frente='P_1384_estenose_subglotica.jpg', verso=None),
 dict(ID='EPM-1385', area='Cirurgia', tema='Aparelho digestivo', sub='Nódulos hepáticos',
  p='❗️ TC de abdome com contraste (fase arterial à esquerda, portal à direita). Qual o diagnóstico mais provável em 1 (cirrótico) e em 2?',
  r='1 Carcinoma hepatocelular — realce arterial e lavagem (washout) na fase portal · 2 Colangiocarcinoma intra-hepático — lesão hipodensa que não lava, com realce periférico e tardio',
  pista='1: lesão heterogênea que brilha no arterial e escurece no portal · 2: lesões hipodensas, sem brilho arterial',
  sm='Carcinoma hepatocelular: no cirrótico (ou hepatite B crônica), o diagnóstico pode ser só por imagem — TC ou RM trifásica com realce arterial + washout, nódulo ≥ 1 cm (LI-RADS 5), sem biópsia; alfafetoproteína alta ajuda. Rastreio no cirrótico: US ± alfafetoproteína a cada 6 meses. Tratamento pelo BCLC: ressecção, transplante (Milão: 1 nódulo ≤ 5 cm ou até 3 ≤ 3 cm), ablação, quimioembolização, terapia sistêmica.\nColangiocarcinoma intra-hepático: massa hipodensa com realce periférico e progressivo (fibrose), retração da cápsula e dilatação biliar a montante; CA 19-9 alto; fatores: colangite esclerosante primária, litíase intra-hepática. Peri-hilar (Klatskin): icterícia obstrutiva, classificação de Bismuth-Corlette. Tratamento: ressecção com margem livre.\nDiferencial: hemangioma (realce periférico nodular, centrípeto, sem washout), metástase.',
  fonte='Wikimedia Commons: "Arterial and portal venous phase CT of cirrhosis and hepatocellular carcinoma" e "... of cholangiocarcinoma" (Guite, Hinshaw e Lee, CC BY 3.0)',
  obs='Tipo: Tangencial · Não caiu no Acesso Direto; provas R3 Especialidades Cirúrgicas: carcinoma hepatocelular 2025 Q1 e 2026 Q48, colangiocarcinoma 2024 Q17 e 2025 Q2 (treino) · 17/12: card novo; setas da imagem 2 apagadas; imagens numeradas',
  frente='P_1385_CHC_x_colangio.jpg', verso=None),
]

xl = sys.argv[1]
wb = openpyxl.load_workbook(xl)
ws = wb['Cartões']
H = [c.value for c in ws[1]]; I = {h: i + 1 for i, h in enumerate(H)}
have = {ws.cell(r, 1).value for r in range(2, ws.max_row + 1)}
def put(r, h, v, link=False):
    c = ws.cell(r, I[h]); c.value = v
    if link and v: c.hyperlink = 'Midias/' + v
for d in C:
    if d['ID'] in have: print('já existe', d['ID']); continue
    r = ws.max_row + 1
    put(r, 'ID', d['ID']); put(r, 'Origem', ORIGEM); put(r, 'Status de revisão', 'Novo — conferir')
    put(r, 'Área', d['area']); put(r, 'Tema', d['tema']); put(r, 'Subtema', d['sub'])
    put(r, 'Pergunta revisada', d['p']); put(r, 'Resposta revisada', d['r'])
    put(r, 'Pista visual', d['pista']); put(r, 'Saiba mais', d['sm']); put(r, 'Fonte', d['fonte'])
    put(r, 'Observações', d['obs']); put(r, 'ID original (nota principal)', d['ID'])
    put(r, 'Imagem frente (sem legenda / ajustada)', d['frente'], True)
    put(r, 'Imagem resposta (verso)', d['verso'], True)
    print('ok', d['ID'], r)
wb.save(xl)
