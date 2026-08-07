import os
import sys
import datetime
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import docx
from docx import Document
from docx.shared import Pt

# Ensure stdout uses UTF-8
sys.stdout.reconfigure(encoding='utf-8')

# 1. Calendário e Feriados de 2026 (Mon-Thu)
start_date = datetime.date(2026, 8, 3)
end_date = datetime.date(2026, 12, 18)

holidays = {
    datetime.date(2026, 9, 7),     # Independência
    datetime.date(2026, 10, 12),    # Padroeira
    datetime.date(2026, 10, 15),    # Dia do Professor
    datetime.date(2026, 10, 16),    # Recesso (Sexta)
    datetime.date(2026, 11, 2),     # Finados
    datetime.date(2026, 11, 20),    # Consciência Negra
}

# Simular a concorrência
current = start_date
uc1_dates = []
uc2_dates = []

while current <= end_date:
    if current not in holidays and current.weekday() in [0, 1, 2, 3]:
        # Seg/Ter para UC1 até dar 27 dias
        if len(uc1_dates) < 27 and current.weekday() in [0, 1]:
            uc1_dates.append(current)
        else:
            # Seg/Ter (pós-UC1) e Qua/Qui para UC2 até dar 40 dias
            if len(uc2_dates) < 40:
                uc2_dates.append(current)
    current += datetime.timedelta(days=1)

print(f"UC1 dias gerados: {len(uc1_dates)}")
print(f"UC2 dias gerados: {len(uc2_dates)}")

month_map = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"
}

def safe_set_value(ws, r, c, val):
    cell = ws.cell(row=r, column=c)
    if cell.__class__.__name__ == 'MergedCell':
        return
    cell.value = val

# A. GERAÇÃO DOS CRONOGRAMAS EXCEL
def generate_excel(template_path, output_path, uc_name, dates, topics):
    wb = load_workbook(template_path)
    ws = wb.active
    ws.title = "Cronograma - UC"
    
    # Cabeçalho
    safe_set_value(ws, 3, 20, "Torneiro Mecânico")
    safe_set_value(ws, 5, 2, "Unidade curricular: ")
    safe_set_value(ws, 5, 3, uc_name)
    safe_set_value(ws, 5, 17, "2º Semestre / 2026")
    safe_set_value(ws, 5, 35, dates[0])
    safe_set_value(ws, 5, 46, dates[-1])
    safe_set_value(ws, 5, 34, "Início Previsto:")
    safe_set_value(ws, 5, 45, "Término Previsto:")
    
    # Limpar Column B, C e D
    for r in range(13, 46):
        safe_set_value(ws, r, 2, None)
        safe_set_value(ws, r, 3, None)
        safe_set_value(ws, r, 4, None)
        
    # Preencher tópicos nas linhas 13, 16, 19...
    for idx, desc in enumerate(topics):
        row_idx = 13 + idx * 3
        safe_set_value(ws, row_idx, 2, desc)
        safe_set_value(ws, row_idx, 4, f"=SUM(E{row_idx}:BT{row_idx})")
        
    safe_set_value(ws, 46, 4, "=SUM(D13:D45)")
    
    # Preencher grade de datas e horas
    num_classes = len(dates)
    prev_month = None
    for idx, dt in enumerate(dates):
        col_idx = 5 + idx
        col_letter = get_column_letter(col_idx)
        
        # Mês e Data
        m_name = month_map[dt.month]
        if m_name != prev_month:
            safe_set_value(ws, 7, col_idx, m_name)
            prev_month = m_name
        else:
            safe_set_value(ws, 7, col_idx, None)
            
        safe_set_value(ws, 8, col_idx, dt)
        safe_set_value(ws, 9, col_idx, f"=SUM({col_letter}13:{col_letter}45)")
        
        # Distribuir carga de 3h diária para o tópico correspondente
        topic_idx = min(9, int(idx * 10 / num_classes))
        target_row = 13 + topic_idx * 3
        safe_set_value(ws, target_row, col_idx, 3.0)
        
    # Limpar excedente
    for idx in range(num_classes, 92):
        col_idx = 5 + idx
        safe_set_value(ws, 7, col_idx, None)
        safe_set_value(ws, 8, col_idx, None)
        safe_set_value(ws, 9, col_idx, None)
        for r in range(10, 46):
            safe_set_value(ws, r, col_idx, None)
            
    wb.save(output_path)
    print(f"Excel salvo: {output_path}")

# B. GERAÇÃO DOS PLANOS DE ENSINO WORD
def remove_row(table, row):
    tbl = table._tbl
    tbl.remove(row._tr)

def set_cell_paragraphs(cell, text_lines, bold=False, italic=False, size_pt=10, font_name="Arial"):
    p0 = cell.paragraphs[0]
    p0.text = ""
    for extra_p in list(cell.paragraphs[1:]):
        cell._element.remove(extra_p._p)
    if not text_lines:
        return
    run = p0.add_run(text_lines[0])
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    for line in text_lines[1:]:
        p = cell.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        run = p.add_run(line)
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.italic = italic

def generate_pe(template_path, output_path, data):
    doc = Document(template_path)
    t0 = doc.tables[0]
    set_cell_paragraphs(t0.rows[0].cells[0], data['titulo'], size_pt=10, bold=True)
    set_cell_paragraphs(t0.rows[1].cells[0], data['curso'], size_pt=10)
    set_cell_paragraphs(t0.rows[2].cells[0], data['uc_nome'], size_pt=10)
    set_cell_paragraphs(t0.rows[3].cells[0], data['uc_carga'], size_pt=10)
    set_cell_paragraphs(t0.rows[3].cells[1], data['uc_aulas'], size_pt=10)
    set_cell_paragraphs(t0.rows[4].cells[0], data['sa_carga'], size_pt=10)
    set_cell_paragraphs(t0.rows[5].cells[0], data['uc_objetivo'], size_pt=10)
    set_cell_paragraphs(t0.rows[6].cells[0], data['uc_capacidades_check'], size_pt=10)
    set_cell_paragraphs(t0.rows[7].cells[0], data['capacidades_list'], size_pt=10)
    set_cell_paragraphs(t0.rows[8].cells[0], data['conhecimentos_list'], size_pt=10)
    set_cell_paragraphs(t0.rows[9].cells[0], data['estrategia_check'], size_pt=10)
    set_cell_paragraphs(t0.rows[10].cells[0], data['contextualizacao'], size_pt=10)
    set_cell_paragraphs(t0.rows[11].cells[0], data['anexos'], size_pt=10)
    
    # Tabela 1
    t1 = doc.tables[1]
    for row in list(t1.rows[2:]):
        remove_row(t1, row)
    for block in data['cronograma']:
        row = t1.add_row()
        set_cell_paragraphs(row.cells[0], [block['horas']], size_pt=9)
        set_cell_paragraphs(row.cells[1], [block['capacidades']], size_pt=9)
        set_cell_paragraphs(row.cells[2], block['conhecimentos'], size_pt=9)
        set_cell_paragraphs(row.cells[3], [block['estrategias']], size_pt=9)
        set_cell_paragraphs(row.cells[4], [block['recursos']], size_pt=9)
        
    # Tabela 2
    t2 = doc.tables[2]
    criteria = data['criterios']
    for idx, crit in enumerate(criteria):
        row_idx = idx + 1
        if row_idx < len(t2.rows):
            row = t2.rows[row_idx]
        else:
            row = t2.add_row()
        set_cell_paragraphs(row.cells[0], [crit['capacidade']], size_pt=9)
        set_cell_paragraphs(row.cells[1], [crit['criterio']], size_pt=9, bold=crit['critico'], italic=crit['critico'])
        for cell in row.cells[2:]:
            set_cell_paragraphs(cell, [""], size_pt=9)
    for row in list(t2.rows[len(criteria) + 1:]):
        remove_row(t2, row)
        
    # Tabela 3
    t3 = doc.tables[3]
    levels = data['niveis']
    for idx, lvl in enumerate(levels):
        row_idx = idx + 2
        if row_idx < len(t3.rows):
            row = t3.rows[row_idx]
        else:
            row = t3.add_row()
        set_cell_paragraphs(row.cells[0], [lvl['descricao']], size_pt=9)
        set_cell_paragraphs(row.cells[1], [lvl['nivel']], size_pt=9)
        set_cell_paragraphs(row.cells[2], [lvl['nota']], size_pt=9)
    for row in list(t3.rows[len(levels) + 2:]):
        remove_row(t3, row)
        
    doc.save(output_path)
    print(f"Word salvo: {output_path}")

# Tópicos UC1 (Metrologia reposicionada para antes da Tarefa 1 de UC2)
topics_uc1 = [
    "Desenho Técnico - Diedros, folhas, linhas, escalas",
    "Metrologia - Régua Graduada, Trena e Paquímetros (Métrico)",
    "Metrologia - Paquímetros (Inglês) e Micrômetro Externo",
    "Metrologia - Micrômetro, Goniômetro e Relógio Comparador",
    "Croquis e Cotagem à Mão Livre de Peças",
    "Desenho Técnico - Vistas, Cortes e Vistas Especiais",
    "Tolerâncias Dimensionais (ISO), Geométricas e Rugosidade (Ra)",
    "Materiais Metálicos/Não Metálicos e Propriedades Físicas",
    "Elementos de Máquinas, Ferramentas e Lubrificação",
    "Plano de Trabalho, APR/ART, Normas de Segurança e Ambientais"
]

topics_uc2 = [
    "Teoria de Usinagem, Partes do Torno, Ferramentas, Segurança e Parâmetros (RPM/Vc/f)",
    "Tarefa 1: Eixo Cilíndrico de Quatro Corpos (Facear, Chanfrar, Cilíndrico)",
    "Tarefa 2: Eixo Cilíndrico com Canais (Furo de Centro, Contraponta, Canal)",
    "Tarefa 3: Eixo Roscado (Furação, Cossinete M12, Rosquear, Conicidade)",
    "Tarefa 4: Manípulo (Recartilhar, Rosca com Macho no Torno, Corte)",
    "Tarefa 5: Eixo Calibrado (Entre Pontas, Alargar Furo, Rosca Triangular)",
    "Tarefa 6: Luva com Dois Corpos Internos (Rebaixo e Rosca Interna)",
    "Tarefa 7: Eixo Perfilado (Perfilamento com Ferramenta de Forma)",
    "Tarefa 8: Luva Roscada (Usinagem Completa e Ajuste do Conjunto)",
    "Desafios 1 e 2: Parafuso Trava e Bucha Guia (Usinagem Autônoma e Fechamento)"
]

# Dados do Plano UC1
data_uc1 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Fundamentos Tecnológicos Metalmecânicos'],
    'curso': ['Curso: Torneiro Mecânico'],
    'uc_nome': ['Unidade curricular (UC): Fundamentos dos processos mecânicos industriais'],
    'uc_carga': ['Carga horária da UC: 80 horas'],
    'uc_aulas': ['Nº de aulas: 107 aulas (80h)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 80h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades básicas e socioemocionais relativas à interpretação de desenhos técnicos mecânicos e ao controle dimensional de peças e conjuntos, bem como ao planejamento de atividades operacionais por meio da seleção de materiais, ferramentas e processos aplicados à mecânica.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas ( X )     Técnicas (   )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Básicas:',
        '1. Interpretar desenhos técnicos de peças e montagem de conjuntos mecânicos.',
        '2. Realizar medições dimensionais e geométricas utilizando instrumentos de precisão.',
        '3. Selecionar materiais mecânicos e ferramentas conforme especificações.',
        '',
        'Capacidades Socioemocionais:',
        '1. Organizar o ambiente de trabalho (5S).',
        '2. Trabalhar em equipe demonstrando foco em planejamento.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Desenho Técnico Mecânico: Projeção ortogonal, diedros, cortes, cotagem, conjuntos.',
        '2. Metrologia Industrial: Paquímetro (mm/pol), Micrômetro, Goniômetro, Relógio comparador.',
        '3. Materiais de Construção: Classificação dos metais, tratamentos, propriedades físicas.',
        '4. Segurança Industrial: EPI, EPC, Análise Preliminar de Risco (APR), normas regulamentadoras.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Uma oficina de tornaria necessita ler o desenho de montagem de um redutor de velocidade, realizar o desenho de croqui de um dos eixos desgastados, dimensionar suas cotas com paquímetro e micrômetro e preencher a ordem de serviços de manufatura, escolhendo o material adequado de reposição.',
        '',
        'Objetivo: Consolidar a interpretação geométrica e metrológica industrial do estudante.'
    ],
    'anexos': ['Anexos: Desenhos mecânicos, tabelas ISO de ajuste e tolerância, fichas de metrologia.'],
    'cronograma': [
        {
            'horas': '24h/ 32 aulas',
            'capacidades': 'Interpretar desenhos técnicos mecânicos; Elaborar croquis e cotagem.',
            'conhecimentos': ['Desenho Técnico Mecânico: Projeção, Diedros, Cortes, Vistas Auxiliares, Detalhes de conjuntos.'],
            'estrategias': 'Aulas expositivas e exercícios práticos individuais de representação gráfica de peças mecânicas.',
            'recursos': 'Instrumentos de desenho, sala de aula convencional.'
        },
        {
            'horas': '30h/ 40 aulas',
            'capacidades': 'Realizar medições dimensionais e geométricas com paquímetro, micrômetro e goniômetro.',
            'conhecimentos': ['Metrologia Industrial: Paquímetro métrico e polegada, Micrômetros, Goniômetro e Relógio comparador.'],
            'estrategias': 'Aulas de medição prática em blocos padrão e peças de torneamento reais. Verificação de desvios com relógio comparador.',
            'recursos': 'Paquímetros, micrômetros, goniômetros, relógio comparador, peças de ensaio.'
        },
        {
            'horas': '26h/ 35 aulas',
            'capacidades': 'Selecionar materiais, elementos de máquinas e planejar o trabalho conforme regras de segurança.',
            'conhecimentos': ['Tolerâncias dimensionais, rugosidade, materiais metálicos, elementos de máquinas, segurança no trabalho e APR.'],
            'estrategias': 'Estudo de caso para seleção de materiais, elaboração de APR e plano de trabalho para a usinagem de eixos.',
            'recursos': 'Tabelas técnicas, fichas de APR, materiais metálicos brutos.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Interpretar desenhos...', 'criterio': 'Identificar projeções ortogonais e cortes em desenhos técnicos mecânicos.', 'critico': True},
        {'capacidade': '2. Realizar medições...', 'criterio': 'Medir eixos e furos com paquímetro e micrômetro de acordo com tolerâncias.', 'critico': True},
        {'capacidade': '3. Selecionar materiais...', 'criterio': 'Escolher o tipo de aço adequado baseado na aplicação mecânica e dureza exigida.', 'critico': False},
        {'capacidade': 'Capacidades Socioemocionais', 'criterio': 'Zelar pela organização dos instrumentos e limpeza das bancadas.', 'critico': False}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 2 critérios críticos e 2 desejáveis', 'nivel': '4', 'nota': '100'},
        {'descricao': 'Alcançou os 2 critérios críticos e 1 desejável', 'nivel': '3', 'nota': '80'},
        {'descricao': 'Alcançou os 2 críticos', 'nivel': '2', 'nota': '60'},
        {'descricao': 'Alcançou 1 crítico', 'nivel': '1', 'nota': '30'}
    ]
}

# Dados do Plano UC2
data_uc2 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Processos Convencionais de Torneamento'],
    'curso': ['Curso: Torneiro Mecânico'],
    'uc_nome': ['Unidade curricular (UC): Processos de torneamento convencional'],
    'uc_carga': ['Carga horária da UC: 120 horas'],
    'uc_aulas': ['Nº de aulas: 160 aulas (120h)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 120h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades técnicas e socioemocionais relativas às operações de torneamento, em função dos parâmetros e ferramentas de corte, seguindo procedimentos de refrigeração e controle de qualidade da peça.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Definir os parâmetros de torneamento convencional (RPM, velocidade de corte, avanço).',
        '2. Realizar operações em torno convencional (facear, tornear, roscar, recartilhar, perfilar, sangrar).',
        '3. Controlar a qualidade das peças usinadas visualmente e dimensionalmente.',
        '4. Aplicar os procedimentos de refrigeração nos processos de usinagem.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar capacidade de planejamento em equipe.',
        '2. Zelar pelo uso e conservação de equipamentos, ferramentas e instrumentos.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Parâmetros de Usinagem: Velocidade de corte ($V_c$), rotação ($RPM$), avanço ($f$), fluidos de corte.',
        '2. Tecnologia do Torno Convencional: Placas, contrapontas, lunetas, arrastadores.',
        '3. Ferramentas de Usinagem: Brocas de centro, brocas helicoidais, alargadores, recartilhas, cossinetes, machos, ferramentas de roscar.',
        '4. Operações de Torneamento: Faceamento, torneamento cilíndrico, torneamento cônico, roscamento, recartilhamento.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Como torneiro de uma empresa de manutenção, você deve produzir uma série de eixos sobressalentes e buchas acopladoras. A atividade engloba desbastes cilíndricos, ranhuras com bedame, roscas com cossinete e ferramenta de perfil no torno, furações, recartilhamento de manípulos e ajustes de montagem precisos.',
        '',
        'Objetivo: Executar usinagem completa de componentes de transmissão no torno com precisão dimensional e segurança.'
    ],
    'anexos': ['Anexos: Caderno de oficinas do estudante, folhas de processo, fichas de controle de qualidade.'],
    'cronograma': [
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Definir os parâmetros de torneamento convencional; Organização e Segurança no Torno.',
            'conhecimentos': ['Componentes da máquina, EPI/EPC da oficina, ferramentas de corte, parâmetros de corte (RPM, Vc, f) e preenchimento da Folha de Processo.'],
            'estrategias': 'Aulas teóricas na sala de usinagem, demonstração prática passiva do professor e cálculo das rotações.',
            'recursos': 'Torno mecânico, quadros de velocidade de corte, calculadoras, folha de processo.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações em torno convencional; Controlar a qualidade da peça usinada.',
            'conhecimentos': ['Tarefa 1 - Eixo Cilíndrico de Quatro Corpos: Operações de faceamento, chanframento e torneamento cilíndrico externo.'],
            'estrategias': 'Prática individual de torneamento e faceamento aplicando as rotações calculadas. Uso de paquímetro.',
            'recursos': 'Torno mecânico, tarugos de alumínio, pastilhas de metal duro, paquímetro.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações em torno convencional; Controlar a qualidade.',
            'conhecimentos': ['Tarefa 2 - Eixo Cilíndrico com Canais: Uso de broca de centro, contraponta e usinagem de canais externos (bedame).'],
            'estrategias': 'Prática de furação de centro e usinagem de canais. Alinhamento de contraponta.',
            'recursos': 'Torno mecânico, broca de centro, bedame, relógio comparador.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações; Controlar a qualidade das peças.',
            'conhecimentos': ['Tarefa 3 - Eixo Roscado: Furação de passagem, cossinete no torno, conicidade com carro superior.'],
            'estrategias': 'Abertura de roscas triangulares com cossinete e ajuste angular do carro superior para conicidades.',
            'recursos': 'Torno mecânico, cossinete M12, brocas helicoidais, goniômetro.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações em torno convencional; Controlar a qualidade.',
            'conhecimentos': ['Tarefa 4 - Manípulo: Recartilhamento manual, rosca interna com jogo de machos no torno, corte com bedame.'],
            'estrategias': 'Prática de deformação de recartilha e rosqueamento interno manual no cabeçote móvel.',
            'recursos': 'Torno mecânico, recartilha tripla, machos manuais M10.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Definir parâmetros; Realizar operações de torneamento de alta precisão.',
            'conhecimentos': ['Tarefa 5 - Eixo Calibrado: Torneamento entre pontas, alargar furos, rosca triangular externa com ferramenta de roscar.'],
            'estrategias': 'Calibração centesimal utilizando micrômetro externo e corte de rosca com ferramenta de perfil 60 graus.',
            'recursos': 'Torno, arrastador, ponta fixa, ferramenta de roscar externa, micrômetro.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações internas no torno; Controlar a qualidade.',
            'conhecimentos': ['Tarefa 6 - Luva com Dois Corpos Internos: Torneamento cilíndrico interno passante, rebaixo interno e rosca triangular interna.'],
            'estrategias': 'Usinagem interna com barra de mandrilar e rosqueamento interno no torno. Ajuste mecânico com a tarefa 5.',
            'recursos': 'Torno, ferramentas de torneamento interno, paquímetro, micrômetro interno.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações; Controlar a qualidade.',
            'conhecimentos': ['Tarefa 7 - Eixo Perfilado: Perfilamento no torno por meio de ferramenta de forma.'],
            'estrategias': 'Usinagem manual de raios côncavos e convexos utilizando pastilha de raio.',
            'recursos': 'Torno, pastilha de perfil raio 2mm, goniômetro, gabaritos de raio.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Realizar operações; Aplicar fluidos de refrigeração.',
            'conhecimentos': ['Tarefa 8 - Luva Roscada: Usinagem geral interna/externa, furação e ajuste final do conjunto mecânico.'],
            'estrategias': 'Usinagem integrada de precisão com fluidos de corte para controle de temperatura.',
            'recursos': 'Torno mecânico, tarugo de aço, fluido de corte, paquímetro.'
        },
        {
            'horas': '12h/ 16 aulas',
            'capacidades': 'Usinagem completa autônoma; Controle de qualidade de fechamento.',
            'conhecimentos': ['Desafios 1 e 2 (Parafuso Trava e Bucha Guia): Repetição autônoma de todas as operações e fechamento de curso.'],
            'estrategias': 'Trabalho autônomo baseado apenas em desenho técnico. Autoavaliação e entrega final do protótipo.',
            'recursos': 'Torno mecânico, desenhos técnicos dos desafios, aço carbono.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Definir parâmetros...', 'criterio': 'Calcular corretamente a RPM e velocidade de corte para diferentes materiais metálicos.', 'critico': True},
        {'capacidade': '2. Realizar operações...', 'criterio': 'Executar operações de faceamento e torneamento cilíndrico dentro das tolerâncias dimensionais.', 'critico': True},
        {'capacidade': '2. Realizar operações...', 'criterio': 'Abrir roscas triangulares externas com ferramenta de perfil de acordo com a folha de processos.', 'critico': True},
        {'capacidade': '3. Controlar qualidade...', 'criterio': 'Realizar controle de qualidade final utilizando paquímetro e micrômetro e preencher ficha de autoinspeção.', 'critico': False}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 3 critérios críticos e 1 desejável', 'nivel': '5', 'nota': '100'},
        {'descricao': 'Alcançou os 3 critérios críticos', 'nivel': '4', 'nota': '75'},
        {'descricao': 'Alcançou 2 critérios críticos', 'nivel': '3', 'nota': '50'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '2', 'nota': '25'},
        {'descricao': 'Não alcançou nenhum critério crítico', 'nivel': '1', 'nota': '0'}
    ]
}

# EXECUÇÃO DO PROCESSO DE GERAÇÃO
template_xlsx = r"C:\Users\28232649810\Documents\Torneiro 2026\Modelo de cronograma.xlsx"
template_docx = r"C:\Users\28232649810\Documents\Torneiro 2026\Modelo.docx"
parent_dir = r"C:\Users\28232649810\Documents\Torneiro 2026"

# 1. Excel UC1 e UC2
generate_excel(template_xlsx, os.path.join(parent_dir, "Cronograma - UC1 - Fundamentos.xlsx"), 
               "Fundamentos dos processos mecânicos industriais", uc1_dates, topics_uc1)

generate_excel(template_xlsx, os.path.join(parent_dir, "Cronograma - UC2 - Torneamento.xlsx"), 
               "Processos de torneamento convencional", uc2_dates, topics_uc2)

# 2. Word UC1 e UC2
generate_pe(template_docx, os.path.join(parent_dir, "Plano de Ensino - UC1 - Fundamentos.docx"), data_uc1)
generate_pe(template_docx, os.path.join(parent_dir, "Plano de Ensino - UC2 - Torneamento.docx"), data_uc2)

print("\nRedesenho e geração de todos os arquivos de Torneiro Mecânico concluídos com sucesso!")
