import os
import sys
import docx
from docx import Document
from docx.shared import Pt

# Ensure stdout uses UTF-8
sys.stdout.reconfigure(encoding='utf-8')

def remove_row(table, row):
    tbl = table._tbl
    tbl.remove(row._tr)

def set_cell_paragraphs(cell, text_lines, bold=False, italic=False, size_pt=10, font_name="Arial"):
    p0 = cell.paragraphs[0]
    p0.text = ""
    # Remove extra paragraphs
    for extra_p in list(cell.paragraphs[1:]):
        p_element = extra_p._p
        p_element.getparent().remove(p_element)
    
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
    print(f"Gerando: {output_path}")
    doc = Document(template_path)
    
    # 1. Preencher Tabela 0 por índice de linha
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
                    
    # 2. Preencher Tabela 1 (Cronograma / Estratégias)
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
        
    # 3. Preencher Tabela 2 (Critérios de Avaliação)
    t2 = doc.tables[2]
    criteria_list = data['criterios']
    num_criteria = len(criteria_list)
    
    for idx, crit in enumerate(criteria_list):
        row_idx = idx + 1
        if row_idx < len(t2.rows):
            row = t2.rows[row_idx]
        else:
            row = t2.add_row()
            
        is_critico = crit['critico']
        set_cell_paragraphs(row.cells[0], [crit['capacidade']], size_pt=9)
        set_cell_paragraphs(row.cells[1], [crit['criterio']], size_pt=9, bold=is_critico, italic=is_critico)
        
        for cell in row.cells[2:]:
            set_cell_paragraphs(cell, [""], size_pt=9)
            
    for row in list(t2.rows[num_criteria + 1:]):
        remove_row(t2, row)
        
    # 4. Preencher Tabela 3 (Níveis de Desempenho)
    t3 = doc.tables[3]
    levels = data['niveis']
    num_levels = len(levels)
    
    for idx, lvl in enumerate(levels):
        row_idx = idx + 2
        if row_idx < len(t3.rows):
            row = t3.rows[row_idx]
        else:
            row = t3.add_row()
            
        set_cell_paragraphs(row.cells[0], [lvl['descricao']], size_pt=9)
        set_cell_paragraphs(row.cells[1], [lvl['nivel']], size_pt=9)
        set_cell_paragraphs(row.cells[2], [lvl['nota']], size_pt=9)
        
    for row in list(t3.rows[num_levels + 2:]):
        remove_row(t3, row)
        
    doc.save(output_path)
    print(f"Plano de Ensino salvo com sucesso em: {output_path}")

# DADOS DOS PLANOS DE ENSINO (UC1 a UC6)
# 1. UC1 - Processos de Fabricação Mecânica (30h presencial)
data_uc1 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Tecnologia e Processos de Fabricação Mecânica'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Processos de Fabricação Mecânica'],
    'uc_carga': ['Carga horária da UC: 105h (30h presencial no 3º Módulo)'],
    'uc_aulas': ['Nº de aulas: 40 aulas (30h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 30h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver as capacidades básicas e socioemocionais relativas à tecnologia mecânica aplicada nos diferentes processos de fabricação mecânica, bem como realizar operações relacionadas aos mesmos.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Determinar ferramental, máquinas e equipamentos, de acordo com operações e características do material a ser utilizado no processo de fabricação.',
        '2. Realizar set up de máquinas em função do processo.',
        '3. Realizar operações em processos de fabricação mecânica, conforme normas.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar atenção a detalhes.',
        '2. Trabalhar em equipe.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Processos de Conformação: Forjamento, Laminação, Extrusão, Trefilação, Estampagem.',
        '2. Metalurgia do Pó: Processamento, Sinterização, Aplicações.',
        '3. Soldagem e Fundição: Fundição em areia/coquilha, Soldagem (Eletrodo Revestido, MIG/MAG, TIG).',
        '4. Tratamentos Térmicos e Superficiais: Recozimento, Têmpera, Revenimento, Cementação.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Uma indústria fabricante de autopeças necessita planejar o processo de fabricação de uma nova linha de eixos de transmissão forjados com flanges estampadas e soldadas. O projeto exige a determinação correta da sequência de fabricação (conformação por forjamento, usinagem, soldagem dos flanges e tratamento térmico final de têmpera e revenimento). O aluno, atuando como técnico, deve analisar os desenhos, selecionar os processos e ferramentais adequados e preencher as folhas de processo.',
        '',
        'Passos para a Solução do Problema:',
        '1. Análise do Projeto: Estudo do eixo de transmissão e identificação dos requisitos geométricos e mecânicos.',
        '2. Seleção de Processos: Determinar as etapas de conformação por forjamento a quente e estampagem do flange.',
        '3. Plano de Soldagem: Definir os parâmetros de soldagem MIG/MAG para união do flange ao corpo do eixo.',
        '4. Roteiro de Tratamento Térmico: Especificar as temperaturas de aquecimento, resfriamento e tempo de têmpera/revenimento.',
        '',
        'Objetivo: Planejar e sequenciar processos metalúrgicos e de conformação com base nas propriedades dos materiais.',
        '',
        'Desafios: Resolver problemas de trincas por resfriamento inadequado e selecionar o ferramental correto de forjamento.'
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Desenhos técnicos de eixos, folhas de processo de forjamento e soldagem, diagramas de tratamento térmico (TTT).'],
    'cronograma': [
        {
            'horas': '15h/ 20 aulas',
            'capacidades': 'Determinar ferramental, máquinas e equipamentos, de acordo com operações e características do material.',
            'conhecimentos': ['Processos de conformação mecânica: Laminação, forjamento, extrusão, trefilação e estampagem.'],
            'estrategias': 'Aulas expositivas, vídeos de processos industriais, exercícios práticos de folha de processo.',
            'recursos': 'Projetor, amostras de peças conformadas, sala de aula.'
        },
        {
            'horas': '15h/ 20 aulas',
            'capacidades': 'Realizar set up de máquinas em função do processo; Realizar operações em processos de fabricação mecânica.',
            'conhecimentos': ['Soldagem, Fundição, Metalurgia do Pó e Tratamentos Térmicos.'],
            'estrategias': 'Visita técnica ao laboratório de soldagem e tratamento térmico. Elaboração prática de parâmetros de têmpera.',
            'recursos': 'Fornos de tratamento térmico, máquinas de soldagem MIG/MAG, corpo de prova.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Determinar ferramental...', 'criterio': 'Selecionar os parâmetros de processo e o ferramental adequado para conformação e fundição de metais.', 'critico': True},
        {'capacidade': '2. Realizar set up...', 'criterio': 'Relacionar as características e propriedades químicas e físicas de materiais e insumos aos processos de fabricação.', 'critico': False},
        {'capacidade': '3. Realizar operações...', 'criterio': 'Realizar a preparação de equipamentos de soldagem de acordo com os procedimentos técnicos de segurança.', 'critico': True},
        {'capacidade': 'Capacidades Socioemocionais', 'criterio': 'Demonstrar atenção a detalhes e organização nos postos de testes e ensaios.', 'critico': False}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 2 critérios críticos e 2 desejáveis', 'nivel': '4', 'nota': '100'},
        {'descricao': 'Alcançou os 2 critérios críticos e 1 desejável', 'nivel': '3', 'nota': '80'},
        {'descricao': 'Alcançou os 2 critérios críticos', 'nivel': '2', 'nota': '60'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '1', 'nota': '30'}
    ]
}

# 2. UC2 - Programação e Operação CNC (90h presencial)
data_uc2 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Programação e Operação de Máquinas CNC'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Programação e Operação dos Processos de Fabricação'],
    'uc_carga': ['Carga horária da UC: 180h (90h presencial no 3º Módulo)'],
    'uc_aulas': ['Nº de aulas: 120 aulas (90h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 90h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver as capacidades técnicas e socioemocionais necessárias para realizar a programação e a operação dos diferentes processos de fabricação mecânica em máquinas CNC e efetuar o controle dimensional de peças e componentes por meios de instrumentos de medição apropriados.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Planejamento: Determinar o processo e a sequência de operações ao programar máquinas CNC; Determinar ferramental e fixação.',
        '2. Preparação: Realizar setup de máquinas e equipamentos CNC.',
        '3. Programação e Operação: Elaborar programas CNC manualmente e por software CAD/CAM; Simular; Operar e realizar try out.',
        '4. Medição: Medir peças conforme técnicas de medição e definir pontos de controle.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar atenção a detalhes.',
        '2. Tomar decisões operacionais com foco na segurança.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Programação CNC: Sistemas de coordenadas (Absolutas e Incrementais), Estrutura do Programa (Norma ISO - G e M).',
        '2. Geometria de Ferramenta CNC: Seleção de suportes, pastilhas, nomenclatura ISO.',
        '3. Manufatura Assistida por Computador (CAD/CAM): Modelamento 3D, geração e pós-processamento de caminhos de ferramenta (G-code).',
        '4. Operação CNC: Painel de comando, Preset de ferramentas, Try out, Ajuste de corretores de desgaste.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Uma empresa recebeu uma encomenda para produzir um lote de flanges conectores cilíndricos com furos circulares e ranhuras cônicas, com tolerâncias de rugosidade extremamente rigorosas e tolerâncias dimensionais na casa dos centésimos de milímetro. Você deve programar o torno e o centro de usinagem CNC manualmente (via código ISO) para as operações básicas e utilizar software CAD/CAM para a ranhura cônica tridimensional. Depois, deverá fazer o setup físico da máquina, realizar a usinagem e validar a qualidade dimensional.',
        '',
        'Passos para a Solução do Problema:',
        '1. Elaboração do Programa Manual: Programar em código ISO (G e M) o desbaste e acabamento da flange no torno CNC.',
        '2. Geração de Programa CAM: Modelar a flange no CAD 3D, gerar o caminho da ranhura tridimensional no CAM e pós-processar.',
        '3. Setup e Preset: Fixar a peça na placa, posicionar as ferramentas, zerar o eixo Z e X (Preset de ferramentas) e configurar o zero-peça (G54).',
        '4. Execução e Try out: Simular o programa no painel, realizar a usinagem em vazio e posteriormente a usinagem da peça bruta, realizando medição final com micrômetro.',
        '',
        'Objetivo: Desenvolver o domínio operacional e de programação manual e computacional de máquinas CNC.',
        '',
        'Desafios: Realizar o ajuste de corretores de ferramenta na máquina após medição de desvios centesimais sem danificar o ferramental.'
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Desenho técnico da flange, tabelas de pastilhas ISO, manuais de comando Fanuc/Siemens, computadores com CAD/CAM.'],
    'cronograma': [
        {
            'horas': '45h/ 60 aulas',
            'capacidades': 'Planejamento e Programação CNC Manual. Determinar processo, sequências e parâmetros.',
            'conhecimentos': ['Sistemas de coordenadas, funções preparatórias (G) e miscelâneas (M) de programação manual para Torno e Centro de Usinagem.'],
            'estrategias': 'Aulas em sala de informática, simulação em software CNC no computador, exercícios práticos de programação manual.',
            'recursos': 'Sala de informática, simuladores virtuais CNC, projetor.'
        },
        {
            'horas': '45h/ 60 aulas',
            'capacidades': 'CAD/CAM, Setup, Operação e Medição final de peças.',
            'conhecimentos': ['Modelamento CAD 3D, manufatura assistida (CAM), geração de código, preset de ferramentas, operação física de Torno CNC e Centro de usinagem.'],
            'estrategias': 'Prática individual e em dupla de setup físico e operação real na oficina de CNC. Usinagem de peças físicas e controle de qualidade.',
            'recursos': 'Torno CNC, Centro de Usinagem, ferramentas de usinagem, paquímetro, micrômetro, blocos brutos de alumínio.'
        }
    ],
    'criterios': [
        {'capacidade': '3. Programação e Operação...', 'criterio': 'Elaborar programas manuais ISO para torneamento e fresamento CNC aplicando códigos G e M corretos.', 'critico': True},
        {'capacidade': '2. Preparação...', 'criterio': 'Realizar a zeragem de ferramentas (preset) e o referenciamento de peças no torno/centro CNC.', 'critico': True},
        {'capacidade': '3. Programação e Operação...', 'criterio': 'Simular programas em softwares gráficos identificando e corrigindo colisões virtuais.', 'critico': False},
        {'capacidade': '3. Programação e Operação...', 'criterio': 'Operar painel da máquina CNC em modo manual e automático seguindo normas de segurança.', 'critico': True}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 3 critérios críticos e 1 desejável', 'nivel': '5', 'nota': '100'},
        {'descricao': 'Alcançou os 3 critérios críticos', 'nivel': '4', 'nota': '75'},
        {'descricao': 'Alcançou 2 critérios críticos', 'nivel': '3', 'nota': '50'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '2', 'nota': '25'},
        {'descricao': 'Não alcançou nenhum critério crítico', 'nivel': '1', 'nota': '0'}
    ]
}

# 3. UC3 - Sistemas Mecânicos (60h presencial)
data_uc3 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Manutenção e Alinhamento de Sistemas Mecânicos'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Sistemas Mecânicos'],
    'uc_carga': ['Carga horária da UC: 60h'],
    'uc_aulas': ['Nº de aulas: 80 aulas (60h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 60h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades técnicas e socioemocionais que permitam identificar a necessidade e realizar ações de manutenção em sistemas mecânicos, hidráulicos e pneumáticos.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Identificar os tipos e características de elementos de máquinas.',
        '2. Identificar defeitos e falhas em componentes hidráulicos, pneumáticos e sistemas mecânicos por meio de testes e inspeção.',
        '3. Interpretar circuitos hidráulicos e pneumáticos industriais.',
        '',
        'Capacidades Socioemocionais:',
        '1. Trabalhar em equipe na solução de problemas.',
        '2. Zelar pela organização, limpeza e conservação dos postos de ensaio.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Elementos de Fixação e Transmissão: Parafusos, chavetas, engrenagens, correias, acoplamentos, polias, rolamentos.',
        '2. Sistemas Hidráulicos e Pneumáticos: Válvulas, atuadores, bombas, compressores, simbologia ISO.',
        '3. Vedação e Lubrificação: Retentores, O-rings, tipos de graxas e óleos industriais.',
        '4. Manutenção Mecânica: Alinhamento de eixos, tensionamento de correias, técnicas de desmontagem.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Uma máquina impressora industrial está apresentando vibração excessiva e ruído na caixa de transmissão por engrenagens e correias, além de um vazamento constante de fluido sob o pistão pneumático atuador. Você, como técnico de manutenção, deve inspecionar o sistema, identificar a origem do vazamento (vedação ou desgaste da camisa do atuador), verificar o alinhamento de eixos e o estado dos rolamentos, propor e executar a substituição dos elementos danificados e testar o funcionamento geral.',
        '',
        'Passos para a Solução do Problema:',
        '1. Diagnóstico Inicial: Realizar testes de ruído e vibração visualizando folgas em engrenagens e correias.',
        '2. Inspeção de Circuito Pneumático: Analisar o vazamento no atuador pneumático e desenhar/interpretar o circuito pneumático correspondente.',
        '3. Desmontagem e Substituição: Desmontar a caixa de transmissão, substituir os rolamentos e retentores gastos.',
        '4. Alinhamento e Montagem: Realizar o alinhamento de eixos por meio de relógio comparador e efetuar o tensionamento das correias.',
        '',
        'Objetivo: Efetuar manutenção mecânica, hidráulica e pneumática corretiva de elementos de máquina de forma sistemática.',
        '',
        'Desafios: Realizar o alinhamento paralelo e angular de eixos acoplados centesimalmente utilizando relógio comparador.'
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Desenhos explodidos de redutores, manuais de relógios comparadores, componentes pneumáticos reais, chaves e bases magnéticas.'],
    'cronograma': [
        {
            'horas': '30h/ 40 aulas',
            'capacidades': 'Identificar os tipos e características de elementos de máquinas; Identificar falhas.',
            'conhecimentos': ['Elementos de transmissão mecânica, acoplamentos, redutores de velocidade, vedações e sistemas de lubrificação.'],
            'estrategias': 'Prática em bancada com montagem e desmontagem de caixas de engrenagem, testes de alinhamento com relógios comparadores.',
            'recursos': 'Bancadas de manutenção, eixos, acoplamentos flexíveis, relógios comparadores, redutores industriais.'
        },
        {
            'horas': '30h/ 40 aulas',
            'capacidades': 'Interpretar circuitos hidráulicos e pneumáticos; Identificar falhas em componentes industriais.',
            'conhecimentos': ['Sistemas pneumáticos e hidráulicos industriais: atuadores, válvulas direcionais, simbologia ISO, circuitos de controle.'],
            'estrategias': 'Montagem prática de circuitos hidráulicos e pneumáticos em painéis de simulação, diagnóstico de falhas introduzidas.',
            'recursos': 'Painel didático hidráulico/pneumático, mangueiras, manômetros, compressores.'
        }
    ],
    'criterios': [
        {'capacidade': '2. Identificar defeitos...', 'criterio': 'Identificar falhas de vedação e desgaste em transmissões mecânicas (engrenagens, correias e acoplamentos).', 'critico': True},
        {'capacidade': '3. Interpretar circuitos...', 'criterio': 'Interpretar diagramas e montar circuitos pneumáticos e hidráulicos básicos de acordo com a simbologia ISO.', 'critico': True},
        {'capacidade': '1. Elementos de máquina...', 'criterio': 'Selecionar os lubrificantes industriais adequados para redutores e mancais de rolamento.', 'critico': False},
        {'capacidade': '2. Identificar defeitos...', 'criterio': 'Efetuar a substituição de elementos de fixação e apoio desgastados seguindo normas técnicas.', 'critico': True}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 3 critérios críticos e 1 desejável', 'nivel': '5', 'nota': '100'},
        {'descricao': 'Alcançou os 3 critérios críticos', 'nivel': '4', 'nota': '75'},
        {'descricao': 'Alcançou 2 critérios críticos', 'nivel': '3', 'nota': '50'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '2', 'nota': '25'},
        {'descricao': 'Não alcançou nenhum critério crítico', 'nivel': '1', 'nota': '0'}
    ]
}

# 4. UC4 - Gestão dos Processos (90h presencial)
data_uc4 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Planejamento e Controle de Processo de Produção Industrial'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Gestão dos Processos de Fabricação Mecânica'],
    'uc_carga': ['Carga horária da UC: 105h (90h presencial no 3º Módulo)'],
    'uc_aulas': ['Nº de aulas: 120 aulas (90h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 90h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades técnicas e socioemocionais para planejar, acompanhar e controlar os processos de fabricação mecânica.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Analisar etapas do processo de fabricação, conforme plano de trabalho.',
        '2. Planejar o processo de fabricação considerando infraestrutura e recursos humanos.',
        '3. Calcular custos industriais e realizar cronoanálise do sistema de produção.',
        '4. Realizar o controle dos processos a partir de ferramentas estatísticas e indicadores.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar visão sistêmica.',
        '2. Argumentar tecnicamente por escrito e oralmente.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Gestão da Produção: Sistemas de produção, Leiaute fabril, Balanceamento de linhas.',
        '2. Cronoanálise: Estudo de tempos e movimentos, Ritmo de trabalho, Tempo padrão.',
        '3. Custos Industriais: Custos diretos/indiretos, fixos/variáveis, Margem de contribuição.',
        '4. Controle Estatístico do Processo (CEP): Cartas de controle, Distribuição normal, Capabilidade (Cp/Cpk).'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Uma linha de montagem de caixas de câmbio está sofrendo atrasos constantes e um alto índice de devolução de eixos usinados com diâmetros fora de tolerância. Como técnico responsável pelo PCP e qualidade, você deve: realizar o estudo de tempos (cronoanálise) para identificar a operação gargalo, recalcular os custos gerados pelas perdas de refugo, aplicar cartas de controle estatístico (CEP) nos diâmetros dos eixos para identificar se o processo está sob controle e propor uma nova distribuição (leiaute) que otimize a produção.',
        '',
        'Passos para a Solução do Problema:',
        '1. Cronoanálise: Cronometrar as etapas de usinagem e montagem para calcular o tempo normal e o tempo padrão do processo.',
        '2. Aplicação do CEP: Coletar amostras dos diâmetros usinados, plotar gráficos de média (X-barra) e amplitude (R) e analisar causas comuns e especiais de variação.',
        '3. Análise de Custos: Quantificar o custo financeiro do desperdício de matéria-prima e refugo.',
        '4. Plano de Melhoria: Propor balanceamento de linha e ajustes no leiaute para reduzir tempos de movimentação.',
        '',
        'Objetivo: Otimizar e controlar processos de manufatura com base em análise quantitativa de tempos, custos e qualidade.',
        '',
        'Desafios: Interpretar e atuar sobre desvios indicados nas cartas de controle estatístico (CEP) e balancear células de manufatura.',
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Fichas de cronometragem, tabelas de distribuição normal, formulários de carta de controle, cronômetros virtuais.'],
    'cronograma': [
        {
            'horas': '45h/ 60 aulas',
            'capacidades': 'Analisar processos, planejar e balancear linhas fabris. Calcular tempos de ciclo e cronoanálise.',
            'conhecimentos': ['Evolução dos sistemas de produção, tipos de leiaute, estudo de tempos e métodos, cálculo do tempo padrão, fluxogramas de processos.'],
            'estrategias': 'Exercícios práticos de cronometragem em sala de aula (uso de vídeos operacionais), cálculo de fadiga e balanceamento de linha.',
            'recursos': 'Cronômetros, planilhas de estudo de tempos, projetor, sala de aula.'
        },
        {
            'horas': '45h/ 60 aulas',
            'capacidades': 'Calcular custos industriais; aplicar ferramentas de controle estatístico da qualidade (CEP).',
            'conhecimentos': ['Classificação de custos industriais, formação de preço, ferramentas estatísticas, cartas de controle por variável (X-R) e capabilidade (Cp/Cpk).'],
            'estrategias': 'Construção prática em dupla de cartas de controle estatístico baseadas em dados simulados de diâmetro de eixos usinados.',
            'recursos': 'Computadores com Excel ou software estatístico, formulários de CEP, régua e lápis.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Analisar etapas...', 'criterio': 'Elaborar fluxogramas de processos produtivos identificando gargalos e caminhos críticos.', 'critico': True},
        {'capacidade': '3. Calcular custos...', 'criterio': 'Realizar cronoanálise de postos de trabalho determinando o tempo padrão de fabricação.', 'critico': True},
        {'capacidade': '3. Calcular custos...', 'criterio': 'Calcular o custo unitário de fabricação integrando matéria-prima, mão de obra e custos indiretos.', 'critico': False},
        {'capacidade': '4. Realizar o controle...', 'criterio': 'Aplicar cartas de controle CEP (Controle Estatístico de Processo) para identificar desvios de qualidade.', 'critico': True}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 3 critérios críticos e 1 desejável', 'nivel': '5', 'nota': '100'},
        {'descricao': 'Alcançou os 3 critérios críticos', 'nivel': '4', 'nota': '75'},
        {'descricao': 'Alcançou 2 critérios críticos', 'nivel': '3', 'nota': '50'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '2', 'nota': '25'},
        {'descricao': 'Não alcançou nenhum critério crítico', 'nivel': '1', 'nota': '0'}
    ]
}

# 5. UC5 - Gestão de Pessoas (45h presencial)
data_uc5 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Coordenação e Desenvolvimento de Equipes na Fabricação'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Gestão de Pessoas'],
    'uc_carga': ['Carga horária da UC: 45h'],
    'uc_aulas': ['Nº de aulas: 60 aulas (45h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 45h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades técnicas e socioemocionais que visam o desenvolvimento da liderança e suporte a equipes de trabalho, bem como a tomada de decisões, entre outras competências de gestão.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Aplicar técnicas de liderança e motivação.',
        '2. Aplicar técnicas para resolução de conflitos em equipes de trabalho.',
        '3. Analisar necessidade de capacitação e avaliar o desempenho da equipe.',
        '4. Identificar as formas de contratação de pessoas, conforme legislação trabalhista.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar capacidade de tomar decisões.',
        '2. Demonstrar empatia, escuta ativa e técnicas de negociação.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Liderança e Trabalho em Equipe: Estilos de liderança, Motivação (Hierarquia de Maslow, Fatores Higiênicos), Dinâmicas de grupo.',
        '2. Resolução de Conflitos e Negociação: Métodos de tratamento de conflitos, Comunicação assertiva.',
        '3. Treinamento e Desenvolvimento: Levantamento de necessidades de treinamento (LNT), Técnicas de treinamento.',
        '4. Legislação Trabalhista: Formas de contratação CLT, Jornada de trabalho, Direitos básicos.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema ( X )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto (   ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Em uma célula de usinagem com 6 operadores, está ocorrendo uma queda brusca de produtividade e aumento de faltas. Dois operadores experientes estão em conflito aberto sobre o uso das ferramentas CNC, gerando um clima organizacional tenso. Você, como supervisor técnico da área, deve: mediar o conflito aplicando técnicas de comunicação assertiva, analisar as necessidades de treinamento técnico (LNT) da equipe, propor um cronograma de capacitação e verificar se os contratos e jornadas dos operadores atendem à legislação trabalhista vigente.',
        '',
        'Passos para a Solução do Problema:',
        '1. Mediação de Conflitos: Conduzir reuniões individuais e grupais utilizando escuta ativa para resolver o impasse operacional.',
        '2. Plano de Capacitação: Diagnosticar falhas técnicas operacionais e projetar um plano de treinamento para a equipe de usinagem.',
        '3. Análise Motivacional: Aplicar a pirâmide de Maslow para identificar fatores de descontentamento (ambiente, salário ou reconhecimento).',
        '4. Verificação Legal: Revisar a jornada de trabalho semanal e os direitos de cada trabalhador de acordo com a CLT.',
        '',
        'Objetivo: Desenvolver habilidades de liderança operacional, mediação de conflitos e administração básica de pessoal de acordo com a lei.',
        '',
        'Desafios: Conduzir reuniões de feedback estruturado para membros da equipe em conflito e estruturar um plano de treinamento viável.'
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Estudos de caso de liderança, formulários de LNT, cartilhas resumidas da CLT, dinâmicas de mediação.'],
    'cronograma': [
        {
            'horas': '22.5h/ 30 aulas',
            'capacidades': 'Aplicar técnicas de liderança e motivação; Aplicar técnicas para resolução de conflitos; Comunicação.',
            'conhecimentos': ['Estilos de liderança, teorias motivacionais, dinâmicas de grupo, técnicas assertivas de comunicação e mediação de conflitos.'],
            'estrategias': 'Role-playing (simulação de conflitos reais em sala), dinâmicas de comunicação não-violenta (CNV) e análise de casos.',
            'recursos': 'Estudos de caso reais, formulários de feedback, sala de aula.'
        },
        {
            'horas': '22.5h/ 30 aulas',
            'capacidades': 'Analisar necessidade de capacitação; Identificar as formas de contratação de pessoas, conforme legislação.',
            'conhecimentos': ['Levantamento de necessidades de treinamento (LNT), técnicas de capacitação, CLT, formas de contratação e direitos previdenciários.'],
            'estrategias': 'Pesquisa de leis trabalhistas em grupo, simulação de elaboração de um plano anual de desenvolvimento de equipes (PDI).',
            'recursos': 'Computadores para acesso à legislação trabalhista, fichas de LNT.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Aplicar técnicas de liderança...', 'criterio': 'Identificar perfis de liderança adequados para diferentes cenários operacionais da produção.', 'critico': True},
        {'capacidade': '2. Aplicar técnicas para resolução...', 'criterio': 'Aplicar técnicas de mediação e resolução de conflitos promovendo a harmonia na equipe.', 'critico': True},
        {'capacidade': '3. Analisar necessidade...', 'criterio': 'Estruturar um plano de treinamento básico com base no levantamento de necessidades de capacitação.', 'critico': False},
        {'capacidade': '4. Identificar formas de contratação...', 'criterio': 'Diferenciar tipos de contratos de trabalho e jornadas legais segundo a CLT.', 'critico': True}
    ],
    'niveis': [
        {'descricao': 'Alcançou os 3 critérios críticos e 1 desejável', 'nivel': '5', 'nota': '100'},
        {'descricao': 'Alcançou os 3 critérios críticos', 'nivel': '4', 'nota': '75'},
        {'descricao': 'Alcançou 2 critérios críticos', 'nivel': '3', 'nota': '50'},
        {'descricao': 'Alcançou 1 critério crítico', 'nivel': '2', 'nota': '25'},
        {'descricao': 'Não alcançou nenhum critério crítico', 'nivel': '1', 'nota': '0'}
    ]
}

# 6. UC6 - Projetos (60h presencial)
data_uc6 = {
    'titulo': ['SITUAÇÃO DE APRENDIZAGEM 01 – Desenvolvimento de Projeto Mecânico Industrial'],
    'curso': ['Curso: Técnico em Fabricação Mecânica'],
    'uc_nome': ['Unidade curricular (UC): Projetos'],
    'uc_carga': ['Carga horária da UC: 105h (60h presencial no 3º Módulo)'],
    'uc_aulas': ['Nº de aulas: 80 aulas (60h presencial)'],
    'sa_carga': ['Carga horária prevista para o desenvolvimento da Situação de Aprendizagem: 60h'],
    'uc_objetivo': ['Objetivo da UC: Desenvolver capacidades técnicas e socioemocionais que permitam o planejamento, a execução, o acompanhamento e a apresentação de projetos industriais, tendo em vista, a solução de problemas da área da fabricação mecânica.'],
    'uc_capacidades_check': ['Capacidades a serem desenvolvidas: Básicas (   )     Técnicas ( X )    Socioemocionais ( X )'],
    'capacidades_list': [
        'Capacidades Técnicas:',
        '1. Definir escopo do projeto e realizar pesquisa de anterioridade e patentes.',
        '2. Realizar estudos de viabilidade funcional, técnica e econômica.',
        '3. Planejar a execução: cronogramas, custos, recursos técnicos e humanos.',
        '4. Desenvolver projeto: desenhar manualmente ou em software CAD/CAM, simular, testar e avaliar.',
        '5. Elaborar documentação técnica e apresentar o projeto de conclusão.',
        '',
        'Capacidades Socioemocionais:',
        '1. Demonstrar capacidade de planejamento e análise.',
        '2. Trabalhar em equipe cooperando com metas coletivas.'
    ],
    'conhecimentos_list': [
        'Conhecimentos:',
        '1. Escopo de Projeto: Definições, inovação, melhorias, viabilidade.',
        '2. Pesquisa e Planejamento: Fontes de pesquisa, registro de informações, cronogramas de desenvolvimento.',
        '3. Desenvolvimento e CAD: Desenho de conjuntos 2D/3D (SolidWorks/AutoCAD), dimensionamento, montagens virtuais.',
        '4. Apresentação e Relatório Técnico: Metodologia de trabalho científico (ABNT), relatórios, técnicas de apresentação oral.'
    ],
    'estrategia_check': ['Estratégia de aprendizagem desafiadora | Situação-problema (   )   Estudo de caso (   )  Pesquisa Aplicada (   )  Projeto ( X ) Integrador (   )'],
    'contextualizacao': [
        'Contextualização: Como projeto integrador de conclusão do módulo, sua equipe de técnicos foi desafiada a desenvolver uma solução mecânica inovadora ou uma melhoria de processo para uma linha de usinagem da região (por exemplo, um dispositivo de fixação rápida para furadeira pneumática ou um extrator de polias de acionamento rápido). Vocês devem definir o escopo do projeto, fazer pesquisa de patentes existentes, planejar as etapas no cronograma, detalhar o projeto mecânico tridimensional em software CAD, elaborar o memorial de cálculo e apresentar a solução técnica para uma banca avaliadora.',
        '',
        'Passos para a Solução do Problema:',
        '1. Concepção e Escopo: Definir o problema de fabricação que será solucionado e redigir o escopo do projeto.',
        '2. Pesquisa de Viabilidade: Realizar pesquisa de patentes similares na base do INPI e fazer análise de custos e viabilidade técnica.',
        '3. Modelamento 3D: Projetar o dispositivo completo em software CAD, gerando montagem e desenhos de detalhamento de cada componente.',
        '4. Relatório e Defesa: Redigir o relatório técnico conforme normas ABNT e preparar a apresentação oral em grupo.',
        '',
        'Objetivo: Desenvolver a integração multidisciplinar de projetos e processos mecânicos aplicando ferramentas CAD e metodologia científica.',
        '',
        'Desafios: Projetar considerando a viabilidade de fabricação e tolerâncias reais e defender a proposta diante de questionamentos técnicos.'
    ],
    'anexos': ['Anexos (Figuras, esquemas, desenhos, leiaute, formulários, etc): Computadores com CAD 3D, bases de dados de patentes (INPI), formulários de memorial de cálculo, diretrizes do relatório ABNT.'],
    'cronograma': [
        {
            'horas': '30h/ 40 aulas',
            'capacidades': 'Definir escopo do projeto; Realizar pesquisa de anterioridade; Planejar cronograma, custos e recursos.',
            'conhecimentos': ['Metodologia do trabalho científico, estrutura do projeto, definição de objetivos, coleta de dados, estudo de viabilidade funcional, técnica e econômica, cronograma.'],
            'estrategias': 'Trabalho em grupo orientado pelo professor, pesquisa computacional de anterioridade de patentes (INPI), definição do escopo.',
            'recursos': 'Computadores com acesso à internet, sala de aula.'
        },
        {
            'horas': '30h/ 40 aulas',
            'capacidades': 'Desenvolver projeto em CAD; Elaborar documentação técnica e apresentar o projeto final.',
            'conhecimentos': ['Desenho de conjuntos e componentes em software CAD 3D, elaboração de relatórios técnicos de engenharia, técnicas de apresentação oral.'],
            'estrategias': 'Desenvolvimento prático do projeto tridimensional em computador, montagem, simulação estrutural básica, elaboração do relatório técnico e ensaio de defesa.',
            'recursos': 'Laboratório de informática com software CAD 3D, projetor para simulação de banca de defesa.'
        }
    ],
    'criterios': [
        {'capacidade': '1. Definir escopo...', 'criterio': 'Elaborar o escopo do projeto industrial especificando objetivos, justificativa e entregáveis.', 'critico': True},
        {'capacidade': '4. Desenvolver projeto...', 'criterio': 'Desenvolver desenhos de conjunto e detalhamento mecânico em ferramentas CAD 2D/3D.', 'critico': True},
        {'capacidade': '4. Desenvolver projeto...', 'criterio': 'Construir protótipos ou simulações funcionais do projeto mecânico validando o funcionamento.', 'critico': False},
        {'capacidade': '5. Apresentar o projeto...', 'criterio': 'Apresentar oralmente e por escrito a solução técnica desenvolvida de forma fundamentada.', 'critico': True}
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
template_file = r"C:\Users\28232649810\Documents\Torneiro 2026\Modelo.docx"
output_dir = r"C:\Users\28232649810\Documents\Torneiro 2026\CT"

if not os.path.exists(output_dir):
    os.makedirs(output_dir)

generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC1 - Processos de Fabricacao Mecanica.docx"), data_uc1)
generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC2 - Programacao e Operacao CNC.docx"), data_uc2)
generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC3 - Sistemas Mecanicos.docx"), data_uc3)
generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC4 - Gestao dos Processos.docx"), data_uc4)
generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC5 - Gestao de Pessoas.docx"), data_uc5)
generate_pe(template_file, os.path.join(output_dir, "Plano de Ensino - UC6 - Projetos.docx"), data_uc6)

print("\nGeração de todos os planos em Word concluída com sucesso!")
