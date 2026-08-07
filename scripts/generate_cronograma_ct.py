import os
import sys
import datetime
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# Ensure stdout uses UTF-8
sys.stdout.reconfigure(encoding='utf-8')

# 1. Definir o calendário de aulas para o 2º Semestre de 2026 (Mon-Fri)
start_date = datetime.date(2026, 8, 3)
end_date = datetime.date(2026, 12, 18)

# Feriados, recessos e dias compensados (Mon-Fri)
holidays = {
    datetime.date(2026, 9, 7),     # Feriado Nacional - Independência
    datetime.date(2026, 10, 12),    # Feriado Nacional - Padroeira
    datetime.date(2026, 10, 15),    # Recesso - Dia do Professor
    datetime.date(2026, 10, 16),    # Recesso - Compensado (Sexta)
    datetime.date(2026, 11, 2),     # Feriado Nacional - Finados
    datetime.date(2026, 11, 20),    # Feriado - Consciência Negra
}

current = start_date
weeks = []
current_week = []
while current <= end_date:
    current_week.append(current)
    if current.weekday() == 6 or current == end_date: # Domingo ou final
        weeks.append(current_week)
        current_week = []
    current += datetime.timedelta(days=1)

# Mapear data para o índice da semana (1 a 20)
date_to_week = {}
for w_idx, week in enumerate(weeks):
    for d in week:
        date_to_week[d] = w_idx + 1

# Dicionários para guardar as datas de aulas e cargas horárias diárias de cada UC
# Cada item será: (date, hours)
uc_schedules = {
    'PFM2': [],
    'POPF2': [],
    'SME': [],
    'GPFM': [],
    'GPES': [],
    'PROJ': []
}

current = start_date
while current <= end_date:
    if current.weekday() in [0, 1, 2, 3, 4] and current not in holidays:
        w_num = date_to_week[current]
        day_w = current.weekday() # 0=Mon, 1=Tue, 2=Wed, 3=Thu, 4=Fri
        
        if w_num <= 10:
            # Horário 1 (Semanas 1 a 10)
            if day_w == 0:   # Segunda
                uc_schedules['PROJ'].append((current, 1.5))
                uc_schedules['GPFM'].append((current, 2.25))
            elif day_w == 1: # Terça
                uc_schedules['PFM2'].append((current, 1.5))
                uc_schedules['POPF2'].append((current, 2.25))
            elif day_w == 2: # Quarta
                uc_schedules['POPF2'].append((current, 2.25))
                uc_schedules['SME'].append((current, 1.5))
            elif day_w == 3: # Quinta
                uc_schedules['SME'].append((current, 1.5))
                uc_schedules['GPES'].append((current, 2.25))
            elif day_w == 4: # Sexta
                uc_schedules['PROJ'].append((current, 1.5))
                uc_schedules['GPFM'].append((current, 2.25))
        else:
            # Horário 2 (Semanas 11 a 20)
            if day_w == 0:   # Segunda
                uc_schedules['SME'].append((current, 1.5))
            elif day_w == 1: # Terça
                uc_schedules['PFM2'].append((current, 1.5))
                uc_schedules['GPES'].append((current, 2.25))
            elif day_w == 2: # Quarta
                uc_schedules['POPF2'].append((current, 2.25))
            elif day_w == 3: # Quinta
                uc_schedules['PROJ'].append((current, 1.5))
                uc_schedules['GPFM'].append((current, 2.25))
            elif day_w == 4: # Sexta
                uc_schedules['PROJ'].append((current, 1.5))
                uc_schedules['GPFM'].append((current, 2.25))
                
    current += datetime.timedelta(days=1)

print("--- Resumo de Aulas Simuladas ---")
for k, v in uc_schedules.items():
    tot = sum(h for d, h in v)
    print(f"{k}: {len(v)} dias de aula, Carga Horária Total: {tot}h")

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

def generate_excel_schedule(template_path, output_path, uc_name, class_data):
    wb = load_workbook(template_path)
    ws = wb.active
    ws.title = "Cronograma - UC"
    
    # Preencher cabeçalho
    safe_set_value(ws, 3, 20, "Técnico em Fabricação Mecânica") # T3 is Course
    safe_set_value(ws, 5, 2, "Unidade curricular: ")
    safe_set_value(ws, 5, 3, uc_name)
    safe_set_value(ws, 5, 17, "2º Semestre / 2026") # Q5
    
    # AI5 e AT5: datas do período letivo da UC
    if class_data:
        start_dt = class_data[0][0]
        end_dt = class_data[-1][0]
        safe_set_value(ws, 5, 35, start_dt) # AI5
        safe_set_value(ws, 5, 46, end_dt)   # AT5
    safe_set_value(ws, 5, 34, "Início Previsto:")
    safe_set_value(ws, 5, 45, "Término Previsto:")
    
    # Limpar Column B, C e D das linhas de dados 13 a 45
    for r in range(13, 46):
        safe_set_value(ws, r, 2, None)
        safe_set_value(ws, r, 3, None)
        safe_set_value(ws, r, 4, None)
        
    # Definir Assuntos específicos por UC
    uc_topics = {
        'PFM2': [
            "Conformação Mecânica: Fundamentos e Forjamento a Quente/Frio",
            "Processo de Laminação de Metais: Equipamentos e Parâmetros",
            "Processos de Extrusão e Trefilação de Perfis e Fios",
            "Processos de Estampagem de Chapas: Corte, Dobra e Repuxo",
            "Metalurgia do Pó: Mistura, Compactação e Sinterização",
            "Processos de Fundição em Areia e Coquilha: Moldagem e Vazamento",
            "Soldagem por Eletrodo Revestido: Equipamentos e Parâmetros",
            "Soldagem MIG/MAG e TIG: Gases de Proteção e Técnica de Deposição",
            "Tratamentos Térmicos: Recozimento, Têmpera e Revenimento de Aços",
            "Tratamentos Superficiais: Cementação, Nitretação e Galvanoplastia"
        ],
        'POPF2': [
            "Introdução à Tecnologia CNC e Sistemas de Coordenadas (Absolutas/Incrementais)",
            "Estrutura de Programação Manual ISO: Funções Preparatórias G e Miscelâneas M",
            "Geometria e Fixação de Ferramentas: Suportes, Pastilhas e Padrão ISO",
            "Modelamento CAD 3D de Componentes e Estruturas de Peças",
            "Geração de Caminhos de Ferramenta em Software CAM (Usinagem 2D e 3D)",
            "Pós-processamento e Transmissão de Programas G-Code para Máquinas",
            "Setup Físico do Torno e Centro de Usinagem CNC: Placas, Garras e Dispositivos",
            "Referenciamento de Peça (Zero-Peça G54) e Preset de Ferramentas",
            "Execução Prática, Simulação e Try Out de Programas em Modo Single Block",
            "Controle Dimensional no CNC, Ajuste de Corretores de Desgaste e Qualidade"
        ],
        'SME': [
            "Elementos de Fixação: Parafusos, Porcas, Arruelas e Chavetas",
            "Elementos de Transmissão: Engrenagens, Correias, Polias e Correntes",
            "Elementos de Apoio e Elásticos: Rolamentos, Mancais, Guias e Molas",
            "Sistemas de Vedação e Lubrificação Industrial: Óleos, Graxas e Retentores",
            "Técnicas de Alinhamento de Eixos por Relógio Comparador (Angular e Radial)",
            "Sistemas Pneumáticos: Compressores, Filtros e Reguladores de Pressão",
            "Válvulas Direcionais e Atuadores Pneumáticos: Simbologia e Funcionamento",
            "Sistemas Hidráulicos: Bombas, Reservatórios e Motores Hidráulicos",
            "Montagem e Diagnóstico de Falhas em Circuitos Hidráulicos Industriais",
            "Planejamento de Manutenção Corretiva e Preventiva em Sistemas Mecânicos"
        ],
        'GPFM': [
            "Evolução dos Sistemas de Produção: Artesanal, Fordista, Enxuto e Indústria 4.0",
            "Estrutura Organizacional da Empresa: Departamentalização e Fluxogramas",
            "Leiaute Fabril: Tipos, Otimização de Espaço e Fluxo de Materiais",
            "Estudo de Tempos e Cronoanálise: Determinação de Ritmo e Fadiga",
            "Cálculo do Tempo Padrão de Fabricação e Balanceamento de Linha",
            "Planejamento e Controle da Produção (PCP): Carga de Máquinas e Lead Time",
            "Custos Industriais: Custos Fixos, Variáveis, Diretos e Indiretos",
            "Formação de Preço de Venda, Margem de Contribuição e Ponto de Equilíbrio",
            "Controle Estatístico de Processo (CEP): Cartas de Controle por Variável (X-R)",
            "Cálculo de Capabilidade de Processo (Cp/Cpk) e Análise de Desperdício"
        ],
        'GPES': [
            "Administração do Tempo: Planejamento Diário, Prioridades e Ferramentas",
            "Estilos de Liderança: Autocrática, Democrática e Liberal",
            "Dinâmica de Equipes de Trabalho: Cooperação, Comprometimento e Sinergia",
            "Teorias Motivacionais: Pirâmide de Maslow e Fatores de Herzberg",
            "Resolução de Conflitos: Métodos de Evasão, Harmonização e Negociação",
            "Técnicas de Comunicação Assertiva, Empatia e Feedback Estruturado",
            "Levantamento de Necessidades de Treinamento (LNT) nas Organizações",
            "Planejamento e Execução de Programas de Capacitação e Desenvolvimento",
            "Legislação Trabalhista: Formas de Contratação e Direitos Básicos",
            "Controle de Jornada de Trabalho, Horas Extras, Descanso e CLT"
        ],
        'PROJ': [
            "Metodologia do Trabalho Científico (Normas ABNT) e Relatórios",
            "Concepção do Projeto: Definição de Objetivos, Escopo e Justificativa",
            "Pesquisa de Anterioridade e Patentes na Base do INPI",
            "Estudo de Viabilidade Funcional, Técnica e Econômica do Projeto",
            "Planejamento do Cronograma, Alocação de Recursos Humanos e Materiais",
            "Determinação de Custos de Desenvolvimento e Aquisição de Componentes",
            "Desenho Mecânico CAD 3D de Componentes e Detalhamento Técnico",
            "Montagem Virtual, Análise de Interferência e Simulação Estrutural",
            "Execução Física: Construção de Protótipos ou Sistematização de Resultados",
            "Testes de Funcionamento, Elaboração de Relatório Final e Defesa do Projeto"
        ]
    }
    
    # Identificar a chave de UC com base no nome
    uc_key = None
    for k in uc_schedules.keys():
        if k in output_path:
            uc_key = k
            break
            
    topics = uc_topics[uc_key]
    for idx, desc in enumerate(topics):
        row_idx = 13 + idx * 3
        safe_set_value(ws, row_idx, 2, desc)
        safe_set_value(ws, row_idx, 4, f"=SUM(E{row_idx}:BT{row_idx})")
        
    safe_set_value(ws, 46, 4, "=SUM(D13:D45)")
    
    # Preencher as colunas do cronograma
    max_cols = 96
    num_classes = len(class_data)
    prev_month = None
    
    for idx, (dt, hours) in enumerate(class_data):
        col_idx = 5 + idx
        col_letter = get_column_letter(col_idx)
        
        # Mês
        m_name = month_map[dt.month]
        if m_name != prev_month:
            safe_set_value(ws, 7, col_idx, m_name)
            prev_month = m_name
        else:
            safe_set_value(ws, 7, col_idx, None)
            
        # Data
        safe_set_value(ws, 8, col_idx, dt)
        
        # Fórmula de soma diária no topo
        safe_set_value(ws, 9, col_idx, f"=SUM({col_letter}13:{col_letter}45)")
        
        # Distribuir as horas para o tópico correspondente (10 tópicos de forma sequencial)
        topic_idx = min(9, int(idx * 10 / num_classes))
        target_row = 13 + topic_idx * 3
        safe_set_value(ws, target_row, col_idx, hours)
        
    # Limpar as colunas excedentes
    for idx in range(num_classes, max_cols - 4):
        col_idx = 5 + idx
        safe_set_value(ws, 7, col_idx, None)
        safe_set_value(ws, 8, col_idx, None)
        safe_set_value(ws, 9, col_idx, None)
        for r in range(10, 46):
            safe_set_value(ws, r, col_idx, None)
            
    wb.save(output_path)
    print(f"Cronograma salvo com sucesso em: {output_path}")

# DEFINIÇÃO DOS NOMES E CAMINHOS FINAIS
template_file = r"C:\Users\28232649810\Documents\Torneiro 2026\Modelo de cronograma.xlsx"
output_dir = r"C:\Users\28232649810\Documents\Torneiro 2026\CT"

uc_names_map = {
    'PFM2': "Processos de Fabricação Mecânica",
    'POPF2': "Programação e Operação dos Processos de Fabricação",
    'SME': "Sistemas Mecânicos",
    'GPFM': "Gestão dos Processos de Fabricação Mecânica",
    'GPES': "Gestão de Pessoas",
    'PROJ': "Projetos"
}

for k, val_name in uc_names_map.items():
    out_file = os.path.join(output_dir, f"Cronograma - UC_{k} - {val_name.replace(' ', ' ')}.xlsx")
    generate_excel_schedule(template_file, out_file, val_name, uc_schedules[k])

print("\nGeração de todos os cronogramas em Excel concluída com sucesso!")
