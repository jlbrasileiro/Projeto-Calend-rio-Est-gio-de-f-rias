import calendar
from datetime import date, timedelta
from io import BytesIO
from typing import List, Optional, Dict
from pydantic import BaseModel, Field
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image
import os


class ConfigCalendario(BaseModel):
    ano: int
    
    # Inícios dos trimestres (inserção manual - usuário controla totalmente)
    inicio_trimestre_1_noturno: Optional[date] = None
    inicio_trimestre_1_weekend: Optional[date] = None
    inicio_trimestre_2_noturno: Optional[date] = None
    inicio_trimestre_2_weekend: Optional[date] = None
    inicio_trimestre_3_noturno: Optional[date] = None
    inicio_trimestre_3_weekend: Optional[date] = None
    inicio_trimestre_4_noturno: Optional[date] = None
    inicio_trimestre_4_weekend: Optional[date] = None
    
    # Feriados e recessos
    feriados_extras: List[date] = Field(default_factory=list)
    feriados_estaduais: List[date] = Field(default_factory=list)
    feriados_municipais: List[date] = Field(default_factory=list)
    recessos: List[date] = Field(default_factory=list)
    
    # PRR - Prazo final para regularização rematrícula
    prr_trimestre_1: Optional[date] = None
    prr_trimestre_2: Optional[date] = None
    prr_trimestre_3: Optional[date] = None
    prr_trimestre_4: Optional[date] = None
    
    # PREMO - Processamento da remoção da pré-matrícula ociosa
    premo_trimestre_1: Optional[date] = None
    premo_trimestre_2: Optional[date] = None
    premo_trimestre_3: Optional[date] = None
    premo_trimestre_4: Optional[date] = None
    
    # FPL - Fechamento período letivo
    fpl_trimestre_1: Optional[date] = None
    fpl_trimestre_2: Optional[date] = None
    fpl_trimestre_3: Optional[date] = None
    fpl_trimestre_4: Optional[date] = None
    
    # AA - Acompanhamento Acadêmico (início)
    aa_trimestre_1: Optional[date] = None
    aa_trimestre_2: Optional[date] = None
    aa_trimestre_3: Optional[date] = None
    aa_trimestre_4: Optional[date] = None
    
    # PF - Processamento da formatura
    pf_trimestre_1: Optional[date] = None
    pf_trimestre_2: Optional[date] = None
    pf_trimestre_3: Optional[date] = None
    pf_trimestre_4: Optional[date] = None
    
    # FAA - Finalização Acompanhamento Acadêmico
    faa_trimestre_1: Optional[date] = None
    faa_trimestre_2: Optional[date] = None
    faa_trimestre_3: Optional[date] = None
    faa_trimestre_4: Optional[date] = None
    
    # PJ - Processamento do jubilamento
    pj_trimestre_1: Optional[date] = None
    pj_trimestre_2: Optional[date] = None
    pj_trimestre_3: Optional[date] = None
    pj_trimestre_4: Optional[date] = None
    
    # QP - Prazo finalização do Quiz de Piágio
    qp_trimestre_1: Optional[date] = None
    qp_trimestre_2: Optional[date] = None
    qp_trimestre_3: Optional[date] = None
    qp_trimestre_4: Optional[date] = None
    
    # PAS - Processamento da atualização de série
    pas_trimestre_1: Optional[date] = None
    pas_trimestre_2: Optional[date] = None
    pas_trimestre_3: Optional[date] = None
    pas_trimestre_4: Optional[date] = None
    
    # PCOT - Prazo conferência das ofertas de turmas próximo trimestre
    pcot_trimestre_1: Optional[date] = None
    pcot_trimestre_2: Optional[date] = None
    pcot_trimestre_3: Optional[date] = None
    pcot_trimestre_4: Optional[date] = None
    
    # IPR - Início processamento rematrícula
    ipr_trimestre_1: Optional[date] = None
    ipr_trimestre_2: Optional[date] = None
    ipr_trimestre_3: Optional[date] = None
    ipr_trimestre_4: Optional[date] = None
    
    # FPR - Finalização do processamento rematrícula
    fpr_trimestre_1: Optional[date] = None
    fpr_trimestre_2: Optional[date] = None
    fpr_trimestre_3: Optional[date] = None
    fpr_trimestre_4: Optional[date] = None
    
    logo_path: Optional[str] = None


CORES = {
    "TITULO": "F2F2F2",      # Cinza claro (Fundo Mês)
    "F": "D3D3D3",           # Cinza (Feriado Nacional)
    "FE": "D3D3D3",          # Cinza (Feriado Escolar)
    "R": "D3D3D3",           # Cinza (Recesso)
    "W": "F8CBAD",           # Laranja/Salmão claro (Weekend)
    "PS": "D3D3D3",          # Cinza (Prova)
    "INICIO": "2D5016",      # Verde bem escuro (Início Aulas Noturno)
    "BRANCO": "FFFFFF",
    # Prazos Processo Rematrícula (cores exatas da foto)
    "PRR": "002F5A",         # Azul muito escuro/Navy (Prazo final regularização)
    "PREMO": "8B7BA8",       # Roxo acinzentado (Processamento remoção)
    "FT": "FFFF00",          # Amarelo brilhante (Finalização turmas)
    "FPL": "FF8C00",         # Laranja forte (Fechamento período)
    "AA": "00BFFF",          # Azul claro/Cyan (Acompanhamento Acadêmico)
    "PF": "FF1493",          # Magenta/Fúcsia (Processamento formatura)
    "FAA": "BA55D3",         # Roxo médio (Finalização Acompanhamento)
    "PJ": "F5DEB3",          # Bege/Trigo (Processamento jubilamento)
    "QP": "ADD8E6",          # Azul pálido (Quiz Piágio)
    "PAS": "20B2AA",         # Ciano/Turquesa (Atualização série)
    "PCOT": "DB7093",        # Rosa/Violeta (Conferência ofertas)
    "IPR": "006B54",         # Verde escuro/Teal (Processamento rematrícula)
    "FPR": "7CFC00",         # Verde claro/Lawn green (Finalização processamento)
    "PEC": "FFB6C1",         # Rosa salmão claro (Comunicado docentes)
    "ERN": "8B0000",         # Vermelho muito escuro/Marrom (Encerramento Noturno)
    "TERMINO": "8B0000"      # Vermelho escuro (Encerramento Trimestre)
}

FONTES = {
    "TITULO": Font(bold=True, name='Arial', size=10),
    "DIA_SEMANA": Font(bold=True, name='Arial', size=8),
    "NUMERO": Font(name='Arial', size=8),
    "SIGLA": Font(bold=True, name='Arial', size=7)
}

BORDA = Border(
    left=Side(style='thin', color='BFBFBF'), 
    right=Side(style='thin', color='BFBFBF'), 
    top=Side(style='thin', color='BFBFBF'), 
    bottom=Side(style='thin', color='BFBFBF')
)

ALIGN = Alignment(horizontal='center', vertical='center')


def calcular_segunda_valida(data_base: date, feriados: List[date]) -> date:
    """Calcula próxima segunda-feira válida (não feriado). Se for feriado, usa terça."""
    # Se data_base já é segunda-feira
    if data_base.weekday() == 0:  # 0 = segunda
        if data_base in feriados:
            return data_base + timedelta(days=1)  # Usa terça
        return data_base
    
    # Encontra próxima segunda-feira
    dias_ate_segunda = (7 - data_base.weekday()) % 7
    proxima_segunda = data_base + timedelta(days=dias_ate_segunda)
    
    # Se segunda for feriado, usa terça
    if proxima_segunda in feriados:
        return proxima_segunda + timedelta(days=1)
    return proxima_segunda


def calcular_fim_de_semana_valido(data_base: date, feriados: List[date]) -> tuple:
    """Calcula próximo fim de semana (sexta-sábado) após data_base com regras de feriado."""
    # Encontra próximo sábado (dia da semana = 5)
    dias_ate_sabado = (5 - data_base.weekday()) % 7
    if dias_ate_sabado == 0:
        dias_ate_sabado = 7
    sabado = data_base + timedelta(days=dias_ate_sabado)
    
    # Sexta é o dia anterior ao sábado
    sexta = sabado - timedelta(days=1)
    
    # Verifica feriados
    sexta_feriado = sexta in feriados
    sabado_feriado = sabado in feriados
    
    # Se ambos são feriados, pula para próximo fim de semana
    if sexta_feriado and sabado_feriado:
        return calcular_fim_de_semana_valido(sabado, feriados)
    
    # Se sábado é feriado mas sexta não, marca só sexta
    if sabado_feriado and not sexta_feriado:
        return (sexta, None)
    
    # Se sexta é feriado mas sábado não, marca só sábado
    if sexta_feriado and not sabado_feriado:
        return (None, sabado)
    
    # Se nenhum é feriado, marca os dois
    return (sexta, sabado)


def calcular_pascoa(ano: int) -> date:
    """Calcula a data da Páscoa (algoritmo de Meeus)."""
    a = ano % 19
    b = ano // 100
    c = ano % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = ((h + l - 7 * m + 114) % 31) + 1
    return date(ano, mes, dia)


def calcular_feriados_nacionais(ano: int) -> List[date]:
    """Retorna feriados nacionais (fixos + móveis) para o ano informado."""
    feriados = set()
    feriados_fixos = [
        (1, 1),   # Confraternização Universal
        (4, 21),  # Tiradentes
        (5, 1),   # Dia do Trabalho
        (9, 7),   # Independência
        (10, 12), # Nossa Senhora Aparecida
        (11, 2),  # Finados
        (11, 15), # Proclamação da República
        (12, 25), # Natal
    ]
    for mes, dia in feriados_fixos:
        feriados.add(date(ano, mes, dia))

    pascoa = calcular_pascoa(ano)
    feriados_moveis = [
        pascoa - timedelta(days=48),  # Segunda de Carnaval
        pascoa - timedelta(days=47),  # Terça de Carnaval
        pascoa - timedelta(days=2),   # Sexta-feira Santa
        pascoa,                       # Páscoa (nem sempre é feriado nacional, mas mantemos)
        pascoa + timedelta(days=60),  # Corpus Christi
    ]
    feriados.update(feriados_moveis)
    return sorted(feriados)


def calcular_proximo_dia_util(data_base: date, feriados: set) -> date:
    """Move data para próximo dia útil se cair em feriado, recesso ou fim de semana."""
    data_tmp = data_base
    while data_tmp in feriados or data_tmp.weekday() in (5, 6):  # sábado=5, domingo=6
        data_tmp += timedelta(days=1)
    return data_tmp


def calcular_primeira_quarta_trimestre(data_base: date, feriados: set) -> date:
    """Calcula a primeira quarta-feira útil do mês/trimestre em que data_base está."""
    # Começar no primeiro dia do mês
    primeiro_dia = date(data_base.year, data_base.month, 1)
    
    # Encontrar a primeira quarta-feira do mês
    dias_ate_quarta = (2 - primeiro_dia.weekday()) % 7
    if dias_ate_quarta == 0:
        quarta = primeiro_dia
    else:
        quarta = primeiro_dia + timedelta(days=dias_ate_quarta)
    
    # Se for feriado ou fim de semana, avança para próximo dia útil
    while quarta in feriados or quarta.weekday() in (5, 6):
        quarta += timedelta(days=1)
    
    return quarta


def calcular_ps_e_terminos(data_inicio_noturno: date, feriados: set) -> tuple:
    """
    Calcula términos (quinta noturno, sexta-sábado weekend) e PS (4 dias úteis).
    
    Sequência:
    - 14 dias antes: quinta, sexta, sábado (encerramento trimestre anterior)
    - 7 dias antes: segunda a quinta+ (PS - 4 dias úteis)
    - 0 dias: início do novo trimestre
    
    Retorna: (lista_ps_dates, data_encerramento_noturno, [data_sexta_encerramento, data_sabado_encerramento])
    """
    # Encontrar segunda da semana anterior (calcular quantos dias voltar)
    dias_para_segunda = data_inicio_noturno.weekday()
    if dias_para_segunda == 0:  # é segunda, volta para segunda anterior
        dias_para_segunda = 7
    
    # Segunda da semana anterior (PS começa aqui)
    segunda_semana_ps = data_inicio_noturno - timedelta(days=dias_para_segunda)
    
    # Semana de encerramento é 7 dias antes da semana de PS
    segunda_semana_encerramento = segunda_semana_ps - timedelta(days=7)
    
    # Término noturno: quinta da semana de encerramento (segunda + 3 dias)
    quinta_termino = segunda_semana_encerramento + timedelta(days=3)
    
    # Término weekend: sexta-sábado mesma semana (segunda + 4 e 5 dias)
    sexta_termino = segunda_semana_encerramento + timedelta(days=4)
    sabado_termino = segunda_semana_encerramento + timedelta(days=5)
    
    # PS: 4 dias úteis a partir de segunda (semana de PS), pulando feriados e fins de semana
    ps_dates = []
    data_tmp = segunda_semana_ps
    dias_contados = 0
    
    while dias_contados < 4:
        # Pula sábado (5) e domingo (6)
        if data_tmp.weekday() in (5, 6):
            data_tmp += timedelta(days=1)
            continue
        
        # Se não é feriado, conta como dia útil de PS
        if data_tmp not in feriados:
            ps_dates.append(data_tmp)
            dias_contados += 1
        
        data_tmp += timedelta(days=1)
    
    return ps_dates, quinta_termino, [sexta_termino, sabado_termino]


def gerar_eventos(config: ConfigCalendario) -> Dict[date, dict]:
    eventos: Dict[date, dict] = {}
    ano = config.ano

    def registrar_evento(dt: date, cod: str, cor: str):
        """Registra evento. Feriados e recessos sempre sobrescrevem outros eventos."""
        if cod in {"F", "FE", "R"}:
            eventos[dt] = {"cod": cod, "cor": cor}
        elif dt not in eventos:
            eventos[dt] = {"cod": cod, "cor": cor}

    # Feriados nacionais (fixos + móveis) para ano-1, ano e ano+1
    lista_feriados = set()
    for y in [ano-1, ano, ano+1]:
        for dt in calcular_feriados_nacionais(y):
            registrar_evento(dt, "F", CORES["F"])
            lista_feriados.add(dt)

    # Feriados extras (institucionais), estaduais e municipais
    for f_extra in config.feriados_extras:
        registrar_evento(f_extra, "FE", CORES["FE"])
        lista_feriados.add(f_extra)

    for f_estadual in config.feriados_estaduais:
        registrar_evento(f_estadual, "F", CORES["F"])
        lista_feriados.add(f_estadual)

    for f_municipal in config.feriados_municipais:
        registrar_evento(f_municipal, "F", CORES["F"])
        lista_feriados.add(f_municipal)

    # Recessos
    for recesso in config.recessos:
        registrar_evento(recesso, "R", CORES["R"])
        lista_feriados.add(recesso)

    # Inícios de trimestres (INSERÇÃO MANUAL)
    inicios_trimestres = [
        (config.inicio_trimestre_1_noturno, "N"),
        (config.inicio_trimestre_1_weekend, "W"),
        (config.inicio_trimestre_2_noturno, "N"),
        (config.inicio_trimestre_2_weekend, "W"),
        (config.inicio_trimestre_3_noturno, "N"),
        (config.inicio_trimestre_3_weekend, "W"),
        (config.inicio_trimestre_4_noturno, "N"),
        (config.inicio_trimestre_4_weekend, "W"),
    ]
    
    for data_inicio, tipo in inicios_trimestres:
        if data_inicio:
            cor = CORES["INICIO"] if tipo == "N" else CORES["W"]
            registrar_evento(data_inicio, tipo, cor)
            lista_feriados.add(data_inicio)
            
            # Início do WEEKEND: preenche sexta e sábado
            if tipo == "W":
                # Se começar na sexta (weekday=4), preenche sábado também
                if data_inicio.weekday() == 4:  # Sexta
                    sabado = data_inicio + timedelta(days=1)
                    registrar_evento(sabado, "W", CORES["W"])
                    lista_feriados.add(sabado)
                # Se começar no sábado (weekday=5), preenche sexta também (só se não for feriado)
                elif data_inicio.weekday() == 5:  # Sábado
                    sexta = data_inicio - timedelta(days=1)
                    if sexta not in lista_feriados:
                        registrar_evento(sexta, "W", CORES["W"])
                        lista_feriados.add(sexta)
                
                # Finalização das turmas (FT) na terça-feira após WEEKEND
                delta = 4 if data_inicio.weekday() == 4 else 3
                ft_date = data_inicio + timedelta(days=delta)
                # Se cair em feriado/recesso/fim de semana, move para próximo dia útil
                ft_date = calcular_proximo_dia_util(ft_date, lista_feriados)
                registrar_evento(ft_date, "FT", CORES["FT"])
    
    # PEC: Prazo comunicado docentes - primeira quarta-feira útil do mês de cada trimestre
    inicios_noturno = [
        config.inicio_trimestre_1_noturno,
        config.inicio_trimestre_2_noturno,
        config.inicio_trimestre_3_noturno,
        config.inicio_trimestre_4_noturno,
    ]
    
    for inicio_n in inicios_noturno:
        if inicio_n:
            pec_date = calcular_primeira_quarta_trimestre(inicio_n, lista_feriados)
            registrar_evento(pec_date, "PEC", CORES["PEC"])
    
    # PS e Términos: Prova Substitutiva (4 dias úteis) + Encerramento Trimestre
    # Trimestres 1, 2, 3: lógica normal (encerramento 2 semanas antes do trimestre seguinte)
    for i, inicio_n in enumerate(inicios_noturno[:-1]):  # Exclui o último trimestre
        if inicio_n:
            ps_dates, quinta_termino_n, lista_termino_w = calcular_ps_e_terminos(inicio_n, lista_feriados)
            
            # Registrar PS (4 datas)
            for ps_date in ps_dates:
                registrar_evento(ps_date, "PS", CORES["PS"])
            
            # Registrar encerramento noturno (quinta)
            quinta_termino_n = calcular_proximo_dia_util(quinta_termino_n, lista_feriados)
            registrar_evento(quinta_termino_n, "N", CORES["TERMINO"])
            
            # Registrar encerramento weekend (sexta-sábado)
            sexta_termino, sabado_termino = lista_termino_w
            sexta_termino = calcular_proximo_dia_util(sexta_termino, lista_feriados)
            registrar_evento(sexta_termino, "W", CORES["TERMINO"])
            
            if sabado_termino not in lista_feriados:
                registrar_evento(sabado_termino, "W", CORES["TERMINO"])
    
    # Último trimestre (4º): encerramento antes do Natal (25 dez)
    # 2 semanas antes do Natal: encerramento (quinta, sexta, sábado)
    # 1 semana antes do Natal: PS (4 dias úteis)
    natal = date(config.ano, 12, 25)
    
    # Segunda da semana do Natal
    dias_para_segunda = natal.weekday()
    if dias_para_segunda == 0:
        dias_para_segunda = 7
    segunda_semana_natal = natal - timedelta(days=dias_para_segunda)
    
    # Segunda da semana ANTERIOR ao Natal (onde vai PS)
    segunda_semana_ps = segunda_semana_natal - timedelta(days=7)
    
    # Segunda 2 semanas antes (encerramento)
    segunda_encerramento = segunda_semana_natal - timedelta(days=14)
    
    # Encerramento: quinta, sexta, sábado da semana 2 semanas antes
    quinta_enc_4 = segunda_encerramento + timedelta(days=3)
    sexta_enc_4 = segunda_encerramento + timedelta(days=4)
    sabado_enc_4 = segunda_encerramento + timedelta(days=5)
    
    # Registrar encerramento do 4º trimestre
    quinta_enc_4 = calcular_proximo_dia_util(quinta_enc_4, lista_feriados)
    registrar_evento(quinta_enc_4, "N", CORES["TERMINO"])
    
    sexta_enc_4 = calcular_proximo_dia_util(sexta_enc_4, lista_feriados)
    registrar_evento(sexta_enc_4, "W", CORES["TERMINO"])
    
    if sabado_enc_4 not in lista_feriados:
        registrar_evento(sabado_enc_4, "W", CORES["TERMINO"])
    
    # PS da semana anterior ao Natal (4 dias úteis começando segunda)
    ps_dates_4 = []
    data_tmp = segunda_semana_ps
    dias_contados = 0
    while dias_contados < 4:
        if data_tmp.weekday() in (5, 6):
            data_tmp += timedelta(days=1)
            continue
        if data_tmp not in lista_feriados:
            ps_dates_4.append(data_tmp)
            dias_contados += 1
        data_tmp += timedelta(days=1)
    
    for ps_date in ps_dates_4:
        registrar_evento(ps_date, "PS", CORES["PS"])
    
    # Registrar eventos manuais (tabela Eventos × Trimestres)
    eventos_manuais = [
        ("PRR", [config.prr_trimestre_1, config.prr_trimestre_2, config.prr_trimestre_3, config.prr_trimestre_4]),
        ("PREMO", [config.premo_trimestre_1, config.premo_trimestre_2, config.premo_trimestre_3, config.premo_trimestre_4]),
        ("FPL", [config.fpl_trimestre_1, config.fpl_trimestre_2, config.fpl_trimestre_3, config.fpl_trimestre_4]),
        ("AA", [config.aa_trimestre_1, config.aa_trimestre_2, config.aa_trimestre_3, config.aa_trimestre_4]),
        ("PF", [config.pf_trimestre_1, config.pf_trimestre_2, config.pf_trimestre_3, config.pf_trimestre_4]),
        ("FAA", [config.faa_trimestre_1, config.faa_trimestre_2, config.faa_trimestre_3, config.faa_trimestre_4]),
        ("PJ", [config.pj_trimestre_1, config.pj_trimestre_2, config.pj_trimestre_3, config.pj_trimestre_4]),
        ("QP", [config.qp_trimestre_1, config.qp_trimestre_2, config.qp_trimestre_3, config.qp_trimestre_4]),
        ("PAS", [config.pas_trimestre_1, config.pas_trimestre_2, config.pas_trimestre_3, config.pas_trimestre_4]),
        ("PCOT", [config.pcot_trimestre_1, config.pcot_trimestre_2, config.pcot_trimestre_3, config.pcot_trimestre_4]),
        ("IPR", [config.ipr_trimestre_1, config.ipr_trimestre_2, config.ipr_trimestre_3, config.ipr_trimestre_4]),
        ("FPR", [config.fpr_trimestre_1, config.fpr_trimestre_2, config.fpr_trimestre_3, config.fpr_trimestre_4]),
    ]
    
    for cod_evt, datas_trimestres in eventos_manuais:
        for dt in datas_trimestres:
            if dt:
                registrar_evento(dt, cod_evt, CORES[cod_evt])

    return eventos


def desenhar_bloco_horizontal(ws, lista_meses, linha_base, col_base, eventos):
    cal = calendar.Calendar(firstweekday=6) # 6 = Domingo
    passo_coluna = 8 # 7 dias + 1 vazia
    
    for i, (ano_m, mes_m) in enumerate(lista_meses):
        col_ini = col_base + (i * passo_coluna)
        
        # Nome do Mês
        nome = calendar.month_name[mes_m].upper()
        if mes_m == 1 or mes_m == 12: nome += f" {ano_m}"
        
        c = ws.cell(row=linha_base, column=col_ini)
        c.value = nome
        c.font = FONTES["TITULO"]
        c.alignment = ALIGN
        c.border = BORDA
        c.fill = PatternFill(start_color=CORES["TITULO"], end_color=CORES["TITULO"], fill_type="solid")
        
        # Mescla 7 colunas
        ws.merge_cells(start_row=linha_base, start_column=col_ini, 
                       end_row=linha_base, end_column=col_ini+6)

    dias_sem = ['D', 'S', 'T', 'Q', 'Q', 'S', 'S']
    row_sem = linha_base + 1
    for i, _ in enumerate(lista_meses):
        col_ini = col_base + (i * passo_coluna)
        for j, dia in enumerate(dias_sem):
            c = ws.cell(row=row_sem, column=col_ini + j)
            c.value = dia
            c.font = FONTES["DIA_SEMANA"]
            c.alignment = ALIGN
            c.border = BORDA
            # Coluna de domingo (j=0) com fundo preto e texto branco
            if j == 0:
                c.fill = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
                c.font = Font(bold=True, name='Arial', size=8, color='FFFFFF')

    row_cursor = linha_base + 2
    max_semanas = 6 
    
    # Prepara matrizes de datas
    matrizes = [cal.monthdayscalendar(a, m) for a, m in lista_meses]
    
    for sem_idx in range(max_semanas):
        # Linha N: Números
        # Linha N+1: Siglas (Eventos)
        
        for mes_idx, matriz in enumerate(matrizes):
            col_ini = col_base + (mes_idx * passo_coluna)
            semana = matriz[sem_idx] if sem_idx < len(matriz) else [0]*7
            
            for dia_idx, dia_num in enumerate(semana):
                c_num = ws.cell(row=row_cursor, column=col_ini + dia_idx)
                c_cod = ws.cell(row=row_cursor+1, column=col_ini + dia_idx)
                
                c_num.border = BORDA
                c_cod.border = BORDA
                c_num.alignment = ALIGN
                c_cod.alignment = ALIGN
                
                if dia_num != 0:
                    # Preenche Número
                    c_num.value = dia_num
                    c_num.font = FONTES["NUMERO"]
                    
                    # Se for domingo (dia_idx == 0), pinta preto com texto branco
                    if dia_idx == 0:
                        c_num.fill = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
                        c_num.font = Font(name='Arial', size=8, color='FFFFFF')
                        c_cod.fill = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
                        c_cod.font = Font(bold=True, name='Arial', size=7, color='FFFFFF')
                    
                    # Verifica se tem evento na data
                    dt = date(lista_meses[mes_idx][0], lista_meses[mes_idx][1], dia_num)
                    evt = eventos.get(dt)
                    
                    if evt:
                        cod_evt = evt.get("cod")
                        # Apenas FT, PEC e eventos manuais não exibem texto; mantêm apenas a cor
                        eventos_sem_texto = {"FT", "PEC", "PRR", "PREMO", "FPL", "AA", "PF", "FAA", "PJ", "QP", "PAS", "PCOT", "IPR", "FPR"}
                        if cod_evt and cod_evt not in eventos_sem_texto:
                            c_cod.value = cod_evt
                        c_cod.font = FONTES["SIGLA"]
                        if "cor" in evt:
                            fill = PatternFill(start_color=evt["cor"], end_color=evt["cor"], fill_type="solid")
                            c_num.fill = fill
                            c_cod.fill = fill
                            # Se for domingo com evento, mantém o fundo colorido mas preserva se era domingo
                            if dia_idx == 0:
                                c_num.font = Font(name='Arial', size=8, color='FFFFFF')
        
        row_cursor += 2 # Pula a linha de código para a próxima semana


def construir_excel_memoria(config: ConfigCalendario) -> BytesIO:
    wb = Workbook()
    ws = wb.active
    ws.title = str(config.ano)
    ws.sheet_view.showGridLines = False
    
    # Locale Manual (PT-BR)
    calendar.month_name = ['', 'JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 
                           'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO']

    # --- GEOMETRIA DE COLUNAS (O Segredo do Visual) ---
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 2
    for i in range(3, 70): # C até ...
        ws.column_dimensions[get_column_letter(i)].width = 3.5

    eventos = gerar_eventos(config)

    # Adiciona logo se fornecida (ANTES de qualquer coisa)
    logo_adicionada = False
    if config.logo_path:
        logo_paths = [
            config.logo_path,  # Caminho como fornecido
            os.path.join(os.path.dirname(__file__), config.logo_path),  # Relativo ao arquivo
            os.path.join(os.getcwd(), config.logo_path),  # Relativo ao diretório atual
        ]
        
        for logo_path in logo_paths:
            if os.path.exists(logo_path):
                try:
                    img = Image(logo_path)
                    img.width = 60
                    img.height = 60
                    ws.add_image(img, 'B2')  # Logo alinhado à esquerda na linha do título
                    logo_adicionada = True
                    print(f"Logo adicionada de: {logo_path}")
                    break
                except Exception as e:
                    print(f"Erro ao adicionar logo de {logo_path}: {e}")
        
        if not logo_adicionada:
            print(f"Logo não encontrada nos caminhos: {logo_paths}")

    # Ajusta altura para alinhar logo e título na mesma linha
    ws.row_dimensions[2].height = 42

    # Título Geral
    ws.merge_cells('E2:AI2')
    ws['E2'] = f"SECRETARIA PGLS - CALENDÁRIO PRAZOS OPERACIONAIS {config.ano}"
    ws['E2'].font = Font(name='Arial', size=18, bold=True)
    ws['E2'].alignment = Alignment(horizontal='left', vertical='center')

    # BLOCO 1: DEZ(ano-1) a JUN(ano)
    meses_bloco_1 = [(config.ano-1, 12)] + [(config.ano, m) for m in range(1, 7)]
    desenhar_bloco_horizontal(ws, meses_bloco_1, linha_base=7, col_base=3, eventos=eventos)

    # BLOCO 2: JUL(ano) a JAN(ano+1)
    meses_bloco_2 = [(config.ano, m) for m in range(7, 13)] + [(config.ano+1, 1)]
    desenhar_bloco_horizontal(ws, meses_bloco_2, linha_base=22, col_base=3, eventos=eventos)

    # LEGENDA (Duas Colunas)
    linha_leg = 36
    
    # COLUNA ESQUERDA: PRAZOS PROCESSO REMATRÍCULA
    ws.cell(row=linha_leg, column=3).value = "PRAZOS PROCESSO DA REMATRÍCULA"
    ws.cell(row=linha_leg, column=3).font = FONTES["TITULO"]
    
    legendas_esquerda = [
        ("PRR", "Prazo final para regularização rematrícula (alunos)", CORES["PRR"]),
        ("PREMO", "Processamento da remoção da pré-matrícula ociosa", CORES["PREMO"]),
        ("FT", "Finalização das turmas (trimestre anterior)", CORES["FT"]),
        ("FPL", "Fechamento período letivo", CORES["FPL"]),
        ("AA", "Acompanhamento Acadêmico (início)", CORES["AA"]),
        ("PF", "Processamento da formatura", CORES["PF"]),
        ("FAA", "Finalização Acompanhamento Acadêmico", CORES["FAA"]),
        ("PJ", "Processamento do jubilamento", CORES["PJ"]),
        ("QP", "Prazo finalização do Quiz de Piágio", CORES["QP"]),
        ("PAS", "Processamento da atualização de série", CORES["PAS"]),
        ("PCOT", "Prazo final para conferência das ofertas de turmas próximo trimestre", CORES["PCOT"]),
        ("IPR", "Início processamento rematrícula (entermação, confirmação e efetivação)", CORES["IPR"]),
        ("FPR", "Finalização do processamento rematrícula", CORES["FPR"]),
        ("PEC", "Prazo para envio comunicado docentes - início trimestre", CORES["PEC"]),
    ]
    
    r = linha_leg + 2
    for sigla, desc, cor in legendas_esquerda:
        c_sig = ws.cell(row=r, column=3)
        c_sig.alignment = ALIGN
        c_sig.border = BORDA
        c_sig.fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
        
        ws.cell(row=r, column=5).value = desc
        ws.cell(row=r, column=5).font = FONTES["NUMERO"]
        r += 1

    # COLUNA DIREITA: TRIMESTRES E PERÍODOS
    col_direita = 22  # Coluna V (mais separada)
    ws.cell(row=linha_leg, column=col_direita).value = "TRIMESTRES"
    ws.cell(row=linha_leg, column=col_direita).font = FONTES["TITULO"]
    
    trimestres = [
        (f"{config.ano}/31: Janeiro até Abril", ""),
        (f"{config.ano}/32: Abril até Junho", ""),
        (f"{config.ano}/33: Julho até Setembro", ""),
        (f"{config.ano}/34: Outubro até Dezembro", ""),
    ]
    
    r_dir = linha_leg + 2
    for trim, _ in trimestres:
        ws.cell(row=r_dir, column=col_direita).value = trim
        ws.cell(row=r_dir, column=col_direita).font = FONTES["NUMERO"]
        r_dir += 1

    # SUBSEÇÃO: INÍCIO E TÉRMINO PERÍODO LETIVO
    r_dir += 1
    ws.cell(row=r_dir, column=col_direita).value = "INÍCIO E TÉRMINO PERÍODO LETIVO"
    ws.cell(row=r_dir, column=col_direita).font = FONTES["TITULO"]
    
    periodos = [
        ("N", "Início do Trimestre: Noturno", CORES["INICIO"]),
        ("W", "Início do Trimestre: Weekend", CORES["W"]),
        ("", "Encerramento do Trimestre Noturno (N) e Weekend (W)", CORES["TERMINO"]),
        ("PS", "Prova Substitutiva", CORES["PS"]),
        ("R", "Recesso", CORES["R"]),
        ("F", "Feriado", CORES["F"]),
        ("FE", "Feriado Escolar", CORES["FE"]),
    ]
    
    r_dir += 2
    for sigla, desc, cor in periodos:
        c_sig = ws.cell(row=r_dir, column=col_direita)
        c_sig.alignment = ALIGN
        c_sig.border = BORDA
        
        # Aplicar preenchimento baseado na sigla
        if sigla == "W":
            # Listras diagonais para Weekend
            c_sig.fill = PatternFill(start_color=cor, end_color='000000', fill_type="lightUp")
        elif sigla in ["PS", "R", "FE"]:
            # Quadrados brancos com texto preto
            c_sig.fill = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type="solid")
            c_sig.value = sigla
            c_sig.font = Font(bold=True, name='Arial', size=7, color='000000')
        elif sigla == "F":
            # Feriado: cinza com texto
            c_sig.fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
            c_sig.value = sigla
            c_sig.font = FONTES["SIGLA"]
        else:
            # Preenchimento sólido normal para os outros
            c_sig.fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
        
        ws.column_dimensions[chr(64 + col_direita)].width = 5  # Garante largura mínima
        
        c_desc = ws.cell(row=r_dir, column=col_direita+2)
        c_desc.value = desc
        c_desc.font = FONTES["NUMERO"]
        r_dir += 1

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output