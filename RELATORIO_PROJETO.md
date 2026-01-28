# ðŸ“… RelatÃ³rio do Projeto - CalendÃ¡rio PGLS

**Data do RelatÃ³rio:** 27 de janeiro de 2026  
**Status:** Em desenvolvimento

---

## ðŸ“‹ Estrutura do Projeto

```
Projeto Estagio ferias PGLS/
â”œâ”€â”€ app.py                    âœ… API FastAPI (Endpoint para gerar calendÃ¡rio)
â”œâ”€â”€ calendar_service.py       âœ… ServiÃ§o principal (ConstruÃ§Ã£o do Excel)
â”œâ”€â”€ gerar_calendario.py       âœ… Script de teste (Gera arquivo .xlsx)
â”œâ”€â”€ test_config.json          âœ… ConfiguraÃ§Ã£o de teste
â”œâ”€â”€ RELATORIO_PROJETO.md      ðŸ“„ Este arquivo
â””â”€â”€ __pycache__/              (Cache Python)
```

---

## ðŸŽ¯ Componentes Principais

### 1. **app.py** - API FastAPI
- **DescriÃ§Ã£o:** Servidor FastAPI que expÃµe endpoint para geraÃ§Ã£o de calendÃ¡rios
- **Endpoint Principal:** `POST /api/gerar-calendario-pgls`
- **Entrada:** Objeto `ConfigCalendario` (JSON)
- **SaÃ­da:** Arquivo Excel (.xlsx) em stream
- **Host:** 127.0.0.1:8000
- **Docs:** http://127.0.0.1:8000/docs

### 2. **calendar_service.py** - ServiÃ§o de CalendÃ¡rio
- **DescriÃ§Ã£o:** LÃ³gica principal para construÃ§Ã£o do calendÃ¡rio
- **FunÃ§Ã£o Principal:** `construir_excel_memoria(config)`
- **Classes:**
  - `ConfigCalendario`: Modelo Pydantic para validaÃ§Ã£o de entrada
- **Recursos:**
  - âœ… Sistema de cores por tipo de evento (23 cores diferentes)
  - âœ… Suporte a 4 trimestres
  - âœ… Feriados extras personalizÃ¡veis
  - âœ… Logo personalizÃ¡vel
  - âœ… FormataÃ§Ã£o avanÃ§ada com OpenPyXL

### 3. **gerar_calendario.py** - Script de Teste
- **DescriÃ§Ã£o:** Script standalone para testar a geraÃ§Ã£o de calendÃ¡rio
- **Funcionalidade:** 
  - LÃª configuraÃ§Ã£o de `test_config.json`
  - Gera arquivo `calendario_teste.xlsx`
  - Valida e exibe erros

### 4. **test_config.json** - ConfiguraÃ§Ã£o de Teste
- **Ano:** 2027
- **Trimestres:**
  - T1: 25/01/2027
  - T2: 26/04/2027
  - T3: 19/07/2027
  - T4: 11/10/2027
- **Feriados:** 8 datas cadastradas
- **Logo:** logo.png (opcional)

---

## ðŸŽ¨ Sistema de Cores Implementado

| AbreviaÃ§Ã£o | Cor | Significado |
|-----------|-----|------------|
| F | Cinza | Feriado Nacional |
| FE | Cinza | Feriado Escolar |
| R | Cinza | Recesso |
| W | Laranja | Weekend |
| PS | Cinza | Prova |
| INICIO | Verde escuro | InÃ­cio Aulas Noturno |
| PRR | Azul navy | Prazo RegularizaÃ§Ã£o |
| PREMO | Roxo | Processamento RemoÃ§Ã£o |
| FT | Amarelo | FinalizaÃ§Ã£o Turmas |
| FPL | Laranja forte | Fechamento PerÃ­odo |
| AA | Azul claro | Acompanhamento AcadÃªmico |
| PF | Magenta | Processamento Formatura |
| FAA | Roxo mÃ©dio | FinalizaÃ§Ã£o Acompanhamento |
| PJ | Bege | Processamento Jubilamento |
| QP | Azul pÃ¡lido | Quiz PlÃ¡gio |
| PAS | Turquesa | AtualizaÃ§Ã£o SÃ©rie |
| PCOT | Rosa | ConferÃªncia Ofertas |
| IPR | Verde teal | Processamento RematrÃ­cula |
| FPR | Verde claro | FinalizaÃ§Ã£o Processamento |
| PEC | Rosa salmÃ£o | Comunicado Docentes |
| ERN | Vermelho escuro | Encerramento Noturno |

---

## ðŸ“Š Fluxo de Funcionamento

```
1. Cliente envia POST com ConfigCalendario
            â†“
2. app.py recebe requisiÃ§Ã£o
            â†“
3. Valida formato JSON (Pydantic)
            â†“
4. Chama calendar_service.construir_excel_memoria()
            â†“
5. Gera arquivo Excel em memÃ³ria (BytesIO)
            â†“
6. Formata com cores, estilos, logos
            â†“
7. Retorna arquivo em stream HTTP
            â†“
8. Cliente baixa: Calendario_PGLS_2027.xlsx
```

---

## ðŸš€ Como Usar

### Teste Local (Python)
```bash
python gerar_calendario.py
```

### Iniciar Servidor
```bash
python app.py
```

### Testar via API
```bash
curl -X POST "http://127.0.0.1:8000/api/gerar-calendario-pgls" \
  -H "Content-Type: application/json" \
  -d @test_config.json \
  -o calendario.xlsx
```

---

## âœ¨ Recursos Implementados

- âœ… API FastAPI funcional
- âœ… GeraÃ§Ã£o de Excel com formataÃ§Ã£o avanÃ§ada
- âœ… Sistema de cores de 23 tipos de eventos
- âœ… Suporte a mÃºltiplos trimestres
- âœ… Feriados personalizÃ¡veis
- âœ… Logo personalizada
- âœ… Arquivo gerado em memÃ³ria (sem salvar disco)
- âœ… Streaming HTTP eficiente

---

## ðŸ”§ IntegraÃ§Ã£o com Sistema Interno

Este projeto Ã© uma **API REST** que serÃ¡ integrada ao sistema interno da empresa.

**O sistema deve:**
- âœ… Fazer chamadas HTTP POST para `http://servidor:8000/api/gerar-calendario-pgls`
- âœ… Enviar configuraÃ§Ã£o em JSON
- âœ… Receber arquivo Excel em stream
- âœ… Salvar ou enviar o arquivo conforme necessÃ¡rio

---

## ðŸ§¾ Campos de ConfiguraÃ§Ã£o (JSON)

Campos aceitos pelo endpoint `/api/gerar-calendario-pgls` e pelo script:

- `ano` (int) â€” Ano base do calendÃ¡rio.
- `data_base_trimestre_1` (date ISO) â€” Data base do 1Âº tri (usa para calcular Noturno/Weekend).
- `data_base_trimestre_2` (date ISO, opcional)
- `data_base_trimestre_3` (date ISO, opcional)
- `data_base_trimestre_4` (date ISO, opcional)
- `feriados_extras` (lista de date ISO) â€” Feriados institucionais/escolares (cor FE).
- `feriados_estaduais` (lista de date ISO) â€” Feriados estaduais (cor F).
- `feriados_municipais` (lista de date ISO) â€” Feriados municipais (cor F).
- `recessos` (lista de date ISO)  Períodos de recesso escolar (cor R).
- `logo_path` (string, opcional) â€” Caminho da logo.

Comportamentos automÃ¡ticos (sem precisar declarar no JSON):
- Noturno (N): prÃ³xima segunda vÃ¡lida apÃ³s cada data base.
- Weekend (W): sexta e sÃ¡bado calculados apÃ³s cada data base.
- FinalizaÃ§Ã£o de Turmas (FT): terÃ§a-feira imediatamente apÃ³s o inÃ­cio do Weekend (se sexta, +4 dias; se sÃ³ sÃ¡bado, +3 dias).
- Feriados nacionais (fixos e mÃ³veis) para ano-1, ano e ano+1 sÃ£o sempre carregados.

---

## âš ï¸ Potenciais Melhorias Futuras

- [ ] Banco de dados para histÃ³rico de calendÃ¡rios
- [ ] AutenticaÃ§Ã£o/AutorizaÃ§Ã£o (API Key, JWT)
- [ ] Cache de calendÃ¡rios gerados
- [ ] ExportaÃ§Ã£o em outros formatos (PDF, CSV)
- [ ] ValidaÃ§Ã£o de datas de trimestres
- [ ] Testes unitÃ¡rios e E2E
- [ ] DocumentaÃ§Ã£o OpenAPI/Swagger completa
- [ ] Logs estruturados
- [ ] Deploy em container Docker

---

**Gerado automaticamente:** 27/01/2026
## âœ¨ Recursos Implementados

### âœ… Funcionalidades Completas:
- âœ… **CÃ¡lculo de Feriados Nacionais** - Feriados fixos (1Âº, Tiradentes, Dia do Trabalho, etc.) + mÃ³veis (Carnaval, PÃ¡scoa, Corpus Christi)
- âœ… **Sistema de Eventos** - 21 tipos diferentes de eventos codificados com cores especÃ­ficas
- âœ… **CÃ¡lculo AutomÃ¡tico de Trimestres** - Segunda-feira vÃ¡lida (Noturno) e fim de semana (Weekend) para cada trimestre
- âœ… **Feriados Extras PersonalizÃ¡veis** - Permite adicionar feriados especÃ­ficos alÃ©m dos nacionais
- âœ… **GeraÃ§Ã£o de Excel (.xlsx)** - Arquivo completo com 2 blocos de calendÃ¡rio (Dez-Jun e Jul-Jan)
- âœ… **FormataÃ§Ã£o AvanÃ§ada**:
  - Cores personalizadas para cada tipo de evento
  - Fontes, bordas, alinhamento
  - Domingos com fundo preto e texto branco
  - Meses com nomes em portuguÃªs
  - Dias da semana (D, S, T, Q, Q, S, S)
- âœ… **Logo Personalizada** - Suporte para adicionar logo no cabeÃ§alho do calendÃ¡rio
- âœ… **Legenda Completa**:
  - Prazos do Processo de RematrÃ­cula (14 tipos)
  - Trimestres (31, 32, 33, 34)
  - InÃ­cio e TÃ©rmino de PerÃ­odo Letivo
- âœ… **API FastAPI** - Endpoint `/api/gerar-calendario-pgls` funcionando
- âœ… **Streaming de Arquivo** - Download direto do arquivo gerado em memÃ³ria
- âœ… **ValidaÃ§Ã£o com Pydantic** - ValidaÃ§Ã£o automÃ¡tica de entrada JSON

### ðŸ“Š Tipos de Eventos Suportados:

| Cod | DescriÃ§Ã£o | Cor |
|-----|-----------|-----|
| N | InÃ­cio Trimestre - Noturno | Verde escuro |
| W | InÃ­cio Trimestre - Weekend | Laranja/SalmÃ£o |
| F | Feriado Nacional | Cinza |
| FE | Feriado Escolar | Cinza |
| R | Recesso | Cinza |
| PS | Prova Substitutiva | Cinza |
| PRR | Prazo RegularizaÃ§Ã£o RematrÃ­cula | Azul Navy |
| PREMO | Processamento RemoÃ§Ã£o | Roxo |
| FT | FinalizaÃ§Ã£o Turmas | Amarelo |
| FPL | Fechamento PerÃ­odo | Laranja |
| AA | Acompanhamento AcadÃªmico | Azul Claro |
| PF | Processamento Formatura | Magenta |
| FAA | FinalizaÃ§Ã£o Acompanhamento | Roxo MÃ©dio |
| PJ | Processamento Jubilamento | Bege |
| QP | Quiz PlÃ¡gio | Azul PÃ¡lido |
| PAS | AtualizaÃ§Ã£o SÃ©rie | Turquesa |
| PCOT | ConferÃªncia Ofertas | Rosa |
| IPR | Processamento RematrÃ­cula | Verde Teal |
| FPR | FinalizaÃ§Ã£o Processamento | Verde Claro |
| PEC | Comunicado Docentes | Rosa SalmÃ£o |
| ERN | Encerramento Noturno | Vermelho Escuro |

## âš ï¸ Potenciais Melhorias Futuras

