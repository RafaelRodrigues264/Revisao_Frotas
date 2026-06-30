# Sistema de QR Code para Revisão de Frotas

Sistema de manutenção de frotas baseado em QR Code, desenvolvido com **Google Apps Script**. Cada veículo recebe um QR code único; ao escanear, o colaborador vê o histórico de manutenções e pode registrar serviços realizados — tudo atualizado em tempo real direto no Google Sheets.

---

## Funcionalidades

- **QR Code por veículo** — gerado automaticamente para todos os cavalos, carretas e utilitários
- **Ficha de manutenção mobile** — interface responsiva otimizada para celular
- **Status visual por cores** — verde (OK), amarelo (atenção), vermelho (vencido), cinza (sem dados)
- **Registro de serviços** — colaborador informa nome/matrícula, data e KM ao marcar um serviço
- **Cálculo automático do próximo serviço** — baseado em KM (revisão) ou intervalo de dias/meses
- **Histórico de atualizações** — cada registro salvo na aba HISTORICO com responsável e data
- **Importação da planilha existente** — lê dados de CAVALO, CARRETA e UTILITÁRIOS e migra automaticamente

---

## Itens rastreados por tipo de veículo

### Cavalo
| Seção | Item | Intervalo |
|-------|------|-----------|
| Revisão | Revisão Preventiva | Por KM (varia por fabricante) |
| Revisão | Revisão Corretiva | Registro de ocorrência |
| Revisão | Troca de Óleo | 6 meses |
| Manutenção | Lavagem e Lubrificação | 45 dias |
| Manutenção | Calibragem de Pneu | 30 dias |
| Manutenção | Rodízio de Pneu | 90 dias |
| Manutenção | Troca de Extintores | 1 ano |
| Manutenção | Cronotacógrafo | 2 anos |
| Manutenção | Opacidade (Fumaça) | 1 ano |
| Documentação | CRLV / Licenças | Data de validade |

### Carreta
Revisão semestral + CRLV

### Utilitário
Revisão por KM + Calibragem + Lubrificação + Lavagem

---

## Arquitetura

```
Google Sheets (banco de dados)
│
├── Aba DADOS         → um veículo por linha, 38 colunas de manutenção
├── Aba HISTORICO     → log de cada atualização feita via app
├── Aba CAVALO        → fonte de importação original
├── Aba CARRETA       → fonte de importação original
└── Aba UTILITÁRIOS   → fonte de importação original

Google Apps Script (backend + frontend)
│
├── Code.gs           → lógica do servidor (leitura, atualização, geração de QR)
└── index.html        → interface mobile (cards de status, modal de atualização)
```

O app web é hospedado pelo próprio Google Apps Script (sem servidor externo). A URL de cada veículo é embutida no QR code. Alterações diretas na planilha refletem instantaneamente no app, sem necessidade de novo deploy.

---

## Tecnologias

- Google Apps Script (backend + web app)
- Google Sheets (banco de dados)
- HTML / CSS / JavaScript puro (frontend mobile)
- [QuickChart.io](https://quickchart.io) — geração de QR codes via API
- `UrlFetchApp.fetchAll` — busca em lote dos QR codes (embedded base64)

---

## Como usar

### 1. Configurar a planilha
Abra a planilha no Google Sheets. O arquivo Excel original deve estar convertido para formato Sheets (Arquivo → Salvar como Planilhas Google).

### 2. Abrir o Apps Script
Extensões → Apps Script → cole o conteúdo de `Code.gs` e `index.html`.

### 3. Migrar os dados (menu Frota)
Após recarregar a planilha, aparece o menu **Frota**:
1. **Criar abas** — cria DADOS e HISTORICO
2. **Importar Cavalos** — migra aba CAVALO
3. **Importar Carretas + Utilitários** — migra demais veículos
4. **Adicionar novas colunas** — upgrade sem perder dados existentes

### 4. Implantar como Web App
Implantar → Nova implantação → Web App → Executar como: Eu → Acesso: Qualquer pessoa

### 5. Gerar QR Codes
Acesse `[URL_DO_APP]?action=qrcodes` — aparece uma grade com todos os QR codes prontos para imprimir.

---

## Atualizar um serviço (uso no dia a dia)

1. Colaborador escaneia o QR code do veículo
2. Vê o status atual de cada manutenção
3. Toca em **Atualizar** no card desejado
4. Preenche nome/matrícula, data e KM (quando aplicável)
5. Confirma — planilha atualizada em tempo real

---

## Intervalos de KM por fabricante (Revisão Preventiva)

| Fabricante | Intervalo |
|------------|-----------|
| Volkswagen / VW | 25.000 km |
| International | 30.000 km |
| Demais (IVECO, Scania, etc.) | 40.000 km |

---

## Estrutura do repositório

```
├── Code.gs          # Lógica do servidor (Apps Script)
├── index.html       # Interface mobile do app
├── INSTRUCOES.txt   # Passo a passo de configuração
└── README.md
```
