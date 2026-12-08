
# Automação de Fichas EPI

Automação desenvolvida em Python para geração de fichas de Equipamentos de Proteção Individual (EPI) em PDF e envio de documentos pela plataforma Autentique.

## Objetivo

Automatizar duas etapas do processo de gestão de fichas EPI:

1. Gerar fichas individuais em PDF a partir de uma planilha Excel.
2. Enviar os documentos ao Autentique utilizando Selenium.
3. Atualizar automaticamente o status dos envios na planilha.

## Tecnologias utilizadas

- Python 3.12
- OpenPyXL
- PyMuPDF
- Selenium
- Python-dotenv
- Microsoft Excel
- Google Chrome
- Git e GitHub

## Estrutura do projeto

```text
automacao-fichas-epi/
│
├── CÓDIGO 1 - CRIAÇÃO DOS PDFs.py
├── CÓDIGO 2 - ENVIO EPIs AUTENTIQUE.py
├── requirements.txt
├── .env.example
├── .gitignore
├── README.md
│
├── arquivos/
│   ├── funcionarios.xlsx
│   └── ficha_epi_modelo.pdf
│
├── gerados/
├── chrome_perfil/
└── relatorio_envios.txt
```

## Funcionamento

### 1. Criação dos PDFs

O primeiro script:

- Lê os dados da planilha Excel.
- Utiliza um modelo PDF de ficha EPI.
- Preenche os dados de identificação do funcionário.
- Insere as informações das luvas.
- Gera os PDFs individuais na pasta `gerados`.

### 2. Envio pelo Autentique

O segundo script:

- Lê os funcionários da planilha.
- Localiza os PDFs gerados.
- Valida os telefones.
- Acessa o Autentique utilizando Selenium.
- Configura a pasta EPI.
- Cria os documentos.
- Atualiza o STATUS no Excel.
- Registra os resultados em um relatório TXT.

## Instalação

### Pré-requisitos

- Windows 10 ou 11.
- Python 3.12.
- Google Chrome.
- Git.

### 1. Clonar o repositório

```bash
git clone https://github.com/MatheusPruchak/automacao-fichas-epi.git
```

Entrar na pasta:

```bash
cd automacao-fichas-epi
```

### 2. Instalar dependências

```bash
python -m pip install -r requirements.txt
```

### 3. Configurar arquivos necessários

Criar a pasta `arquivos` e adicionar:

- funcionarios.xlsx
- ficha_epi_modelo.pdf

Esses arquivos internos não são distribuídos pelo repositório.

### 4. Configurar credenciais

Copiar `.env.example` para `.env`.

Preencher:

```env
AUTENTIQUE_EMAIL=seu_email
AUTENTIQUE_PASSWORD=sua_senha
```

Nunca publicar o arquivo `.env`.

## Execução

### Primeiro: gerar fichas PDF

```bash
python "CÓDIGO 1 - CRIAÇÃO DOS PDFs.py"
```

### Segundo: enviar ao Autentique

```bash
python "CÓDIGO 2 - ENVIO EPIs AUTENTIQUE.py"
```

## Controle de status

O sistema utiliza dois status:

- `Enviado Autentique`
- `Não enviado Autentique`

Funcionários já enviados são ignorados nas próximas execuções.

## Segurança

- Credenciais armazenadas localmente em `.env`.
- Dados de funcionários não devem ser publicados.
- Planilhas e PDFs internos não fazem parte do repositório.
- Perfil do navegador mantido localmente.

## Autor

Matheus Pruchak

Projeto de automação de processos administrativos utilizando Python.

## Status do projeto

Em desenvolvimento e aprimoramento.
