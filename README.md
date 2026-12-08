# Automação de Fichas EPI

Sistema de automação desenvolvido em Python para geração de fichas de Equipamentos de Proteção Individual (EPI) em PDF e envio de documentos pela plataforma Autentique.

O projeto automatiza etapas operacionais do processo de entrega e controle de EPIs, integrando planilhas Excel, geração de documentos PDF e automação de navegador.

---

## 1. Objetivo do projeto

Automatizar o processo de criação e envio de fichas individuais de EPI, reduzindo atividades manuais e padronizando a documentação.

O sistema possui dois módulos principais:

**Módulo 1 — Geração de fichas PDF**
- Leitura dos dados dos funcionários em planilha Excel.
- Utilização de um modelo PDF de ficha EPI.
- Preenchimento automático dos dados individuais.
- Geração de uma ficha PDF para cada funcionário.
- Armazenamento dos documentos na pasta `gerados`.

**Módulo 2 — Envio pelo Autentique**
- Leitura dos funcionários na planilha.
- Localização das fichas PDF geradas.
- Validação dos números de telefone.
- Automação do navegador Google Chrome com Selenium.
- Acesso à plataforma Autentique.
- Seleção da pasta de documentos EPI.
- Criação e envio dos documentos.
- Atualização automática do status na planilha Excel.
- Registro dos resultados em relatório TXT.

---

## 2. Tecnologias utilizadas

| Tecnologia | Aplicação |
|---|---|
| Python 3.12 | Linguagem principal |
| OpenPyXL | Manipulação de planilhas Excel |
| PyMuPDF | Leitura e edição de documentos PDF |
| Selenium | Automação do navegador |
| Python-dotenv | Gerenciamento de variáveis de ambiente |
| Google Chrome | Navegador utilizado na automação |
| Git | Controle de versão |
| GitHub | Hospedagem do código-fonte |

---

## 3. Estrutura do projeto

```text
automacao-fichas-epi/
│
├── CÓDIGO 1 - CRIAÇÃO DOS PDFs.py
├── CÓDIGO 2 - ENVIO EPIs AUTENTIQUE.py
│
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
│   ├── Ficha EPI - FUNCIONARIO 1.pdf
│   ├── Ficha EPI - FUNCIONARIO 2.pdf
│   └── ...
│
├── chrome_perfil/
├── chrome_profile/
│
└── relatorio_envios.txt
```

**Descrição dos diretórios e arquivos:**

- `arquivos/`: contém a planilha de funcionários e o modelo original da ficha EPI.
- `gerados/`: armazena exclusivamente as fichas individuais em PDF produzidas pelo primeiro código.
- `chrome_perfil/` e `chrome_profile/`: diretórios locais relacionados aos perfis utilizados nos testes e na automação do Chrome. A utilização depende do caminho configurado no script.
- `relatorio_envios.txt`: registra os resultados, tentativas e possíveis erros durante o envio.

As pastas locais, planilhas, PDFs, perfis do navegador e relatórios não são distribuídos pelo repositório.

---

## 4. Funcionamento da automação

### 4.1. Código 1 — Criação dos PDFs

Arquivo:

`CÓDIGO 1 - CRIAÇÃO DOS PDFs.py`

Responsável pela geração automática das fichas individuais.

Etapas:

1. Acessa a planilha `funcionarios.xlsx`.
2. Realiza a leitura dos dados dos funcionários.
3. Abre o modelo `ficha_epi_modelo.pdf`.
4. Preenche os campos de identificação do funcionário.
5. Insere as informações relacionadas aos EPIs.
6. Gera um documento PDF individual.
7. Salva cada ficha na pasta `gerados`.

Os documentos são gerados utilizando o padrão:

`Ficha EPI - NOME DO FUNCIONÁRIO.pdf`

A pasta `gerados` é criada automaticamente quando necessário.

### 4.2. Código 2 — Envio pelo Autentique

Arquivo:

`CÓDIGO 2 - ENVIO EPIs AUTENTIQUE.py`

Responsável pela automação do envio dos documentos.

Etapas:

1. Carrega as credenciais do arquivo `.env`.
2. Acessa a planilha Excel.
3. Identifica os funcionários pendentes.
4. Verifica o status de cada funcionário.
5. Localiza a ficha PDF correspondente.
6. Valida o número de telefone.
7. Inicializa o Google Chrome utilizando Selenium.
8. Acessa a plataforma Autentique.
9. Realiza o procedimento de criação do documento.
10. Configura a pasta EPI.
11. Executa a criação do documento.
12. Atualiza o status na planilha.
13. Registra o resultado no arquivo `relatorio_envios.txt`.

---

## 5. Requisitos para instalação

Para executar o projeto em outro computador, são necessários:

- Windows 10 ou Windows 11.
- Python 3.12 de 64 bits (versão recomendada).
- Google Chrome instalado.
- Git instalado.
- Conexão com a internet.
- Acesso autorizado à conta Autentique.

---

## 6. Instalação em outro computador

### 6.1. Instalar o Python

Baixe o Python pelo site oficial:

https://www.python.org/downloads/

Durante a instalação, marque a opção:

`Add python.exe to PATH`

Verifique a instalação:

```cmd
python --version
```

### 6.2. Instalar o Git

Download:

https://git-scm.com/install/windows

Verifique:

```cmd
git --version
```

### 6.3. Clonar o repositório

Abra o CMD e execute:

```cmd
git clone https://github.com/MatheusPruchak/automacao-fichas-epi.git
```

Entre na pasta:

```cmd
cd automacao-fichas-epi
```

### 6.4. Instalar as dependências

Execute:

```cmd
python -m pip install --upgrade pip
```

Depois:

```cmd
python -m pip install -r requirements.txt
```

### 6.5. Preparar os arquivos necessários

Crie a pasta `arquivos` e coloque dentro dela:

- `funcionarios.xlsx`
- `ficha_epi_modelo.pdf`

Esses arquivos devem ser fornecidos separadamente, pois contêm informações e documentos internos.

### 6.6. Configurar as credenciais

Na raiz do projeto, copie o arquivo `.env.example` e renomeie a cópia para `.env`.

Configure:

```env
AUTENTIQUE_EMAIL=seu_email
AUTENTIQUE_PASSWORD=sua_senha
```

Utilize as credenciais autorizadas para acessar a plataforma.

**Importante:** nunca publique o arquivo `.env` no GitHub.

---

## 7. Configuração da planilha Excel

A planilha `funcionarios.xlsx` deve conter os cabeçalhos utilizados pelos scripts.

| Cabeçalho | Utilização |
|---|---|
| POSTO | Identificação do posto |
| MATRICULA | Matrícula do funcionário |
| NOME | Nome completo |
| CPF | Documento de identificação |
| CARGO | Cargo do funcionário |
| ADMISSÃO | Data de admissão |
| CONTATO | Telefone para o envio |
| LUVA AMARELA | Informação do EPI |
| LUVA AZUL | Informação do EPI |
| STATUS | Controle dos envios |

Os cabeçalhos devem estar na primeira linha da primeira aba da planilha.

---

## 8. Execução do projeto

A execução deve respeitar a ordem dos módulos.

### PRIMEIRA ETAPA — Gerar as fichas

Execute:

```cmd
python "CÓDIGO 1 - CRIAÇÃO DOS PDFs.py"
```

O programa realizará a leitura da planilha e criará os documentos individuais.

Os PDFs serão armazenados na pasta:

`gerados/`

Antes de continuar, confira os documentos gerados.

### SEGUNDA ETAPA — Enviar pelo Autentique

Execute:

```cmd
python "CÓDIGO 2 - ENVIO EPIs AUTENTIQUE.py"
```

O programa iniciará o Chrome e realizará o processamento dos documentos pendentes.

---

## 9. Controle de status

O segundo módulo utiliza a coluna `STATUS` para controlar o processamento.

Status utilizados:

- `Enviado Autentique`
- `Não enviado Autentique`

Funcionários com status `Enviado Autentique` são ignorados nas próximas execuções.

O resultado das operações também é registrado em:

`relatorio_envios.txt`

O relatório permite acompanhar as tentativas e identificar possíveis falhas durante o processamento.

Os resultados devem ser conferidos diretamente na plataforma Autentique.

---

## 10. Segurança e proteção de dados

Este projeto pode manipular informações pessoais e documentos internos de funcionários.

Por isso:

- As credenciais são armazenadas localmente no arquivo `.env`.
- Planilhas com dados reais não devem ser publicadas.
- Fichas PDF não devem ser compartilhadas publicamente.
- Os perfis locais do Chrome não devem ser enviados ao repositório.
- Relatórios com dados pessoais devem permanecer protegidos.
- O acesso à plataforma Autentique deve utilizar credenciais autorizadas.

O arquivo `.gitignore` é utilizado para impedir o version
