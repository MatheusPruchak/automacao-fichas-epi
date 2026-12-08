"""
AUTOMAÇÃO EPI — ENVIO EM LOTE AO AUTENTIQUE + STATUS NO EXCEL

- Processa uma ficha por vez, sem confirmações entre funcionários.
- Ignora linhas já marcadas como "Enviado Autentique".
- Atualiza a coluna STATUS após cada tentativa.
- Preserva a formatação das células de status (incluindo cores).
- Só marca como enviado quando a tela do Autentique indicar criação/aguardando.
"""
from pathlib import Path
from copy import copy
import os, re, time, shutil
from dotenv import load_dotenv
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.actions.wheel_input import ScrollOrigin
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, WebDriverException

BASE = Path(__file__).resolve().parent
load_dotenv(BASE / ".env")
EMAIL = os.getenv("AUTENTIQUE_EMAIL", "").strip()
SENHA = os.getenv("AUTENTIQUE_PASSWORD", "")
EXCEL = BASE / "arquivos" / "funcionarios.xlsx"
PDFS = BASE / "gerados"
PERFIL = BASE / "chrome_perfil"
URL = "https://painel.autentique.com.br/documentos/novo"
STATUS_ENVIADO = "Enviado Autentique"
STATUS_NAO_ENVIADO = "Não enviado Autentique"

def norm(v):
    return re.sub(r"\s+", " ", str(v or "").strip()).casefold()

def tel(v):
    d = re.sub(r"\D", "", str(v or ""))
    if d.startswith("55") and len(d) in (12, 13):
        d = d[2:]
    if len(d) not in (10, 11):
        raise ValueError(f"Telefone inválido na planilha: {v!r}")
    return d

def abrir_planilha():
    if not EXCEL.exists():
        raise FileNotFoundError(f"Planilha não encontrada: {EXCEL}")
    # data_only=False para que a planilha possa ser atualizada e salva.
    wb = load_workbook(EXCEL)
    ws = wb.active
    headers = {norm(c.value): c.column for c in ws[1] if c.value is not None}
    obrigatorias = ["nome", "contato", "luva amarela", "luva azul", "status"]
    faltantes = [x for x in obrigatorias if x not in headers]
    if faltantes:
        raise ValueError("Colunas ausentes na planilha: " + ", ".join(faltantes))
    return wb, ws, headers

def aplicar_estilo_status(ws, celula, status, col_status):
    # Usa as próprias células-modelo já coloridas da planilha enviada.
    referencia = None
    for row in range(2, ws.max_row + 1):
        c = ws.cell(row, col_status)
        if norm(c.value) == norm(status):
            referencia = c
            break
    if referencia is not None and referencia.coordinate != celula.coordinate:
        celula._style = copy(referencia._style)
        if referencia.has_style:
            celula.number_format = referencia.number_format

def gravar_status(wb, ws, row, col_status, status):
    c = ws.cell(row, col_status)
    c.value = status
    aplicar_estilo_status(ws, c, status, col_status)
    wb.save(EXCEL)

def listar_fichas(wb, ws, h):
    fichas = []
    ja_enviadas = 0
    for row in range(2, ws.max_row + 1):
        nome = ws.cell(row, h["nome"]).value
        contato = ws.cell(row, h["contato"]).value
        if not nome or not contato:
            continue
        status_atual = norm(ws.cell(row, h["status"]).value)
        if status_atual == norm(STATUS_ENVIADO):
            ja_enviadas += 1
            continue
        nome = str(nome).strip()
        am = str(ws.cell(row, h["luva amarela"]).value or "").strip()
        az = str(ws.cell(row, h["luva azul"]).value or "").strip()
        candidatos = [
            PDFS / f"Ficha EPI - {nome}.pdf",
            PDFS / f"Ficha EPI - {nome} - AMARELA {am} - AZUL {az} - LINHA {row}.pdf",
        ]
        pdf = next((p for p in candidatos if p.exists()), None)
        if pdf is None:
            # Falha de preparação registrada no Excel, sem interromper as demais linhas.
            gravar_status(wb, ws, row, h["status"], STATUS_NAO_ENVIADO)
            print(f"[FALHA] Linha {row}: PDF não encontrado para {nome}.")
            continue
        try:
            telefone = tel(contato)
        except Exception as e:
            gravar_status(wb, ws, row, h["status"], STATUS_NAO_ENVIADO)
            print(f"[FALHA] Linha {row}: {e}")
            continue
        fichas.append(dict(linha=row, nome=nome, telefone=telefone,
                           amarela=am, azul=az, pdf=pdf))
    print(f"Linhas já enviadas ignoradas: {ja_enviadas}")
    return fichas

def login(driver, wait):
    driver.get("https://painel.autentique.com.br/")
    time.sleep(2)
    emails = driver.find_elements(By.CSS_SELECTOR,
        'input[type="email"],input[name*="email" i],input[autocomplete="username"]')
    senhas = driver.find_elements(By.CSS_SELECTOR,
        'input[type="password"],input[autocomplete="current-password"]')
    if emails and senhas and EMAIL and SENHA:
        emails[0].clear()
        emails[0].send_keys(EMAIL)
        senhas[0].clear()
        senhas[0].send_keys(SENHA)
        botoes = driver.find_elements(By.CSS_SELECTOR,
            'button[type="submit"],input[type="submit"]')
        if botoes:
            botoes[0].click()
        else:
            candidatos = driver.find_elements(By.XPATH,
                "//button[contains(.,'Entrar') or contains(.,'Acessar') or contains(.,'Login')]")
            if not candidatos:
                raise RuntimeError("Botão de login não identificado.")
            candidatos[0].click()
        time.sleep(5)
    driver.get(URL)
    try:
        wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, 'input[name="phone"]')))
    except TimeoutException:
        raise RuntimeError(
            "Login não concluído ou CAPTCHA/MFA solicitado. Faça login no Autentique "
            "no Chrome com o perfil chrome_perfil e execute novamente."
        )

def click_text(driver, text, wait):
    xp = f"//button[normalize-space()='{text}' or .//*[normalize-space()='{text}']]"
    el = wait.until(EC.element_to_be_clickable((By.XPATH, xp)))
    driver.execute_script("arguments[0].click();", el)

def configurar_tela_final(driver, wait, nome):
    driver._epi_etapa = "localizar campo Nome do documento"
    campos = [e for e in driver.find_elements(By.CSS_SELECTOR, 'input[type="text"]')
              if e.is_displayed() and e.is_enabled()]
    if not campos:
        raise RuntimeError("Campo Nome do documento não encontrado.")
    campos[0].clear()
    campos[0].send_keys(f"Ficha EPI - {nome}")

    # Verifica o estado atual da pasta sem bloquear o fluxo por uma
    # confirmação textual que pode não ser atualizada pelo Autentique.
    def pasta_epi_ja_selecionada(d):
        return bool(d.execute_script(r"""
          const labels = [...document.querySelectorAll(
            'app-document-configs-form label.field__holder, label.field__holder'
          )].filter(e => e.offsetParent !== null);
          const holder = labels.find(l =>
            /Arquivar em/i.test((l.innerText || '').replace(/\s+/g, ' '))
          );
          if (!holder) return false;

          // Prioriza o texto específico da seleção, evitando confundir
          // o botão/placeholder "Selecionar" com o nome da pasta.
          const selecao = holder.querySelector(
            '.select__selection-text, .field__value, [data-selected="true"]'
          );
          const texto = (selecao ? selecao.innerText : holder.innerText || '')
            .replace(/\s+/g, ' ').trim();
          return /\bEPI\b/i.test(texto);
        """))

    if pasta_epi_ja_selecionada(driver):
        print("Pasta EPI já selecionada. Seguindo para criar o documento...")
    else:
        print("Pasta diferente ou não selecionada. Alterando para EPI...")
        driver._epi_etapa = "abrir seletor Arquivar em para alterar pasta"
        abriu = driver.execute_script(r"""
          const labels = [...document.querySelectorAll(
            'app-document-configs-form label.field__holder'
          )];
          const holder = labels.find(l => {
            const t = (l.innerText || '').replace(/\s+/g, ' ').trim();
            return /Arquivar em/i.test(t) && l.offsetParent !== null;
          });
          if (!holder) return false;
          const alvo = holder.querySelector('.field__placeholder-fixed') || holder;
          alvo.scrollIntoView({block: 'center'});
          alvo.click();
          return true;
        """)
        if not abriu:
            raise RuntimeError("Não foi possível abrir o seletor de pastas em 'Arquivar em'.")

        driver._epi_etapa = "aguardar popup de pastas abrir"
        wait.until(EC.visibility_of_element_located((
            By.CSS_SELECTOR, "ngb-modal-window app-folders-modal"
        )))

        driver._epi_etapa = "pesquisar pasta EPI"
        busca_ok = driver.execute_script("""
          const modal = document.querySelector('ngb-modal-window app-folders-modal');
          const busca = modal && modal.querySelector('input.search-field');
          if (!busca || busca.disabled) return false;
          busca.focus();
          const setter = Object.getOwnPropertyDescriptor(
            HTMLInputElement.prototype, 'value'
          ).set;
          setter.call(busca, 'EPI');
          busca.dispatchEvent(new Event('input', {bubbles: true}));
          busca.dispatchEvent(new Event('change', {bubbles: true}));
          return true;
        """)
        if not busca_ok:
            raise RuntimeError("Campo Buscar do seletor de pastas não encontrado.")

        def linha_epi_visivel(d):
            return bool(d.execute_script(r"""
              const modal = document.querySelector('ngb-modal-window app-folders-modal');
              if (!modal) return false;
              return [...modal.querySelectorAll('li.centermodal__item')].some(li => {
                const t = (li.innerText || '').replace(/\s+/g, ' ').trim();
                return /^EPI(?:\s+\d+)?$/i.test(t) && li.offsetParent !== null;
              });
            """))

        driver._epi_etapa = "aguardar resultado EPI na pesquisa"
        wait.until(linha_epi_visivel)

        driver._epi_etapa = "selecionar linha EPI"
        clicou_epi = driver.execute_script(r"""
          const modal = document.querySelector('ngb-modal-window app-folders-modal');
          if (!modal) return false;
          const li = [...modal.querySelectorAll('li.centermodal__item')].find(x => {
            const t = (x.innerText || '').replace(/\s+/g, ' ').trim();
            return /^EPI(?:\s+\d+)?$/i.test(t) && x.offsetParent !== null;
          });
          if (!li) return false;
          li.scrollIntoView({block: 'center'});
          li.click();
          return true;
        """)
        if not clicou_epi:
            raise RuntimeError("Não foi possível selecionar a linha da pasta EPI.")

        # Confirma a escolha pelo botão interno do popup. Não espera o texto
        # do campo Arquivar em mudar: essa confirmação visual era a etapa
        # que provocava TimeoutException mesmo após a seleção.
        def clicar_selecionar(d):
            return bool(d.execute_script(r"""
              const modal = document.querySelector('ngb-modal-window app-folders-modal');
              if (!modal || modal.offsetParent === null) return false;
              const botoes = [...modal.querySelectorAll(
                '.centermodal__button-group button.btn-filled'
              )].filter(b =>
                (b.innerText || b.textContent || '').trim() === 'Selecionar' &&
                b.offsetParent !== null && !b.disabled
              );
              if (!botoes.length) return false;
              const botao = botoes[botoes.length - 1];
              botao.scrollIntoView({block: 'center'});
              botao.click();
              return true;
            """))

        driver._epi_etapa = "confirmar seleção EPI no popup"
        wait.until(clicar_selecionar)
        driver._epi_etapa = "aguardar fechamento do seletor de pastas"
        wait.until(EC.invisibility_of_element_located((
            By.CSS_SELECTOR, "ngb-modal-window app-folders-modal"
        )))
        print("Seleção da pasta EPI concluída. Continuando sem aguardar confirmação textual.")

    # A tela pode ser redesenhada ao fechar o popup. Aguarda apenas a tela
    # final continuar presente e relocaliza os campos antes de prosseguir.
    driver._epi_etapa = "retomar configurações adicionais"
    wait.until(lambda d: "Configurações adicionais" in
               d.find_element(By.TAG_NAME, "body").text)
    campos_atualizados = [
        e for e in driver.find_elements(By.CSS_SELECTOR, 'input[type="text"]')
        if e.is_displayed() and e.is_enabled()
    ]
    if not any(
        (e.get_attribute("value") or "").strip() == f"Ficha EPI - {nome}"
        for e in campos_atualizados
    ):
        raise RuntimeError("O nome do documento não permaneceu preenchido após configurar a pasta.")

    return driver.find_element(By.TAG_NAME, "body").text

def confirmar_criacao(driver, url_antes):
    driver._epi_etapa = "aguardar confirmação de criação no Autentique"
    # Aguarda a resposta do Autentique e procura sinais positivos explícitos.
    time.sleep(10)
    url_depois = driver.current_url
    corpo = driver.find_element(By.TAG_NAME, "body").text.casefold()
    sinais_sucesso = [
        "documento criado", "documento enviado", "aguardando",
        "enviado com sucesso", "solicitação enviada", "solicitacao enviada"
    ]
    if any(s in corpo for s in sinais_sucesso):
        return True, f"Confirmação textual na página: {url_depois}"
    # O Autentique normalmente sai da rota /documentos/novo após criar.
    if url_depois != url_antes and "/documentos/novo" not in url_depois:
        return True, f"Navegação após criação: {url_depois}"
    # Se houver mensagem explícita de erro, não considera envio concluído.
    erros = ["erro ao criar", "não foi possível criar", "falha ao enviar",
             "nao foi possivel criar", "falha no envio"]
    if any(s in corpo for s in erros):
        return False, "Autentique exibiu mensagem de erro."
    return False, "Não foi possível confirmar a criação na tela do Autentique."

def processar_ficha(driver, wait, ficha):
    driver._epi_etapa = "abrir novo documento e localizar telefone"
    driver.get(URL)
    phone = wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, 'input[name="phone"]')))
    phone.clear()
    phone.send_keys(ficha["telefone"])
    driver._epi_etapa = "localizar campo de upload do PDF"
    files = driver.find_elements(By.CSS_SELECTOR, 'input[type="file"]')
    if not files:
        raise RuntimeError("Campo de upload do PDF não encontrado.")
    files[0].send_keys(str(ficha["pdf"].resolve()))
    time.sleep(3)

    # Avança automaticamente. O posicionamento de assinatura depende do padrão
    # apresentado pelo Autentique para o documento; conferir amostras no primeiro lote.
    driver._epi_etapa = "primeiro Avançar"
    click_text(driver, "Avançar", wait)
    time.sleep(2)
    driver._epi_etapa = "segundo Avançar"
    click_text(driver, "Avançar", wait)
    time.sleep(3)
    driver._epi_etapa = "configurar tela final"
    configurar_tela_final(driver, wait, ficha["nome"])

    # O HTML real do Autentique mostra o botão dentro de
    # .sidebar-options-submit-holder, com a classe .btn-filled.
    # Portanto, não precisamos percorrer dezenas de TABs nem depender do foco.
    driver._epi_etapa = "localizar botão Criar documento pelo seletor real da página"

    def obter_botao_criar(d):
        botoes = d.find_elements(
            By.CSS_SELECTOR,
            ".sidebar-options-submit-holder button.btn-filled"
        )
        for botao in botoes:
            try:
                texto = " ".join((botao.text or "").split()).casefold()
                if (texto == "criar documento" and
                        botao.is_displayed() and botao.is_enabled()):
                    return botao
            except Exception:
                # Se a interface redesenhar o botão, a próxima espera
                # fará uma nova busca no DOM atualizado.
                continue
        return False

    botao_criar = wait.until(obter_botao_criar)
    driver.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});",
        botao_criar
    )

    # Relocaliza após o scroll para não usar uma referência antiga.
    botao_criar = wait.until(obter_botao_criar)

    # Sem confirmação manual: após configurar a pasta EPI e localizar o botão,
    # segue automaticamente para a criação do documento.
    print("Configurações concluídas. Criando documento automaticamente...")

    driver._epi_etapa = "clicar diretamente no botão Criar documento"
    # Busca novamente imediatamente antes do clique.
    botao_criar = wait.until(obter_botao_criar)
    url_antes = driver.current_url

    try:
        botao_criar.click()
    except WebDriverException:
        # Fallback para casos em que algum overlay intercepta o clique normal.
        botao_criar = wait.until(obter_botao_criar)
        driver.execute_script("arguments[0].click();", botao_criar)

    return confirmar_criacao(driver, url_antes)
def main():
    if not EMAIL or not SENHA:
        raise RuntimeError("Configure AUTENTIQUE_EMAIL e AUTENTIQUE_PASSWORD no .env. Não compartilhe suas credenciais.")
    wb, ws, h = abrir_planilha()
    fichas = listar_fichas(wb, ws, h)
    if not fichas:
        print("Não há fichas pendentes para processar.")
        return
    print(f"Fichas pendentes: {len(fichas)}. Iniciando lote automático...")
    opts = Options()
    opts.add_argument(f"--user-data-dir={PERFIL}")
    opts.add_argument("--start-maximized")
    driver = webdriver.Chrome(options=opts)
    wait = WebDriverWait(driver, 35)
    relatorio = BASE / "relatorio_envios.txt"
    try:
        login(driver, wait)
        for i, ficha in enumerate(fichas, 1):
            print(f"\n[{i}/{len(fichas)}] {ficha['nome']} — {ficha['pdf'].name}")
            try:
                # Estado inicial conservador; é atualizado para Enviado somente após confirmação.
                gravar_status(wb, ws, ficha["linha"], h["status"], STATUS_NAO_ENVIADO)
                ok, detalhe = processar_ficha(driver, wait, ficha)
                if ok:
                    gravar_status(wb, ws, ficha["linha"], h["status"], STATUS_ENVIADO)
                    resultado = STATUS_ENVIADO
                else:
                    resultado = STATUS_NAO_ENVIADO
                    gravar_status(wb, ws, ficha["linha"], h["status"], resultado)
                msg = (f"Linha {ficha['linha']} | {ficha['nome']} | "
                       f"{resultado} | {detalhe} | {time.strftime('%d/%m/%Y %H:%M:%S')}")
                with relatorio.open("a", encoding="utf-8") as f:
                    f.write(msg + "\n")
                print(msg)
            except Exception as e:
                gravar_status(wb, ws, ficha["linha"], h["status"], STATUS_NAO_ENVIADO)
                etapa = getattr(driver, "_epi_etapa", "etapa não identificada")
                try:
                    url_debug = driver.current_url
                except Exception:
                    url_debug = "URL indisponível"
                msg = (f"Linha {ficha['linha']} | {ficha['nome']} | "
                       f"{STATUS_NAO_ENVIADO} | Etapa: {etapa} | "
                       f"{type(e).__name__}: {e} | URL: {url_debug} | "
                       f"{time.strftime('%d/%m/%Y %H:%M:%S')}")
                with relatorio.open("a", encoding="utf-8") as f:
                    f.write(msg + "\n")
                print("[ERRO]", msg)
                # Reinicia na página de novo documento para a próxima ficha.
                try:
                    driver.get(URL)
                    wait.until(EC.visibility_of_element_located(
                        (By.CSS_SELECTOR, 'input[name="phone"]')))
                except Exception:
                    print("Sessão do Autentique indisponível; encerrando o lote.")
                    break
        print("\nProcessamento finalizado. Confira a coluna STATUS e o relatório relatorio_envios.txt.")
    finally:
        driver.quit()
        wb.close()

if __name__ == "__main__":
    main()
