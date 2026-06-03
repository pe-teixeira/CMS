import re
import time
import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# =========================
# CONFIGURAÇÕES
# =========================

ARQUIVO_PLANILHA = "planilha_validacao_descricoes_cms_native_talk.xlsx"
ABA_PLANILHA = "Validação"

COLUNA_STATUS = "status"
COLUNA_SCRIPT_READY = "script_ready"
COLUNA_LINK = "link_cms"
COLUNA_HTML = "html_description"
COLUNA_LESSON_NAME = "lesson_name"

# True = Ajuste visual para testes
# False = Ajuste salvo no CMS
DRY_RUN = True

# Alterar para "None" quando quiser rodar para todos
LIMITE_AULAS = None

USER_DATA_DIR = "cms_session_edge"

INTERVALO_SEGUNDOS = 2
TEMPO_VALIDACAO_DRY_RUN_MS = 4000

LOG_SUCESSO = "log_sucesso_atualizacao_cms.csv"
LOG_ERRO = "log_erros_atualizacao_cms.csv"


def normalizar_texto(valor):
    if pd.isna(valor):
        return ""
    return str(valor).strip()


def carregar_planilha():
    df = pd.read_excel(ARQUIVO_PLANILHA, sheet_name=ABA_PLANILHA)

    colunas_obrigatorias = [
        COLUNA_STATUS,
        COLUNA_SCRIPT_READY,
        COLUNA_LINK,
        COLUNA_HTML,
        COLUNA_LESSON_NAME,
    ]

    for coluna in colunas_obrigatorias:
        if coluna not in df.columns:
            raise ValueError(f"Coluna obrigatória não encontrada na planilha: {coluna}")

    for coluna in colunas_obrigatorias:
        df[coluna] = df[coluna].apply(normalizar_texto)

    df_filtrado = df[
        (df[COLUNA_STATUS].str.upper() == "OK")
        & (df[COLUNA_SCRIPT_READY].str.upper().isin(["TRUE", "VERDADEIRO", "1", "SIM"]))
        & (df[COLUNA_LINK] != "")
        & (df[COLUNA_HTML] != "")
    ].copy()

    if LIMITE_AULAS is not None:
        df_filtrado = df_filtrado.head(LIMITE_AULAS)

    return df_filtrado


def localizar_editor(page):
    seletores = [
        "[contenteditable='true']",
        ".ProseMirror",
        ".ql-editor",
        "[role='textbox']",
    ]

    for seletor in seletores:
        try:
            editor = page.locator(seletor).first
            editor.wait_for(timeout=10000)
            return editor
        except PlaywrightTimeoutError:
            continue

    raise Exception("Editor de descrição não encontrado.")


def limpar_html_para_texto(html):
    texto = str(html or "")

    texto = re.sub(r"<br\s*/?>", "\n", texto, flags=re.IGNORECASE)
    texto = re.sub(r"</p>", "\n", texto, flags=re.IGNORECASE)
    texto = re.sub(r"</h[1-6]>", "\n", texto, flags=re.IGNORECASE)

    texto = re.sub(r"<[^>]+>", "", texto)

    texto = texto.replace("&nbsp;", " ")
    texto = texto.replace("&amp;", "&")
    texto = texto.replace("&lt;", "<")
    texto = texto.replace("&gt;", ">")

    linhas = []
    for linha in texto.splitlines():
        linha = linha.strip()
        if linha:
            linhas.append(linha)

    return linhas


def extrair_partes_da_descricao(html):
    """
    Extrai as partes do HTML gerado:
    - subtitulo
    - descricao
    - objetivos

    Não reaproveita h1/h3 do HTML original, porque o CMS está herdando formatação.
    """

    linhas = limpar_html_para_texto(html)

    linhas_sem_titulo_original = []

    for linha in linhas:
        # Ignora título original vindo do PDF, porque usaremos lesson_name como H1.
        if re.search(r"Aula\s*0?\d+\s*:?\s*$", linha, flags=re.IGNORECASE):
            continue

        if linha.strip().lower() in [
            "descrição breve:",
            "📌 descrição breve:",
            "🎯 ao fim desta aula, você será capaz de:",
        ]:
            continue

        linhas_sem_titulo_original.append(linha)

    subtitulo = ""
    descricao = ""
    objetivos = []

    encontrou_ao_fim = False

    for linha in linhas_sem_titulo_original:
        linha_limpa = linha.strip()

        if not linha_limpa:
            continue

        if "Ao fim desta aula, você será capaz de:" in linha_limpa:
            encontrou_ao_fim = True
            continue

        if re.match(r"^[1-9]\)\s*", linha_limpa):
            objetivos.append(linha_limpa)
            continue

        if re.match(r"^[●•\-]\s*", linha_limpa):
            objetivo = re.sub(r"^[●•\-]\s*", "", linha_limpa).strip()
            objetivos.append(objetivo)
            continue

        if not encontrou_ao_fim:
            if not subtitulo:
                subtitulo = linha_limpa
            elif not descricao:
                descricao = linha_limpa
            else:
                descricao += " " + linha_limpa

    objetivos_corrigidos = []

    for i, objetivo in enumerate(objetivos, start=1):
        objetivo = re.sub(r"^[1-9]\)\s*", "", objetivo).strip()
        objetivos_corrigidos.append(f"{i}) {objetivo}")

    return subtitulo, descricao, objetivos_corrigidos


def aplicar_negritos_basicos(texto):
    """
    Preserva alguns negritos importantes.
    Como estamos reconstruindo o HTML, aplicamos negritos de forma simples.
    """

    termos = [
        "R", "H", "L",
        "weil", "dass",
        "Nebensätze",
        "Relativsätze",
        "Relativsatz",
        "Dativ",
        "pronomes pessoais no Dativ",
    ]

    texto_formatado = texto

    # Primeiro os termos maiores, para evitar conflito com letras isoladas.
    termos = sorted(termos, key=len, reverse=True)

    for termo in termos:
        texto_formatado = re.sub(
            rf"(?<![A-Za-zÀ-ÿ])({re.escape(termo)})(?![A-Za-zÀ-ÿ])",
            r"<strong>\1</strong>",
            texto_formatado,
        )

    return texto_formatado


def montar_html_seguro_para_cms(lesson_name, html_original):
    """
    Para o LATAM Inglês, a planilha já traz o html_description no formato correto:

    <h1>lesson_name do CSV</h1>
    <h2>Título em inglês</h2>
    <h3>Título em espanhol</h3>
    <p>Descrição</p>
    <p><strong>🎯 Al final de esta clase, podrás:</strong></p>
    <p>1) Objetivo.</p>

    Então esta função apenas normaliza espaçamentos e preserva h1/h2/h3.
    """

    html = str(html_original or "").strip()

    if not html:
        return ""

    # Remove listas, caso existam, porque o CMS desconfigura listas
    html = re.sub(r"</?(ol|ul)[^>]*>", "", html, flags=re.IGNORECASE)

    # Converte <li> em <p>
    contador = 1

    def converter_li(match):
        nonlocal contador
        conteudo = match.group(1).strip()
        conteudo = re.sub(r"^[●•\-]\s*", "", conteudo)
        resultado = f"<p>{contador}) {conteudo}</p>"
        contador += 1
        return resultado

    html = re.sub(
        r"<li[^>]*>(.*?)</li>",
        converter_li,
        html,
        flags=re.IGNORECASE | re.DOTALL
    )

    # Garante espaço depois de 1), 2), 3)
    html = re.sub(r"([>|\s])([1-9]\))(?=\S)", r"\1\2 ", html)

    # Remove rótulos indesejados, mas mantém o conteúdo
    html = html.replace("Descrição breve:", "")
    html = html.replace("📌 Descrição breve:", "")

    # Padroniza chamada dos objetivos
    html = re.sub(
        r"<p[^>]*>\s*(🎯\s*)?Al final de esta clase, podrás:\s*</p>",
        "<p><strong>🎯 Al final de esta clase, podrás:</strong></p>",
        html,
        flags=re.IGNORECASE
    )

    html = re.sub(
        r"<p[^>]*>\s*<strong>\s*(🎯\s*)?Al final de esta clase, podrás:\s*</strong>\s*</p>",
        "<p><strong>🎯 Al final de esta clase, podrás:</strong></p>",
        html,
        flags=re.IGNORECASE
    )

    # Espaçamentos visuais compatíveis com o editor do CMS

    # Não inserir quebra entre h1 e h2
    html = re.sub(r"</h1>\s*", "</h1>", html, flags=re.IGNORECASE)

    # Inserir uma quebra real somente depois do h2, antes da descrição
    # Usamos <p>&nbsp;</p> porque alguns editores ignoram <p><br></p>
    html = re.sub(r"</h2>\s*", "</h2><p>&nbsp;</p>", html, flags=re.IGNORECASE)

    # Caso ainda exista h3 por algum resíduo, não inserir quebra automática nele
    html = re.sub(r"</h3>\s*", "</h3>", html, flags=re.IGNORECASE)

    # Espaço antes dos objetivos
    html = re.sub(
        r"(<p><strong>🎯 Al final de esta clase, podrás:</strong></p>)",
        r"<p><br></p>\1<p><br></p>",
        html,
        flags=re.IGNORECASE
    )

    # Wrapper para colar como rich text
    html_final = f"""
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
</head>
<body>
<div>
{html}
</div>
</body>
</html>
""".strip()

    return html_final


def gerar_texto_limpo_para_clipboard(html):
    texto = str(html or "")

    texto = re.sub(r"</h1>", "\n\n", texto, flags=re.IGNORECASE)
    texto = re.sub(r"</p>", "\n", texto, flags=re.IGNORECASE)
    texto = re.sub(r"<br\s*/?>", "\n", texto, flags=re.IGNORECASE)

    texto = re.sub(r"<[^>]+>", "", texto)

    texto = texto.replace("&nbsp;", " ")
    texto = texto.replace("&amp;", "&")
    texto = texto.replace("&lt;", "<")
    texto = texto.replace("&gt;", ">")

    texto = re.sub(r"\n{3,}", "\n\n", texto)
    texto = re.sub(r"[ \t]+", " ", texto)

    return texto.strip()


def forcar_editor_normal(page):
    """
    Tenta forçar o editor rich text para o estilo Normal antes/depois da colagem.
    Isso evita que os parágrafos finais herdem Heading 1.
    """

    try:
        page.keyboard.press("Control+Alt+0")
        page.wait_for_timeout(300)
    except Exception:
        pass

    try:
        page.evaluate(
            """
            () => {
                document.execCommand('formatBlock', false, 'p');
            }
            """
        )
        page.wait_for_timeout(300)
    except Exception:
        pass

    try:
        normal_button = page.locator("text=Normal").first
        if normal_button.is_visible():
            normal_button.click()
            page.wait_for_timeout(300)
    except Exception:
        pass


def colar_html_como_rich_text(page, editor, lesson_name, html):
    editor.click()

    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")

    # Muito importante:
    # depois de apagar, força o editor para Normal antes da nova colagem.
    forcar_editor_normal(page)

    html_formatado = montar_html_seguro_para_cms(lesson_name, html)
    texto_limpo = gerar_texto_limpo_para_clipboard(html_formatado)

    page.evaluate(
        """
        async ({ htmlFormatado, textoLimpo }) => {
            const blobHtml = new Blob([htmlFormatado], { type: 'text/html' });
            const blobText = new Blob([textoLimpo], { type: 'text/plain' });

            const item = new ClipboardItem({
                'text/html': blobHtml,
                'text/plain': blobText
            });

            await navigator.clipboard.write([item]);
        }
        """,
        {
            "htmlFormatado": html_formatado,
            "textoLimpo": texto_limpo,
        }
    )

    page.keyboard.press("Control+V")
    page.wait_for_timeout(1500)

    # Vai para o final do texto e força Normal de novo.
    # Isso deve corrigir o caso do último objetivo virar Heading 1.
    page.keyboard.press("Control+End")
    page.wait_for_timeout(300)

    forcar_editor_normal(page)

    page.wait_for_timeout(500)


def salvar(page):
    """
    Clica no botão principal de Save, confirma o modal de Warning
    e espera a mensagem de sucesso antes de seguir para a próxima aula.
    """

    # 1) Clica no botão principal de salvar da página
    seletores_botoes_principais = [
        "button:has-text('Save')",
        "button:has-text('Salvar')",
        "button:has-text('Atualizar')",
        "button:has-text('Update')",
        "[type='submit']",
    ]

    clicou_botao_principal = False

    for seletor in seletores_botoes_principais:
        botao = page.locator(seletor).first

        try:
            botao.wait_for(timeout=3000)

            if botao.is_visible() and botao.is_enabled():
                botao.click()
                page.wait_for_timeout(1000)
                clicou_botao_principal = True
                break

        except PlaywrightTimeoutError:
            continue

    if not clicou_botao_principal:
        raise Exception("Botão principal de salvar não encontrado.")

    # 2) Se abrir o modal de warning, confirma no botão Salvar
    try:
        modal_warning = page.locator("text=This course is live. Are you sure you want to make this change?").first
        modal_warning.wait_for(timeout=5000)

        print("Modal de confirmação encontrado. Confirmando...")

        # Tenta clicar diretamente no botão Salvar dentro do modal
        botoes_modal = [
            "button:has-text('Salvar')",
            "text=Salvar",
        ]

        confirmou_modal = False

        for seletor in botoes_modal:
            try:
                botao_modal = page.locator(seletor).last
                botao_modal.wait_for(timeout=3000)

                if botao_modal.is_visible() and botao_modal.is_enabled():
                    botao_modal.click()
                    confirmou_modal = True
                    break

            except PlaywrightTimeoutError:
                continue

        # Fallback: se não conseguir localizar pelo texto, usa Tab + Enter
        if not confirmou_modal:
            print("Não encontrei o botão Salvar do modal por seletor. Usando TAB + ENTER...")
            page.keyboard.press("Tab")
            page.wait_for_timeout(300)
            page.keyboard.press("Enter")

        page.wait_for_timeout(1000)

    except PlaywrightTimeoutError:
        print("Modal de confirmação não apareceu. Seguindo...")

    # 3) Espera a mensagem de sucesso antes de avançar
    mensagens_sucesso = [
        "text=Tasks salvas com sucesso!",
        "text=salvas com sucesso",
        "text=sucesso",
    ]

    encontrou_sucesso = False

    for seletor in mensagens_sucesso:
        try:
            toast = page.locator(seletor).first
            toast.wait_for(timeout=15000)
            encontrou_sucesso = True
            print("Mensagem de sucesso encontrada.")
            break
        except PlaywrightTimeoutError:
            continue

    if not encontrou_sucesso:
        raise Exception("Não encontrei a mensagem de sucesso após salvar.")

    # Pequena espera para garantir que o salvamento terminou mesmo
    page.wait_for_timeout(1500)


def main():
    df = carregar_planilha()

    print("=" * 80)
    print(f"Aulas encontradas para processar: {len(df)}")
    print(f"DRY_RUN: {DRY_RUN}")
    print(f"LIMITE_AULAS: {LIMITE_AULAS}")
    print("=" * 80)

    if len(df) == 0:
        print("Nenhuma aula com status OK e script_ready TRUE foi encontrada.")
        return

    sucessos = []
    erros = []

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            USER_DATA_DIR,
            channel="msedge",
            headless=False,
            viewport={"width": 1440, "height": 900}
        )

        browser.grant_permissions(
            ["clipboard-read", "clipboard-write"],
            origin="https://workstation.fluencyacademy.io"
        )

        page = browser.new_page()

        for index, row in df.iterrows():
            link = row[COLUNA_LINK]
            html = row[COLUNA_HTML]
            lesson_name = row.get(COLUNA_LESSON_NAME, "")

            print("-" * 80)
            print(f"Processando linha da planilha: {index + 2}")
            print(f"Aula: {lesson_name}")
            print(f"Link: {link}")

            try:
                page.goto(link, wait_until="domcontentloaded", timeout=60000)

                print("Aguardando editor...")
                editor = localizar_editor(page)

                print("Colando rich text...")
                colar_html_como_rich_text(page, editor, lesson_name, html)

                if DRY_RUN:
                    print("DRY_RUN ativo: conteúdo colado, mas NÃO foi salvo.")
                    print("Valide visualmente no CMS.")
                    page.wait_for_timeout(TEMPO_VALIDACAO_DRY_RUN_MS)
                else:
                    print("Salvando...")
                    salvar(page)
                    print("Salvo com sucesso.")

                sucessos.append({
                    "linha_planilha": index + 2,
                    "lesson_name": lesson_name,
                    "link_cms": link,
                    "dry_run": DRY_RUN
                })

                time.sleep(INTERVALO_SEGUNDOS)

            except Exception as e:
                print(f"ERRO: {e}")

                erros.append({
                    "linha_planilha": index + 2,
                    "lesson_name": lesson_name,
                    "link_cms": link,
                    "erro": str(e)
                })

        browser.close()

    if sucessos:
        pd.DataFrame(sucessos).to_csv(LOG_SUCESSO, index=False, encoding="utf-8-sig")

    if erros:
        pd.DataFrame(erros).to_csv(LOG_ERRO, index=False, encoding="utf-8-sig")

    print("=" * 80)
    print("Processo finalizado.")
    print(f"Sucessos: {len(sucessos)}")
    print(f"Erros: {len(erros)}")
    print(f"Log de sucesso: {LOG_SUCESSO}")
    print(f"Log de erros: {LOG_ERRO}")
    print("=" * 80)


if __name__ == "__main__":
    main()