import os
import time
import subprocess
import pyautogui


#  IMAGENS UTILIZADAS

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
IMG_DIR = os.path.join(BASE_DIR, "img")


def img_path(nome_arquivo):
    return os.path.join(IMG_DIR, nome_arquivo)


IMG_CONTROLADOR = img_path("controlador_de_objetos.png")
IMG_SECUNDARIO = img_path("vao_secundario.png")
IMG_CRIAR_PROJETO = img_path("criar_projeto.png")
IMG_SATELITE = img_path("satelite.png")
IMG_ELETRICIDADE = img_path("eletricidade.png")
IMG_BUSCA = img_path("search.png")
IMG_GO = img_path("ir_ao_elemento.png")
IMG_QUADRA = img_path("quadra.png")
IMG_AREA_GISD = img_path("area_gisd.png")
IMG_TRILHO = img_path("trilho.png")
IMG_POLIGONO = img_path("criar_poligono.png")
IMG_ID_PROJETO = img_path("id_projeto.png")
IMG_TITULO_PROJETO = img_path("titulo_projeto.png")
IMG_TIPO_PROJETO = img_path("tipo_projeto.png")
IMG_ATUALIZADAO_DE_REDE = img_path("atualizacao_rede.png")
IMG_NOME_PROJETO = img_path("nome_projeto.png")
IMG_OK_PROJETO = img_path("ok_projeto.png")
IMG_SOMENTE_LEITURA = img_path("somente_leitura.png")
IMG_SOBREPOSTOS = img_path("sobrepostos_nao.png")
IMG_ARQUIVO = img_path("aba_arquivo.png")
IMG_MUDAR_ESTADO = img_path("mudar_estado.png")
IMG_EM_MODIFICACOES = img_path("em_modificacoes.png")
IMG_EM_MODIFICACOES_SIM = img_path("modificacoes_sim.png")




def esperar_janela(titulo, timeout=90, intervalo=0.5):
    inicio = time.time()
    while time.time() - inicio < timeout:
        matches = pyautogui.getWindowsWithTitle(titulo)
        if matches:
            return matches[0]
        time.sleep(intervalo)
    raise RuntimeError(f"Janela '{titulo}' nao apareceu em {timeout}s.")


def esperar_janela_qualquer(titulos, timeout=30, intervalo=0.5):
    inicio = time.time()
    while time.time() - inicio < timeout:
        for titulo in titulos:
            matches = pyautogui.getWindowsWithTitle(titulo)
            if matches:
                return matches[0]
        time.sleep(intervalo)
    raise RuntimeError(f"Nenhuma janela apareceu em {timeout}s: {titulos}")


def copiar_via_bloco_de_notas(texto):
    subprocess.Popen("notepad")
    janela = esperar_janela_qualquer(["Bloco de Notas", "Notepad"], timeout=15)
    janela.activate()
    pyautogui.write(texto, interval=0.02)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "x")
    pyautogui.hotkey("alt", "f4")



def esperar_imagem(caminho, timeout=30, intervalo=0.5, confidence=None):
    inicio = time.time()
    while time.time() - inicio < timeout:
        if confidence is None:
            pos = pyautogui.locateCenterOnScreen(caminho)
        else:
            pos = pyautogui.locateCenterOnScreen(caminho, confidence=confidence)
        if pos:
            return pos
        time.sleep(intervalo)
    raise RuntimeError(f"Imagem nao encontrada: {caminho}")


def clicar_imagem(caminho, timeout=30, confidence=0.9):
    x, y = esperar_imagem(caminho, timeout=timeout, confidence=confidence)
    pyautogui.click(x, y)
    return x, y


target = esperar_janela("GISD - Aplicação Projeto")
target.activate()

clicar_imagem(IMG_CONTROLADOR)
clicar_imagem(IMG_ELETRICIDADE)

pyautogui.press("right")
pyautogui.press("down")
pyautogui.press("right")

clicar_imagem(IMG_SECUNDARIO)

pyautogui.press("enter")

copiar_via_bloco_de_notas("725351")
pyautogui.hotkey("ctrl", "v")

clicar_imagem(IMG_BUSCA)
clicar_imagem(IMG_GO)
clicar_imagem(IMG_QUADRA)
clicar_imagem(IMG_SATELITE)

pyautogui.press("enter")

clicar_imagem(IMG_TRILHO)

x, y = clicar_imagem(IMG_AREA_GISD)
pyautogui.click(x + 280, y + 280)

pyautogui.click()

clicar_imagem(IMG_POLIGONO)
clicar_imagem(IMG_CRIAR_PROJETO)

copiar_via_bloco_de_notas("teste_automacao_bot4")

x, y = clicar_imagem(IMG_ID_PROJETO)
pyautogui.hotkey("ctrl", "v")

x, y = clicar_imagem(IMG_TITULO_PROJETO)
pyautogui.hotkey("ctrl", "v")

clicar_imagem(IMG_TIPO_PROJETO)

clicar_imagem(IMG_ATUALIZADAO_DE_REDE)

x, y = clicar_imagem(IMG_NOME_PROJETO)

pyautogui.hotkey("ctrl", "v")

clicar_imagem(IMG_OK_PROJETO)

clicar_imagem(IMG_SOMENTE_LEITURA)
clicar_imagem(IMG_SOBREPOSTOS)

clicar_imagem(IMG_ARQUIVO)

clicar_imagem(IMG_MUDAR_ESTADO)

clicar_imagem(IMG_EM_MODIFICACOES)
clicar_imagem(IMG_EM_MODIFICACOES_SIM)
