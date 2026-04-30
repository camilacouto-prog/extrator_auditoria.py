import os
import time
import pandas as pd
import re 
import unicodedata
import datetime # <--- NOVO
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from webdriver_manager.chrome import ChromeDriverManager

# --- CONFIGURAÇÕES DO ARQUIVO FINAL ---
OUTPUT_EXCEL_PATH = r"C:\Users\camila.couto_farmarc\Desktop\AutomacaoRadar\BASE_PROJETOS.xlsx"
XPATH_TODOS_OS_CARDS_PROJETO = "//app-project-card"

# 🚫 LISTA DE PROJETOS PARA O ROBÔ IGNORAR
PROJETOS_IGNORADOS = [
    "137", "107", "92", "1", "98", "110", "269", "637", "99", 
    "90", "192", "111", "102", "314", "85", "84", "29", "675", "422",
    "779", "869"
]

def remover_acentos(texto):
    return ''.join(c for c in unicodedata.normalize('NFD', str(texto)) if unicodedata.category(c) != 'Mn')

def limpar_razao_social(texto_completo):
    if not texto_completo: return ""
    prefixos = [r'^MUDANÇA DE PONTO\s*[-–]?\s*', r'^MUDANCA DE PONTO\s*[-–]?\s*',
                r'^MUDANÇA DE BANDEIRA\s*[-–]?\s*', r'^CONVERSÃO\s*[-–]?\s*',
                r'^CONVERSAO\s*[-–]?\s*', r'^LOJA NOVA\s*[-–]?\s*',
                r'^NOVA LOJA\s*[-–]?\s*', r'^INAUGURAÇÃO DE LOJA[S]?\s*[-–]?\s*',
                r'^REFORMA\s*[-–]?\s*']
    for p in prefixos: texto_completo = re.sub(p, '', texto_completo, flags=re.IGNORECASE)
    return texto_completo.strip()

def extrair_dados_do_card_texto(texto):
    dados = {
        'ID_PROJETO': None, 
        'RAZÃO SOCIAL': None, 
        'STATUS DA LOJA': None, 
        'DATA DE CRIAÇÃO': None,
        'CNPJ': None, 
        'CNPJ LIMPO': None
    }
    
    try:
        m_id = re.search(r'ID:\s*(\d+)', texto, re.IGNORECASE)
        if m_id: 
            id_encontrado = m_id.group(1)
            if id_encontrado in PROJETOS_IGNORADOS:
                return None
            dados['ID_PROJETO'] = id_encontrado
        else: return None 
        
        m_data = re.findall(r'(\d{1,2}\s+[A-Za-zÇç]{3}\.?\s+\d{4})', texto)
        if m_data: dados['DATA DE CRIAÇÃO'] = m_data[0]
        
        m_cnpj = re.search(r'(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})', texto)
        if m_cnpj: 
            dados['CNPJ'] = m_cnpj.group(1)
            dados['CNPJ LIMPO'] = re.sub(r'\D', '', dados['CNPJ']) 
        
        m_titulo = re.search(r'ID:\s*\d+\n(.*?)\n', texto, re.IGNORECASE | re.DOTALL)
        if m_titulo:
            tit = m_titulo.group(1).strip()
            u_tit = tit.upper()
            if "TESTE" in u_tit or "AMPLIA" in u_tit:
                return None
            dados['RAZÃO SOCIAL'] = limpar_razao_social(tit)
            if "NOVA" in u_tit: dados['STATUS DA LOJA'] = "LOJA NOVA"
            elif "CONVERS" in u_tit: dados['STATUS DA LOJA'] = "CONVERSÃO"
            elif "MUDANÇA" in u_tit: dados['STATUS DA LOJA'] = "MUDANÇA DE PONTO"
            else: dados['STATUS DA LOJA'] = "OUTROS"
            
    except: return None
    return dados

def extrair_informacoes_internas(driver):
    detalhes = {
        "PREVISÃO DE INAUGURAÇÃO": "SEM PREVISÃO",
        "SOLICITANTE": "NÃO INFORMADO",
        "STATUS DE BLOQUEIO PROJETO": "NÃO",
        "Bloqueio_Cadastro PBM": "NÃO",
        "Bloqueio_Treinamentos Comercial": "NÃO",
        "Bloqueio_OLs": "NÃO",
        "Bloqueio_Cadastro Distribuidor": "NÃO"
    }
    
    try:
        texto_pagina = driver.find_element(By.TAG_NAME, "body").text.replace("\n", " || ")
        m_prev = re.search(r'Previsão de inauguração[:\s\|]+(.*?)(?:\|\||$)', texto_pagina, re.IGNORECASE)
        if m_prev:
            val = m_prev.group(1).strip()
            if val and "||" not in val: detalhes["PREVISÃO DE INAUGURAÇÃO"] = val[:30]
                
        m_sol = re.search(r'Solicitante[:\s\|]+(.*?)(?:\|\||$)', texto_pagina, re.IGNORECASE)
        if m_sol:
            val_sol = m_sol.group(1).strip()
            if val_sol and "||" not in val_sol: detalhes["SOLICITANTE"] = val_sol[:50]
                
        cards = driver.find_elements(By.XPATH, "//*[contains(@class, 'card') or contains(@class, 'kanban-item') or contains(@class, 'task-card')]")
        lista_cards_info = []
        for c in cards:
            try:
                html = c.get_attribute('outerHTML').lower()
                txt = remover_acentos((c.get_attribute('textContent') or "").lower())
                lista_cards_info.append((html, txt))
            except: pass
                
        def verifica_bloqueio(palavras_chave):
            for html, txt in lista_cards_info:
                if any(p in txt for p in palavras_chave):
                    if 'lock' in html or 'bloquead' in html or 'disabled' in html: return "SIM"
            return "NÃO"
            
        detalhes["Bloqueio_Cadastro PBM"] = verifica_bloqueio(["pbm", "camila", "fernanda lacerda", "fernanda"])
        detalhes["Bloqueio_Treinamentos Comercial"] = verifica_bloqueio(["treinamento", "thais", "marciel"])
        detalhes["Bloqueio_OLs"] = verifica_bloqueio(["ol's", "ols", "termo ol"])
        detalhes["Bloqueio_Cadastro Distribuidor"] = verifica_bloqueio(["distribuidor", "distribuidora"])
        
        if "SIM" in [detalhes["Bloqueio_Cadastro PBM"], detalhes["Bloqueio_Treinamentos Comercial"], detalhes["Bloqueio_OLs"], detalhes["Bloqueio_Cadastro Distribuidor"]]:
            detalhes["STATUS DE BLOQUEIO PROJETO"] = "SIM"
            
    except: pass
    return detalhes

if __name__ == "__main__":
    driver = None
    lista_base_projetos = []
    # Marca o tempo da rodada
    timestamp_rodada = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

    try:
        options = Options()
        options.add_argument("--start-maximized") 
        servico = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=servico, options=options)
        
        driver.get("https://radar.farmarcas.com.br/projetos?myProjects=false&view=1") 
        input("\n⌨️  Faca login, role ate o fim e pressione [ENTER]...")
        
        cards_de_projeto = driver.find_elements(By.XPATH, XPATH_TODOS_OS_CARDS_PROJETO)
        projetos_unicos = {}
        for card in cards_de_projeto:
            try:
                texto_do_card = card.get_attribute('innerText') or card.get_attribute('textContent')
                dado = extrair_dados_do_card_texto(texto_do_card or "")
                if dado and dado['ID_PROJETO']: projetos_unicos[dado['ID_PROJETO']] = dado
            except: pass
                
        dados_todos_projetos = list(projetos_unicos.values())

        for i, projeto in enumerate(dados_todos_projetos):
            try:
                driver.get(f"https://radar.farmarcas.com.br/projetos/{projeto['ID_PROJETO']}")
                time.sleep(3) 
                detalhes_internos = extrair_informacoes_internas(driver)
                # Adiciona a data/hora da rodada no projeto
                projeto_completo = {**projeto, **detalhes_internos, 'D_H_EXTRACAO': timestamp_rodada}
                lista_base_projetos.append(projeto_completo)
                print(f"✅ [{i+1}/{len(dados_todos_projetos)}] ID {projeto['ID_PROJETO']}...")
            except: pass

    except Exception as e: print(f"❌ Erro: {e}")
    finally:
        if lista_base_projetos:
            df = pd.DataFrame(lista_base_projetos)
            ordem_colunas = [
                'ID_PROJETO', 'RAZÃO SOCIAL', 'STATUS DA LOJA', 'DATA DE CRIAÇÃO',
                'PREVISÃO DE INAUGURAÇÃO', 'STATUS DE BLOQUEIO PROJETO',
                'Bloqueio_Cadastro PBM', 'Bloqueio_Treinamentos Comercial', 
                'Bloqueio_OLs', 'Bloqueio_Cadastro Distribuidor',
                'CNPJ', 'CNPJ LIMPO', 'SOLICITANTE', 'D_H_EXTRACAO' # <--- NOVA COLUNA (N / 14)
            ]
            df[ordem_colunas].to_excel(OUTPUT_EXCEL_PATH, index=False)
            print(f"🎉 SUCESSO!")
        if driver: driver.quit()