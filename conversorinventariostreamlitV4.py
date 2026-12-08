import streamlit as st
import pandas as pd
import os
import glob
from openpyxl.utils import get_column_letter
from datetime import datetime
import json
import tempfile
import io
import re

# =====================================================================================
# FUNÇÃO UNIFICADA: PROCESSA O ARQUIVO INDEPENDENTE DO TIPO
# =====================================================================================
def processar_arquivo_generico(caminho_csv):
    """
    Lê um arquivo CSV e tenta identificar automaticamente se é PRODUTO ACABADO
    ou BOBINA baseando-se na estrutura dos dados.
    """
    try:
        try:
            df = pd.read_csv(caminho_csv, header=None, encoding='utf-8', dtype=str)
        except UnicodeDecodeError:
            df = pd.read_csv(caminho_csv, header=None, encoding='latin1', dtype=str)
    except Exception as e:
        return None, f"Erro ao ler arquivo: {e}"

    dados_processados = []
    
    if df.empty:
        return pd.DataFrame(), None

    for index, row in df.iterrows():
        if len(row) < 4:
            continue

        col_zero = str(row[0]).strip()
        
        # Filtro de sujeira (ignora o cabeçalho "DATE,..." ou linhas vazias)
        if "date" in col_zero.lower() or not col_zero or not col_zero[0].isdigit():
            continue

        # ====================================================================
        # DETECTOR AUTOMÁTICO DE FORMATO DO CSV (CELULARES/APPS DIFERENTES)
        # ====================================================================
        # Se a primeira coluna tem espaço e é grande (ex: "2026-06-21 11:40:14 -0300")
        if len(col_zero) > 10 and " " in col_zero:
            # FORMATO NOVO (Ex: N6F7)
            partes_dt = col_zero.split(" ")
            dt_leitura_original = partes_dt[0] # Pega só o '2026-06-21'
            hr_leitura = partes_dt[1] if len(partes_dt) > 1 else ""
            
            # O dado lido (CODECONTENT) está na coluna 4 (índice 3)
            dados_lidos = str(row[3]).strip() if len(row) > 3 else ""
            coluna_tipo = str(row[4]).strip() if len(row) > 4 else ""
            
            # Converte a data de YYYY-MM-DD para DD/MM/YYYY
            try:
                obj_date = datetime.strptime(dt_leitura_original, '%Y-%m-%d')
                dt_formatada = obj_date.strftime('%d/%m/%Y')
            except:
                dt_formatada = dt_leitura_original

        else:
            # FORMATO ANTIGO (Ex: N6F4)
            dt_leitura_original = col_zero
            hr_leitura = str(row[1]).strip() if len(row) > 1 else ""
            
            # O dado lido (CODECONTENT) está na coluna 5 (índice 4)
            coluna_tipo = str(row[3]).strip() if len(row) > 3 else ""
            dados_lidos = str(row[4]).strip() if len(row) > 4 else ""

            # Converte a data de MM-DD-YYYY para DD/MM/YYYY
            try:
                obj_date = datetime.strptime(dt_leitura_original, '%m-%d-%Y')
                dt_formatada = obj_date.strftime('%d/%m/%Y')
            except:
                dt_formatada = dt_leitura_original


        # Estrutura padrão da linha
        nova_linha = {
            "Data da Leitura": dt_formatada,
            "Hora da Leitura": hr_leitura,
            "Filial": None,
            "Código": None,
            "Armazém": None,
            "Lote": None,
            "Peso": None,
            "Localização": os.path.splitext(os.path.basename(caminho_csv))[0]
        }

        # ====================================================================
        # TESTE 1: É PRODUTO ACABADO CLÁSSICO? (Padrão: "XXX-XXX - YYY")
        # ====================================================================
        processado_como_pa = False
        if " -" in dados_lidos:
            try:
                partes_maiores = dados_lidos.split(" -", 1)
                
                parte_esq = partes_maiores[0].split("-")
                filial = parte_esq[0].strip() if len(parte_esq) > 0 else ""
                codigo = parte_esq[1].strip() if len(parte_esq) > 1 else ""
                
                parte_dir = partes_maiores[1].split("-") if len(partes_maiores) > 1 else []
                
                armazem = parte_dir[0].strip() if len(parte_dir) > 0 else ""
                lote = parte_dir[1].strip() if len(parte_dir) > 1 else ""
                peso_str = parte_dir[2].strip() if len(parte_dir) > 2 else "0"
                
                try:
                    peso_val = float(peso_str) / 1000.0
                except:
                    peso_val = None

                nova_linha["Filial"] = filial
                nova_linha["Código"] = codigo
                nova_linha["Armazém"] = armazem
                nova_linha["Lote"] = lote
                nova_linha["Peso"] = peso_val
                
                dados_processados.append(nova_linha)
                processado_como_pa = True
            except Exception:
                pass
        
        if processado_como_pa:
            continue

        # ====================================================================
        # TESTE 2: É BOBINA? (Ou Bobina com estrutura completa)
        # ====================================================================
        
        lote_b = "erro"
        peso_b = None 

        # CASO 1: CODE128 (Asteriscos)
        if coluna_tipo == 'Code128' or '*' in dados_lidos:
            if ' ' in dados_lidos:
                 lote_b, peso_b = "erro de leitura", None
            elif '*' in dados_lidos:
                try:
                    partes = dados_lidos.split('*')
                    if dados_lidos.startswith('*'): 
                        lote_b = partes[3].strip()
                        peso_b = float(partes[2].strip()) / 1000.0
                    else: 
                        lote_b = partes[2].strip()
                        peso_b = float(partes[1].strip()) / 1000.0
                except:
                    lote_b, peso_b = "erro Code128/*", None
            elif dados_lidos.isdigit() and len(dados_lidos) <= 5:
                 try:
                    peso_b, lote_b = float(dados_lidos)/1000.0, ""
                 except:
                    peso_b, lote_b = None, dados_lidos
            else:
                 lote_b, peso_b = dados_lidos, None

        # CASO 2: QR CODE / DATAMATRIX
        elif coluna_tipo in ['QR_CODE', 'QR', 'CODE_39', 'CODE_128'] or '{' in dados_lidos or ',' in dados_lidos:
            
            # 2.1 JSON
            if '{' in dados_lidos and '}' in dados_lidos:
                try:
                    partes = dados_lidos.split('{', 1)
                    identificador = partes[0].strip('"-')
                    dados_json = json.loads('{' + partes[1])
                    peso_b = float(dados_json.get('peso', 0))
                    lote_b = identificador
                except:
                    lote_b = "erro QR/JSON"

            # 2.2 NOVO FORMATO COM VÍRGULA
            elif ',' in dados_lidos and '-' in dados_lidos:
                try:
                    partes_virgula = dados_lidos.split(',')
                    
                    if len(partes_virgula) > 1 and partes_virgula[-1].replace('.', '', 1).isdigit():
                        peso_decimal = partes_virgula[-1].strip()
                        
                        parte_lote_completa = ','.join(partes_virgula[:-1])
                        partes_hifen = parte_lote_completa.split('-')
                        
                        # Extração de Filial/Código/Armazém se disponível
                        if len(partes_hifen) >= 4:
                            nova_linha["Filial"] = partes_hifen[0].strip()
                            nova_linha["Código"] = partes_hifen[1].strip()
                            nova_linha["Armazém"] = partes_hifen[2].strip()

                        lote_b = partes_hifen[-2].strip()
                        
                        peso_completo_str = f"{partes_hifen[-1].strip()},{peso_decimal}"
                        peso_b = float(peso_completo_str.replace(',', '.'))
                        
                    else:
                        raise ValueError("Formato virgula invalido")
                except:
                    try:
                        partes = dados_lidos.split('-')
                        lote_b = partes[3].strip()
                        peso_b = peso_em_toneladas(partes[-1])
                    except:
                        lote_b = "erro QR/FormatoVirgula"
            
            # 2.3 Formato Antigo (Só hifens)
            else:
                 try:
                     partes = dados_lidos.split('-')
                     if len(partes) >= 4:
                        lote_b = partes[3].strip() 
                        peso_b = peso_em_toneladas(partes[-1])
                     else:
                        lote_b = dados_lidos
                        peso_b = None
                 except:
                     lote_b = dados_lidos
                     peso_b = None

        else:
            lote_b = dados_lidos
            peso_b = None 
        
        nova_linha["Lote"] = lote_b
        nova_linha["Peso"] = peso_b
        dados_processados.append(nova_linha)

    return pd.DataFrame(dados_processados), None

# =====================================================================================
# LEITOR DE MÃO (Tomate MDK 103S): FUNÇÕES DE PROCESSAMENTO
# =====================================================================================
PREFIXO_LOC = "LOC:"
COR_DUPLICADO = "FFF6CC"   # amarelo
COR_SEM_LOC = "FFE8CC"     # laranja
COR_ERRO = "FFD9D9"        # vermelho


def peso_em_toneladas(texto_peso):
    """
    Converte o peso escrito na etiqueta para TONELADAS.
      - Sem ponto (ex: 722, 12500): está em kg  -> divide por 1000 (0,722 t / 12,5 t). Igual era antes.
      - Com ponto (ex: 6.11):       já está em t -> usa direto (6,11 t).
        Proteção: se der 100 ou mais, não é tonelada (nenhuma bobina pesa isso) -> trata como kg.
    Se o texto não for número, dá erro (ValueError) e quem chamou trata, como já fazia antes.
    """
    texto_peso = str(texto_peso).strip()
    valor = float(texto_peso)
    if "." in texto_peso and valor < 100:
        return valor
    return valor / 1000.0

def interpretar_etiqueta_fornecedor(texto):
    """
    Etiqueta que NÃO é da Dox (etiqueta do fornecedor, bobina ainda não reetiquetada).
    Usa as mesmas regras da aba App Celular para achar o LOTE e o PESO:
      1. Código de barras com asteriscos:  *X*12500*ABC123*   -> lote ABC123, peso 12,5 t
      2. QR com dados entre chaves:        ABC123{"peso": 12.5} -> lote ABC123, peso 12,5 t
      3. Hífens com vírgula no peso:       01-COD-02-ABC123-12,500 -> lote ABC123, peso 12,5 t
      4. Só hífens (4 partes ou mais):     A-B-C-ABC123-12500 -> lote ABC123, peso 12,5 t
      5. Só números, até 5 dígitos:        12500 -> é só o peso, sem lote (vira erro)
      6. Qualquer outra coisa:             o texto inteiro é o lote, sem peso
    Filial, código e armazém são preenchidos depois (unidade do topo + estoque do Protheus).
    """
    lote, peso = "", None
    try:
        if "*" in texto:
            partes = texto.split("*")
            if texto.startswith("*"):
                lote, peso = partes[3].strip(), float(partes[2].strip()) / 1000.0
            else:
                lote, peso = partes[2].strip(), float(partes[1].strip()) / 1000.0
        elif "{" in texto and "}" in texto:
            lote = texto.split("{", 1)[0].strip('"- ')
            achou = re.search(r'"?PESO"?\s*:\s*"?(\d+(?:[.,]\d+)?)', texto)
            peso = float(achou.group(1).replace(",", ".")) if achou else None
        elif "," in texto and "-" in texto:
            partes_v = texto.split(",")
            decimal = partes_v[-1].strip()
            if len(partes_v) > 1 and decimal.replace(".", "", 1).isdigit():
                hifens = ",".join(partes_v[:-1]).split("-")
                lote = hifens[-2].strip()
                peso = float(f"{hifens[-1].strip()}.{decimal}")
            else:
                hifens = texto.split("-")
                lote, peso = hifens[3].strip(), float(hifens[-1].strip()) / 1000.0
        elif len(texto.split("-")) >= 4:
            hifens = texto.split("-")
            lote = hifens[3].strip()
            try:
                peso = peso_em_toneladas(hifens[-1])
            except ValueError:
                peso = None
        elif texto.isdigit() and len(texto) <= 5:
            return {"tipo": "erro", "motivo": f'Só o peso, sem lote: "{texto}"'}
        else:
            lote = texto
    except (IndexError, ValueError):
        return {"tipo": "erro", "motivo": f'Etiqueta não reconhecida: "{texto}"'}

    if not lote:
        return {"tipo": "erro", "motivo": f'Etiqueta sem lote: "{texto}"'}
    return {"tipo": "fornecedor", "Lote": lote, "Peso": peso}


def interpretar_leitura_mao(texto):
    """
    Recebe o texto de UMA leitura e devolve um dicionário com o tipo:
      - {"tipo": "local", "local": "N4F1"}
      - {"tipo": "item", "Filial":..., "Código":..., "Armazém":..., "Lote":..., "Peso":...}
      - {"tipo": "erro", "motivo": "..."}
    Padrão do item: FILIAL-PRODUTO -ARMAZÉM-LOTE-PESO
    """
    texto = str(texto).strip().upper()   # tudo em maiúsculo (o leitor às vezes manda minúsculo, ex: Caps Lock)

    # É uma localização? (QR com prefixo LOC:)
    if texto.upper().startswith(PREFIXO_LOC):
        local = texto[len(PREFIXO_LOC):].strip()
        if local:
            return {"tipo": "local", "local": local}
        return {"tipo": "erro", "motivo": "QR de localização sem nome"}

    # Não tem cara de etiqueta Dox (começa com "05-" e tem o " -")? Tenta como etiqueta de fornecedor
    if not (re.match(r"^\d{2}-", texto) and " -" in texto):
        return interpretar_etiqueta_fornecedor(texto)

    lado_esq, lado_dir = texto.split(" -", 1)
    partes_esq = lado_esq.split("-", 1)
    partes_dir = lado_dir.split("-")

    if len(partes_esq) < 2 or len(partes_dir) < 3:
        return {"tipo": "erro", "motivo": f'Fora do padrão: "{texto}"'}

    filial = partes_esq[0].strip()
    codigo = partes_esq[1].strip()
    armazem = partes_dir[0].strip()
    lote = "-".join(partes_dir[1:-1]).strip()   # tudo entre o armazém e o peso
    peso_txt = partes_dir[-1].strip().replace(",", ".")

    try:
        peso = float(peso_txt) / 1000.0
    except ValueError:
        return {"tipo": "erro", "motivo": f'Peso inválido: "{texto}"'}

    if not all([filial, codigo, armazem, lote]):
        return {"tipo": "erro", "motivo": f'Campo vazio: "{texto}"'}

    return {"tipo": "item", "Filial": filial, "Código": codigo, "Armazém": armazem,
            "Lote": lote, "Peso": peso}


def processar_planilha_leitor(arquivo):
    """
    Lê a planilha gerada pelo leitor de mão (todas as abas, célula por célula,
    de cima para baixo) e devolve um DataFrame com os itens já separados.
    Cada aba/arquivo começa SEM localização (não herda do anterior).
    """
    abas = pd.read_excel(arquivo, sheet_name=None, header=None, dtype=str)
    linhas = []

    for _, df in abas.items():
        local_atual = None
        for _, row in df.iterrows():
            for valor in row:
                if pd.isna(valor) or not str(valor).strip():
                    continue
                r = interpretar_leitura_mao(valor)

                if r["tipo"] == "local":
                    local_atual = r["local"]
                    continue

                if r["tipo"] == "erro":
                    linhas.append({"Filial": "", "Código": "", "Armazém": "", "Lote": "",
                                   "Peso": None, "Localização": local_atual or "SEM LOCALIZAÇÃO",
                                   "Observação": r["motivo"], "_status": "erro", "_fornecedor": False})
                    continue

                fornecedor = r["tipo"] == "fornecedor"
                linhas.append({"Filial": "" if fornecedor else r["Filial"],
                               "Código": "" if fornecedor else r["Código"],
                               "Armazém": "" if fornecedor else r["Armazém"],
                               "Lote": r["Lote"], "Peso": r["Peso"],
                               "Localização": local_atual or "SEM LOCALIZAÇÃO",
                               "Observação": "" if local_atual else "Lido antes de qualquer QR de localização",
                               "_status": "ok" if local_atual else "semloc",
                               "_fornecedor": fornecedor})

    return pd.DataFrame(linhas, columns=["Filial", "Código", "Armazém", "Lote", "Peso",
                                         "Localização", "Observação", "_status", "_fornecedor"])


def conferir_filial(df_mao, unidade):
    """
    Confere a filial das etiquetas Dox com a unidade escolhida no topo.
      - Maioria das leituras de outra filial: a unidade escolhida deve estar errada -> bloqueia
        (não grava na base nem compara com o estoque).
      - Poucas leituras de outra filial (ex: bobina transferida com etiqueta antiga): só essas
        viram erro (vermelho, não gravam); o resto segue normal.
    Devolve (df, bloquear, n_outra, n_itens, filiais_outra).
    """
    df = df_mao.copy()
    itens = df["_status"] != "erro"
    filial_norm = df["Filial"].fillna("").astype(str).str.strip().str.zfill(2)
    diferente = itens & (df["Filial"].fillna("") != "") & (filial_norm != unidade)
    etiquetas_dox = itens & (df["Filial"].fillna("") != "")   # fornecedor não tem filial
    n_outra, n_itens = int(diferente.sum()), int(etiquetas_dox.sum())
    filiais_outra = sorted(set(filial_norm[diferente]))
    bloquear = n_itens > 0 and n_outra > n_itens / 2
    if n_outra and not bloquear:
        aviso = df.loc[diferente, "Filial"].apply(
            lambda f: f"Etiqueta da filial {f}, diferente da unidade selecionada ({unidade})")
        df.loc[diferente, "Observação"] = [f"{a} | {o}" if o else a
                                           for a, o in zip(aviso, df.loc[diferente, "Observação"])]
        df.loc[diferente, "_status"] = "erro"
    return df, bloquear, n_outra, n_itens, filiais_outra


def completar_fornecedor(df_mao, unidade):
    """
    Etiquetas de fornecedor não trazem filial, código nem armazém:
      - Filial  = unidade escolhida no topo
      - Código e Armazém = buscados no estoque do Protheus (Dados_Estoque) pelo lote, na mesma unidade
    Devolve (df, n_fornecedor, n_nao_encontrados, aviso).
    """
    df = df_mao.copy()
    forn = df["_fornecedor"].fillna(False).astype(bool) & (df["_status"] != "erro")
    n_forn = int(forn.sum())
    if not n_forn:
        return df, 0, 0, ""
    df.loc[forn, "Filial"] = unidade

    aviso, achados = "", None
    try:
        estoque, _ = carregar_estoque()
        est = estoque.copy()
        for col in ("FILIAL", "LOTE", "COD", "ARMAZEM"):
            if col not in est.columns:
                est[col] = ""
            est[col] = est[col].astype(str).str.strip()
        est = est[est["FILIAL"].str.startswith(f"{unidade}-") & (est["LOTE"] != "")]
        achados = {}
        for lote, grupo in est.groupby("LOTE", sort=False):
            achados[lote.upper()] = (grupo["COD"].iloc[0], " / ".join(dict.fromkeys(grupo["ARMAZEM"])))
    except Exception:
        aviso = ("Não consegui consultar o estoque do Protheus agora: as etiquetas de fornecedor "
                 "ficaram sem código e armazém.")

    n_nao = 0
    for i in df.index[forn]:
        lote = df.at[i, "Lote"]
        if achados is None:
            obs = "Etiqueta de fornecedor - Protheus não consultado"
        elif lote in achados:
            df.at[i, "Código"], df.at[i, "Armazém"] = achados[lote]
            obs = "Etiqueta de fornecedor"
        else:
            obs = "Etiqueta de fornecedor - lote não encontrado no Protheus"
            n_nao += 1
        anterior = df.at[i, "Observação"]
        df.at[i, "Observação"] = f"{obs} | {anterior}" if anterior else obs
    return df, n_forn, n_nao, aviso


def marcar_duplicados(df):
    """Marca os lotes lidos mais de uma vez (todas as ocorrências)."""
    df = df.copy()
    df["_dup"] = False
    itens = df["_status"] != "erro"
    contagem = df.loc[itens, "Lote"].value_counts()
    repetidos = contagem[contagem > 1]

    for lote, qtd in repetidos.items():
        mask = itens & (df["Lote"] == lote)
        df.loc[mask, "_dup"] = True
        aviso = f"Lote duplicado ({qtd} leituras)"
        df.loc[mask, "Observação"] = df.loc[mask, "Observação"].apply(
            lambda o: f"{o} | {aviso}" if o else aviso)
    return df


def cor_da_linha(status, dup):
    """Prioridade: erro (vermelho) > sem localização (laranja) > duplicado (amarelo)."""
    if status == "erro":
        return COR_ERRO
    if status == "semloc":
        return COR_SEM_LOC
    if dup:
        return COR_DUPLICADO
    return None


def resumo_por_local(df):
    """Quantidade de itens por localização, na ordem em que foram lidos."""
    itens = df[df["_status"] != "erro"]
    if itens.empty:
        return pd.DataFrame(columns=["Localização", "Itens"])
    ordem = list(dict.fromkeys(itens["Localização"]))
    if "SEM LOCALIZAÇÃO" in ordem:
        ordem.remove("SEM LOCALIZAÇÃO")
        ordem.insert(0, "SEM LOCALIZAÇÃO")
    qtd = itens["Localização"].value_counts()
    return pd.DataFrame({"Localização": ordem, "Itens": [int(qtd[l]) for l in ordem]})


def gerar_excel_leitor(df, df_locais, data_inventario="", comparacao=None):
    """Monta o Excel final: aba 'Inventario Geral' (com cores) + aba 'Itens por Localização' + aba 'Info'."""
    from openpyxl.styles import PatternFill, Font

    colunas = ["Filial", "Código", "Descrição", "Armazém", "Lote", "Peso", "Localização", "Observação"]
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df[colunas].to_excel(writer, index=False, sheet_name="Inventario Geral")
        ws = writer.sheets["Inventario Geral"]

        # Cabeçalho em negrito + congelado
        for cell in ws[1]:
            cell.font = Font(bold=True)
        ws.freeze_panes = "A2"

        for i, (status, dup) in enumerate(zip(df["_status"], df["_dup"]), start=2):
            # Colunas de texto ficam como TEXTO (mantém zeros à esquerda); Peso com 3 casas
            for col, nome in enumerate(colunas, start=1):
                ws.cell(row=i, column=col).number_format = "0.000" if nome == "Peso" else "@"

            cor = cor_da_linha(status, dup)
            if cor:
                fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
                for col in range(1, len(colunas) + 1):
                    ws.cell(row=i, column=col).fill = fill

        for col in ws.columns:
            max_len = max((len(str(c.value)) for c in col if c.value is not None), default=0)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 60)

        # Aba 2: itens por localização
        df_locais.to_excel(writer, index=False, sheet_name="Itens por Localização")
        ws2 = writer.sheets["Itens por Localização"]
        for cell in ws2[1]:
            cell.font = Font(bold=True)
        ws2.column_dimensions["A"].width = 24
        ws2.column_dimensions["B"].width = 10
        for i, local in enumerate(df_locais["Localização"], start=2):
            if local == "SEM LOCALIZAÇÃO":
                fill = PatternFill(start_color=COR_SEM_LOC, end_color=COR_SEM_LOC, fill_type="solid")
                ws2.cell(row=i, column=1).fill = fill
                ws2.cell(row=i, column=2).fill = fill
        total = len(df_locais) + 2
        ws2.cell(row=total, column=1, value="Total").font = Font(bold=True)
        ws2.cell(row=total, column=2, value=int(df_locais["Itens"].sum())).font = Font(bold=True)

        # Aba 3: informações do inventário (usada pela aba Ordem de Carregamento)
        pd.DataFrame({"Data do inventário": [data_inventario],
                      "Gerado em": [agora_br().strftime("%d/%m/%Y %H:%M")]}
                     ).to_excel(writer, index=False, sheet_name="Info")
        ws3 = writer.sheets["Info"]
        ws3.column_dimensions["A"].width = 20
        ws3.column_dimensions["B"].width = 20

        # Abas 4 e 5: comparação com o estoque (só se a opção foi marcada)
        if comparacao:
            for nome_aba, chave, cor in (("Falta", "falta", COR_ERRO), ("Sobra", "sobra", "DBEAFE")):
                tabela = comparacao[chave]
                tabela.to_excel(writer, index=False, sheet_name=nome_aba)
                wsx = writer.sheets[nome_aba]
                for cell in wsx[1]:
                    cell.font = Font(bold=True)
                wsx.freeze_panes = "A2"
                fill = PatternFill(start_color=cor, end_color=cor, fill_type="solid")
                for i in range(2, len(tabela) + 2):
                    for j, nome_col in enumerate(tabela.columns, start=1):
                        c = wsx.cell(row=i, column=j)
                        c.fill = fill
                        c.number_format = "0.000" if "(t)" in nome_col else "@"
                for col in wsx.columns:
                    larg = max((len(str(c.value)) for c in col if c.value is not None), default=0)
                    wsx.column_dimensions[get_column_letter(col[0].column)].width = min(larg + 4, 60)

    output.seek(0)
    return output


# =====================================================================================
# ETIQUETAS DE LOCALIZAÇÃO: QR CODE + PDF
# =====================================================================================
LAYOUTS_ETIQUETA = {
    "1 por folha (A4 inteira)": (1, 1),
    "2 por folha (1 x 2)": (1, 2),
    "6 por folha (2 x 3)": (2, 3),
    "12 por folha (3 x 4)": (3, 4),
}

def gerar_qr_png(texto, escala=10):
    """Gera o QR Code em PNG (bytes)."""
    import segno
    buf = io.BytesIO()
    segno.make_qr(texto, error="m").save(buf, kind="png", scale=escala, border=4)
    buf.seek(0)
    return buf


def limpar_lista_locais(texto):
    """Uma localização por linha, sem vazios, sem repetidos, sem o prefixo LOC: se alguém digitou."""
    locais = []
    for linha in texto.splitlines():
        nome = linha.strip()
        if nome.upper().startswith(PREFIXO_LOC):
            nome = nome[len(PREFIXO_LOC):].strip()
        if nome and nome not in locais:
            locais.append(nome)
    return locais


def gerar_pdf_etiquetas(locais, colunas, linhas):
    """Monta o PDF A4 com as etiquetas (QR com 'LOC:' + nome grande embaixo)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader

    largura, altura = A4
    margem = 12 * 2.835  # 12 mm em pontos
    cel_w = (largura - 2 * margem) / colunas
    cel_h = (altura - 2 * margem) / linhas
    por_pagina = colunas * linhas

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setTitle("Etiquetas de Localização")

    for idx, local in enumerate(locais):
        pos = idx % por_pagina
        if idx > 0 and pos == 0:
            c.showPage()
        col = pos % colunas
        lin = pos // colunas
        x = margem + col * cel_w
        y = altura - margem - (lin + 1) * cel_h

        # Borda tracejada para recorte
        c.setDash(4, 3)
        c.setStrokeColorRGB(0.6, 0.6, 0.6)
        c.rect(x + 3, y + 3, cel_w - 6, cel_h - 6)
        c.setDash()

        # Tamanho do texto proporcional à etiqueta
        tam_fonte = max(14, min(cel_w, cel_h) * 0.16)
        espaco_texto = tam_fonte * 1.9

        # QR o maior possível dentro da etiqueta
        lado_qr = min(cel_w * 0.80, cel_h - espaco_texto - 20)
        qr_x = x + (cel_w - lado_qr) / 2
        qr_y = y + espaco_texto + (cel_h - espaco_texto - lado_qr) / 2
        c.drawImage(ImageReader(gerar_qr_png(PREFIXO_LOC + local)), qr_x, qr_y, lado_qr, lado_qr)

        # Nome da localização embaixo (diminui a fonte se o nome for comprido)
        tam_nome = tam_fonte
        while c.stringWidth(local, "Helvetica-Bold", tam_nome) > cel_w * 0.9 and tam_nome > 8:
            tam_nome -= 1
        c.setFont("Helvetica-Bold", tam_nome)
        c.setFillColorRGB(0.15, 0.15, 0.2)
        c.drawCentredString(x + cel_w / 2, y + tam_fonte * 0.9, local)

    c.save()
    buf.seek(0)
    return buf

# =====================================================================================
# DESCRIÇÃO DOS PRODUTOS (aba "Dados_Produtos" atualizada pelo robô)
# =====================================================================================
ID_PLANILHA_SISTEMA = "1jODOp_SJUKWp1UaSmW_xJgkkyqDUexa56_P5QScAv3s"
ABA_PRODUTOS = "Dados_Produtos"

@st.cache_data(ttl=6 * 60 * 60, show_spinner=False)
def carregar_produtos():
    """
    Lê a lista código -> descrição da planilha do robô.
    Fica guardada na memória por 6 horas: só a 1ª conversão nesse período consulta o Google.
    Se der erro, NÃO guarda (tenta de novo na próxima conversão).
    """
    import gspread
    try:
        gc = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    except Exception:
        gc = gspread.service_account(filename="credentials.json")   # quando roda no seu PC
    valores = gc.open_by_key(ID_PLANILHA_SISTEMA).worksheet(ABA_PRODUTOS).get_all_values()
    return {str(l[0]).strip(): str(l[1]).strip() for l in valores[1:] if len(l) >= 2 and str(l[0]).strip()}

# =====================================================================================
# COMPARAÇÃO COM O ESTOQUE DO PROTHEUS (aba "Dados_Estoque" atualizada pelo robô)
# =====================================================================================
@st.cache_data(ttl=10 * 60, show_spinner=False)
def carregar_estoque():
    """
    Lê o estoque (Dados_Estoque) e a hora em que o robô o atualizou (Status_Robo!B2),
    numa única chamada ao Google. Fica guardado por 10 minutos.
    """
    import gspread
    try:
        gc = gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    except Exception:
        gc = gspread.service_account(filename="credentials.json")   # quando roda no seu PC
    blocos = gc.open_by_key(ID_PLANILHA_SISTEMA).values_batch_get(["Dados_Estoque", "Status_Robo!B2"])
    faixas = blocos.get("valueRanges", [])
    valores = faixas[0].get("values", []) if faixas else []
    hora = ""
    if len(faixas) > 1 and faixas[1].get("values"):
        hora = str(faixas[1]["values"][0][0])
    if not valores:
        return pd.DataFrame(), hora
    cab = valores[0]
    linhas = [l + [""] * (len(cab) - len(l)) for l in valores[1:]]
    return pd.DataFrame(linhas, columns=cab), hora


def formatar_ton(v):
    """Mostra o peso com 3 casas e vírgula (ex: 1,338). Vazio se não tiver valor."""
    return "" if pd.isna(v) else f"{v:.3f}".replace(".", ",")


def comparar_com_estoque(df_mao, estoque, unidade):
    """
    Cruza os lotes lidos com o estoque do Protheus da unidade escolhida no topo.
      - Falta: está no Protheus e não foi lido
      - Sobra: foi lido e não está no Protheus
    """
    itens = df_mao[df_mao["_status"] != "erro"]
    filiais = [unidade]
    prefixos = (f"{unidade}-",)   # no Dados_Estoque a filial vem como "05-PINHEIRAL"

    est = estoque.copy()
    for col in ("FILIAL", "LOTE", "COD", "PRODUTO", "ARMAZEM", "QTDE", "DIAS.ESTOQUE"):
        if col not in est.columns:
            est[col] = ""
        est[col] = est[col].astype(str).str.strip()
    est = est[est["FILIAL"].str.startswith(prefixos) & (est["LOTE"] != "")]
    est = est.drop_duplicates(subset=["LOTE", "ARMAZEM"])

    lotes_protheus = set(est["LOTE"])
    lotes_lidos = set(l for l in itens["Lote"] if l)
    encontrados = lotes_lidos & lotes_protheus
    falta = lotes_protheus - lotes_lidos
    sobra = lotes_lidos - lotes_protheus

    df_falta = est[est["LOTE"].isin(falta)].copy()
    df_falta["QTDE"] = pd.to_numeric(df_falta["QTDE"].str.replace(",", "."), errors="coerce")
    df_falta["FILIAL"] = df_falta["FILIAL"].str[:2]          # "05-PINHEIRAL" -> "05"
    df_falta = df_falta.rename(columns={"FILIAL": "Filial", "LOTE": "Lote", "COD": "Código",
                                        "PRODUTO": "Descrição", "ARMAZEM": "Armazém",
                                        "QTDE": "Saldo Protheus (t)", "DIAS.ESTOQUE": "Entrada no estoque"})
    df_falta = df_falta[["Filial", "Armazém", "Lote", "Código", "Descrição", "Saldo Protheus (t)",
                         "Entrada no estoque"]].sort_values(["Filial", "Armazém", "Lote"])

    df_sobra = itens[itens["Lote"].isin(sobra)]
    df_sobra = (df_sobra.groupby("Lote", sort=False)
                .agg({"Filial": "first", "Armazém": "first", "Código": "first", "Descrição": "first",
                      "Peso": "first", "Localização": lambda x: " / ".join(dict.fromkeys(x))})
                .reset_index()[["Filial", "Armazém", "Lote", "Código", "Descrição", "Peso", "Localização"]]
                .rename(columns={"Peso": "Peso lido (t)"}))

    return {
        "filiais": filiais,
        "n_protheus": len(lotes_protheus), "n_lidos": len(lotes_lidos),
        "n_encontrados": len(encontrados), "n_falta": len(falta), "n_sobra": len(sobra),
        "acuracidade": (len(encontrados) / len(lotes_protheus) * 100) if lotes_protheus else None,
        "falta": df_falta.reset_index(drop=True), "sobra": df_sobra,
    }

# =====================================================================================
# BASE DE LOCALIZAÇÃO "VIVA" (aba "Base_Localizacao" na planilha Sistema Dox)
# =====================================================================================
ABA_BASE_LOC = "Base_Localizacao"
CABECALHO_BASE_LOC = ["DATA_HORA", "FILIAL", "ARMAZEM", "LOTE", "CODIGO", "LOCALIZACAO", "ORIGEM"]
DIAS_LEITURA_ANTIGA = 30   # no roteiro, leituras mais velhas que isso ficam em amarelo


def agora_br():
    """Data/hora de Brasília (o servidor do Streamlit Cloud fica em outro fuso)."""
    from datetime import timezone, timedelta
    return datetime.now(timezone(timedelta(hours=-3))).replace(tzinfo=None)


def _cliente_google():
    """Conexão com o Google Sheets (Secrets no site; credentials.json quando roda no PC)."""
    import gspread
    try:
        return gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    except Exception:
        return gspread.service_account(filename="credentials.json")


def linhas_para_base(df_mao, origem):
    """Monta as linhas a gravar: só itens válidos e COM localização."""
    agora = agora_br().strftime("%d/%m/%Y %H:%M:%S")
    ok = df_mao[(df_mao["_status"] != "erro") & (df_mao["Localização"] != "SEM LOCALIZAÇÃO")]
    return [[agora, r["Filial"], r["Armazém"], r["Lote"], r["Código"], r["Localização"], origem]
            for _, r in ok.iterrows()]


def gravar_base_localizacao(linhas):
    """Acrescenta as linhas no final da aba, numa única chamada. Tenta de novo se der 429."""
    import time
    from gspread.exceptions import APIError
    if not linhas:
        return 0
    aba = _cliente_google().open_by_key(ID_PLANILHA_SISTEMA).worksheet(ABA_BASE_LOC)
    for tentativa in range(3):
        try:
            aba.append_rows(linhas, value_input_option="RAW")
            carregar_base_localizacao.clear()   # a próxima consulta já vê as leituras novas
            return len(linhas)
        except APIError as e:
            if ("429" in str(e) or "Quota" in str(e)) and tentativa < 2:
                time.sleep(20)
                continue
            raise


def montar_base(valores, hoje=None, filial=None):
    """
    Recebe as linhas da aba (com cabeçalho) e devolve (só da filial pedida, se informada):
      - base:  {lote: [localizações da leitura MAIS RECENTE]}
      - lidos: {lote: ("06/10 · há 2 dias", dias)}
    """
    hoje = hoje or agora_br()
    mais_recente = {}   # lote -> (data, [locais])
    for linha in valores[1:]:
        if len(linha) < 6:
            continue
        data_txt, lote, local = linha[0].strip(), linha[3].strip(), linha[5].strip()
        if not lote or not local:
            continue
        if filial and linha[1].strip().zfill(2) != filial:
            continue                          # leitura de outra unidade
        try:
            data = datetime.strptime(data_txt, "%d/%m/%Y %H:%M:%S")
        except ValueError:
            continue
        atual = mais_recente.get(lote)
        if atual is None or data > atual[0]:
            mais_recente[lote] = (data, [local])
        elif data == atual[0] and local not in atual[1]:
            atual[1].append(local)            # mesma leitura em 2 locais

    base, lidos = {}, {}
    for lote, (data, locais) in mais_recente.items():
        base[lote] = locais
        dias = (hoje.date() - data.date()).days
        quando = "hoje" if dias <= 0 else ("há 1 dia" if dias == 1 else f"há {dias} dias")
        lidos[lote] = (f"{data.strftime('%d/%m')} - {quando}", dias)
    return base, lidos


@st.cache_data(ttl=10 * 60, show_spinner=False)
def carregar_base_localizacao():
    """Lê a Base de Localização inteira (1 chamada). Fica guardada por 10 minutos."""
    valores = _cliente_google().open_by_key(ID_PLANILHA_SISTEMA).worksheet(ABA_BASE_LOC).get_all_values()
    return valores

# =====================================================================================
# LOCALIZAR LOTE: FUNÇÕES
# =====================================================================================
def buscar_lote(termo, valores_base, estoque, filial=None):
    """
    Procura o lote digitado na Base de Localização e no estoque do Protheus.
      1º) tenta achar o lote EXATO (qualquer tamanho, ex: 07700401003, MIX 03, 1234)
      2º) se não achar, lista todos os lotes que COMEÇAM com o que foi digitado
    Devolve (lista de lotes encontrados, True se achou o lote exato).
    """
    termo = termo.strip().upper()
    if not termo:
        return [], True
    achados = _buscar_lote_com(lambda l: l.upper() == termo, valores_base, estoque, filial)
    if achados:
        return achados, True
    return _buscar_lote_com(lambda l: l.upper().startswith(termo), valores_base, estoque, filial), False


def _buscar_lote_com(confere, valores_base, estoque, filial=None):
    """Procura na base e no estoque os lotes que passam no teste 'confere' (só da filial, se informada)."""

    # 1) Base de Localização: leitura mais recente de cada lote
    leituras = {}
    for linha in valores_base[1:]:
        if len(linha) < 6 or not confere(linha[3].strip()):
            continue
        if filial and linha[1].strip().zfill(2) != filial:
            continue                          # leitura de outra unidade
        try:
            data = datetime.strptime(linha[0].strip(), "%d/%m/%Y %H:%M:%S")
        except ValueError:
            continue
        lote = linha[3].strip()
        atual = leituras.get(lote)
        if atual is None or data > atual["data"]:
            leituras[lote] = {"data": data, "locais": [linha[5].strip()], "filial": linha[1].strip(),
                              "armazem": linha[2].strip(), "codigo": linha[4].strip(),
                              "origem": linha[6].strip() if len(linha) > 6 else ""}
        elif data == atual["data"] and linha[5].strip() not in atual["locais"]:
            atual["locais"].append(linha[5].strip())

    # 2) Estoque do Protheus: saldo por lote
    saldos = {}
    if estoque is not None and not estoque.empty and "LOTE" in estoque.columns:
        est = estoque.copy()
        for col in ("LOTE", "ARMAZEM", "COD", "PRODUTO", "QTDE", "FILIAL"):
            est[col] = est[col].astype(str).str.strip() if col in est.columns else ""
        est = est[est["LOTE"].map(confere)].drop_duplicates(subset=["LOTE", "ARMAZEM", "FILIAL"])
        if filial:
            est = est[est["FILIAL"].str.startswith(f"{filial}-")]   # "05-PINHEIRAL"
        est["QTDE"] = pd.to_numeric(est["QTDE"].str.replace(",", "."), errors="coerce").fillna(0)
        for lote, grupo in est.groupby("LOTE"):
            saldos[lote] = {"saldo": float(grupo["QTDE"].sum()),
                            "armazens": ", ".join(sorted(set(grupo["ARMAZEM"]))),
                            "codigo": grupo["COD"].iloc[0], "produto": grupo["PRODUTO"].iloc[0],
                            "filial": grupo["FILIAL"].iloc[0][:2]}

    # 3) Junta as duas fontes
    resultado = []
    hoje = agora_br().date()
    for lote in sorted(set(leituras) | set(saldos)):
        l, s = leituras.get(lote), saldos.get(lote)
        dias = (hoje - l["data"].date()).days if l else None
        resultado.append({
            "lote": lote,
            "locais": l["locais"] if l else [],
            "data": l["data"] if l else None,
            "dias": dias,
            "filial": (l or {}).get("filial") or (s or {}).get("filial", ""),
            "armazem": (l or {}).get("armazem") or (s or {}).get("armazens", ""),
            "codigo": (l or {}).get("codigo") or (s or {}).get("codigo", ""),
            "produto": (s or {}).get("produto", ""),
            "origem": (l or {}).get("origem", ""),
            "saldo": s["saldo"] if s else None,
            "armazens_saldo": s["armazens"] if s else "",
        })
    return resultado

# =====================================================================================
# ORDEM DE CARREGAMENTO: FUNÇÕES
# =====================================================================================
def ler_base_inventario(arquivos, filial=None):
    """
    Lê um ou mais Excel de inventário (gerados pelo Leitor de Mão ou pelo App Celular)
    e devolve:
      - base: {lote: [localizações]}
      - datas: lista de datas do inventário encontradas (aba 'Info' do Leitor de Mão)
    """
    base = {}
    datas = []
    for arq in arquivos:
        abas = pd.read_excel(arq, sheet_name=None, dtype=str)
        df = abas.get("Inventario Geral")
        if df is None or "Lote" not in df.columns or "Localização" not in df.columns:
            raise ValueError(f'O arquivo "{arq.name}" não tem a aba "Inventario Geral" com as colunas Lote e Localização.')

        filiais = df["Filial"] if "Filial" in df.columns else [None] * len(df)
        for lote, local, fil in zip(df["Lote"], df["Localização"], filiais):
            if pd.isna(lote) or pd.isna(local):
                continue
            if filial and not pd.isna(fil) and str(fil).strip() and str(fil).strip().zfill(2) != filial:
                continue                      # item de outra unidade
            lote, local = str(lote).strip(), str(local).strip()
            if not lote or not local or local == "SEM LOCALIZAÇÃO":
                continue
            base.setdefault(lote, [])
            if local not in base[lote]:
                base[lote].append(local)

        info = abas.get("Info")
        if info is not None and "Data do inventário" in info.columns and not info.empty:
            datas.append(str(info["Data do inventário"].iloc[0]).strip())
    return base, datas


def buscar_local(base, lote):
    """Procura o lote na base (também tenta com zeros à esquerda, caso algum tenha se perdido)."""
    if lote in base:
        return base[lote]
    if lote.isdigit():
        for chave in (lote.lstrip("0"), lote.zfill(11)):
            if chave in base:
                return base[chave]
    return []


# Palavra que identifica cada unidade no cabeçalho do PDF ("Filial: DOX - FILIAL PINHEIRAL")
PALAVRAS_UNIDADE = {"05": "PINHEIRAL", "02": "BICAS", "01": "FRANCISCO"}


def unidade_da_ordem(filial_txt):
    """Descobre de qual unidade é a ordem pelo texto do cabeçalho. Vazio se não reconhecer."""
    texto = (filial_txt or "").upper()
    for codigo, palavra in PALAVRAS_UNIDADE.items():
        if palavra in texto:
            return codigo
    return ""


def ler_ordem_carregamento(arquivo):
    """
    Lê o PDF 'Pick-list de Carregamento' do Protheus e devolve:
      - cab: {'precarga', 'carga'}
      - itens: lista com seq, descrição, qtd, lote, cliente e a posição da coluna 'Localizac'
    """
    import re
    import pdfplumber
    from collections import defaultdict

    itens, cab, filial_txt = [], {}, ""
    with pdfplumber.open(arquivo) as pdf:
        for num_pag, pag in enumerate(pdf.pages):
            palavras = pag.extract_words()
            linhas = defaultdict(list)
            for w in palavras:
                linhas[round(w["top"])].append(w)

            col_loc = [w for w in palavras if w["text"].startswith("Localiza")]
            col_cli = [w for w in palavras if w["text"] == "Cliente"]
            col_mun = [w for w in palavras if w["text"] == "Municipio"]
            topos = sorted(linhas)

            for i, topo in enumerate(topos):
                lw = sorted(linhas[topo], key=lambda w: w["x0"])
                textos = [w["text"] for w in lw]

                # Cabeçalho: "... / Filial: DOX - FILIAL PINHEIRAL"
                if not filial_txt and "Filial:" in textos:
                    filial_txt = " ".join(textos[textos.index("Filial:") + 1:])

                # Cabeçalho: a linha de baixo do "Pre-Car" tem os números
                if any(t.startswith("Pre-Car") for t in textos) and i + 1 < len(topos):
                    valores = sorted(linhas[topos[i + 1]], key=lambda w: w["x0"])
                    if len(valores) >= 2:
                        cab = {"precarga": valores[0]["text"], "carga": valores[1]["text"]}

                # Linha de item: começa com Seq de 3 dígitos e tem um lote de 11 dígitos
                if not col_loc or not re.fullmatch(r"\d{3}", textos[0]):
                    continue
                x0_loc, x1_loc = col_loc[0]["x0"], col_loc[0]["x1"]
                lotes = [w for w in lw if re.fullmatch(r"\d{11}", w["text"]) and w["x0"] > x1_loc]
                if not lotes:
                    continue
                antes = [w for w in lw if w["x0"] < x0_loc]   # Seq, Descrição, Qtd Embarca, Qtd Peças
                cliente = ""
                if col_cli and col_mun:
                    cliente = " ".join(w["text"] for w in lw
                                       if col_cli[0]["x0"] - 2 <= w["x0"] < col_mun[0]["x0"] - 2)
                itens.append({
                    "pagina": num_pag, "seq": textos[0],
                    "desc": " ".join(w["text"] for w in antes[1:-2]),
                    "qtd": antes[-2]["text"] if len(antes) >= 3 else "",
                    "lote": lotes[0]["text"], "cliente": cliente,
                    "x0": x0_loc, "x1": x1_loc, "top": lw[0]["top"], "bottom": lw[0]["bottom"],
                })
    cab["filial_txt"] = filial_txt
    return cab, itens


def carimbar_ordem(arquivo, itens, base):
    """Escreve a localização por cima do '_________' da coluna Localizac. Sem localização = fica em branco."""
    from pypdf import PdfReader, PdfWriter
    from reportlab.pdfgen import canvas
    from collections import defaultdict

    arquivo.seek(0)
    leitor = PdfReader(arquivo)
    saida = PdfWriter()
    por_pagina = defaultdict(list)
    for it in itens:
        por_pagina[it["pagina"]].append(it)

    for num_pag, pagina in enumerate(leitor.pages):
        larg, alt = float(pagina.mediabox.width), float(pagina.mediabox.height)
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(larg, alt))
        escreveu = False
        for it in por_pagina.get(num_pag, []):
            locais = buscar_local(base, it["lote"])
            if not locais:
                continue
            escreveu = True
            texto = " / ".join(locais)
            y = alt - it["bottom"]
            largura_col = it["x1"] - it["x0"]
            # Tampa o "_________" com um retângulo branco
            c.setFillColorRGB(1, 1, 1)
            c.rect(it["x0"] - 2, y - 1.5, largura_col + 4, it["bottom"] - it["top"] + 3, stroke=0, fill=1)
            # Diminui a fonte se o texto não couber
            tam = 8.5
            while c.stringWidth(texto, "Helvetica-Bold", tam) > largura_col + 8 and tam > 5:
                tam -= 0.5
            c.setFillColorRGB(0, 0, 0)
            c.setFont("Helvetica-Bold", tam)
            c.drawString(it["x0"] - 1, y + 0.5, texto)
        c.save()
        pagina_saida = saida.add_page(pagina)   # primeiro coloca a página no PDF novo...
        if escreveu:                            # ...depois escreve a localização por cima
            buf.seek(0)
            pagina_saida.merge_page(PdfReader(buf).pages[0])
    return saida


def gerar_roteiro(cab, itens, base, origem_txt, lidos=None):
    """Folha 'Roteiro de Separação': itens agrupados por localização, sem localização no final."""
    from pypdf import PdfReader
    from collections import defaultdict
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=10 * mm, bottomMargin=10 * mm)
    estilos = getSampleStyleSheet()
    elementos = []

    n_ok = sum(1 for it in itens if buscar_local(base, it["lote"]))
    elementos.append(Paragraph(
        f"<b>ROTEIRO DE SEPARAÇÃO</b> &nbsp;&nbsp; Carga {cab.get('carga', '')} &nbsp;-&nbsp; "
        f"Pré-carga {cab.get('precarga', '')}", estilos["Title"]))
    elementos.append(Paragraph(
        f"{len(itens)} itens - {n_ok} localizados - {len(itens) - n_ok} sem localização "
        f"&nbsp;&nbsp;|&nbsp;&nbsp; <i>Localizações conforme {origem_txt}</i>", estilos["Normal"]))
    elementos.append(Spacer(1, 6))

    SEM = "~SEM"  # chave que fica por último na ordenação
    grupos = defaultdict(list)
    for it in itens:
        locais = buscar_local(base, it["lote"])
        grupos[locais[0] if locais else SEM].append((it, locais))

    if lidos is not None:
        dados = [["Localização", "Seq.", "Lote", "Descrição", "Qtd (t)", "Cliente", "Lido em", "OK"]]
        larguras = [38, 12, 26, 74, 16, 50, 36, 12]
    else:
        dados = [["Localização", "Seq.", "Lote", "Descrição", "Qtd (t)", "Cliente", "OK"]]
        larguras = [38, 14, 30, 80, 18, 60, 12]
    estilo = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f2937")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    linha = 1
    for chave in sorted(grupos):
        inicio = linha
        for k, (it, locais) in enumerate(grupos[chave]):
            rotulo = ("SEM LOCALIZAÇÃO" if chave == SEM else chave) if k == 0 else ""
            desc = it["desc"]
            if len(locais) > 1:
                desc += f"  (também em {' / '.join(locais[1:])})"
            if lidos is not None:
                txt, dias = lidos.get(it["lote"], ("", 0)) if locais else ("", 0)
                dados.append([rotulo, it["seq"], it["lote"], desc, it["qtd"], it["cliente"], txt, ""])
                if dias > DIAS_LEITURA_ANTIGA:
                    estilo.append(("BACKGROUND", (6, linha), (6, linha), colors.HexColor("#FFF6CC")))
                    estilo.append(("FONTNAME", (6, linha), (6, linha), "Helvetica-Bold"))
            else:
                dados.append([rotulo, it["seq"], it["lote"], desc, it["qtd"], it["cliente"], ""])
            linha += 1
        if chave == SEM:
            estilo.append(("BACKGROUND", (0, inicio), (-1, linha - 1), colors.HexColor("#FFE8CC")))
        estilo.append(("LINEBELOW", (0, linha - 1), (-1, linha - 1), 1.2, colors.black))
        estilo.append(("FONTNAME", (0, inicio), (0, linha - 1), "Helvetica-Bold"))

    tabela = Table(dados, colWidths=[l * mm for l in larguras], repeatRows=1)
    tabela.setStyle(TableStyle(estilo))
    elementos.append(tabela)
    doc.build(elementos)
    buf.seek(0)
    return PdfReader(buf)


# =====================================================================================
# COLETOR ZEBRA: leituras feitas no celular Zebra, enviadas direto para a planilha
# Abre pelo endereço do site com ?modo=coletor (ex: ...streamlit.app/?modo=coletor&unidade=05)
# =====================================================================================
ABA_COLETOR = "Leituras_Coletor"
CABECALHO_COLETOR = ["DATA_HORA", "FILIAL", "LOCALIZACAO", "LEITURA", "RESULTADO", "LOTE", "PESO", "ENVIO"]

# Visual da tela do Zebra: menos espaço no topo, botões grandes, leituras em letra de máquina
CSS_COLETOR = """
<style>
header[data-testid="stHeader"] {display: none;}
.block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
div.stButton > button {min-height: 3.2rem; font-size: 1.1rem;}
textarea {font-family: monospace !important; font-size: 0.9rem !important;}
</style>
"""


def processar_leituras_texto(linhas):
    """
    Mesma lógica da planilha do Leitor de Mão, mas recebendo a lista de leituras
    bipadas no Zebra (uma por linha), na ordem em que foram lidas.
    Devolve as mesmas colunas de processar_planilha_leitor + a coluna "Leitura" (texto original).
    """
    registros = []
    local_atual = None
    for texto in linhas:
        r = interpretar_leitura_mao(texto)
        if r["tipo"] == "local":
            local_atual = r["local"]
            continue
        linha = {"Leitura": texto, "Localização": local_atual or "SEM LOCALIZAÇÃO"}
        if r["tipo"] == "erro":
            linha.update({"Filial": "", "Código": "", "Armazém": "", "Lote": "", "Peso": None,
                          "Observação": r["motivo"], "_status": "erro", "_fornecedor": False})
        else:
            forn = r["tipo"] == "fornecedor"
            linha.update({"Filial": "" if forn else r["Filial"],
                          "Código": "" if forn else r["Código"],
                          "Armazém": "" if forn else r["Armazém"],
                          "Lote": r["Lote"], "Peso": r["Peso"],
                          "Observação": "" if local_atual else "Lido antes de qualquer QR de localização",
                          "_status": "ok" if local_atual else "semloc", "_fornecedor": forn})
        registros.append(linha)
    return pd.DataFrame(registros, columns=["Filial", "Código", "Armazém", "Lote", "Peso", "Localização",
                                            "Observação", "_status", "_fornecedor", "Leitura"])


def _aba_coletor():
    """Abre a aba Leituras_Coletor da planilha Sistema Dox. Se ainda não existir, cria com o cabeçalho."""
    import gspread
    planilha = _cliente_google().open_by_key(ID_PLANILHA_SISTEMA)
    try:
        return planilha.worksheet(ABA_COLETOR)
    except gspread.exceptions.WorksheetNotFound:
        aba = planilha.add_worksheet(title=ABA_COLETOR, rows=1000, cols=len(CABECALHO_COLETOR))
        aba.append_row(CABECALHO_COLETOR, value_input_option="RAW")
        return aba


@st.cache_data(ttl=60, show_spinner=False)
def carregar_leituras_coletor():
    """Lê a aba Leituras_Coletor inteira (1 chamada). Fica guardada por 1 minuto."""
    return _aba_coletor().get_all_values()


def gravar_leituras_coletor(df, unidade, envio):
    """Grava cada etiqueta bipada (os QR de local não) na aba Leituras_Coletor, numa única chamada."""
    import time
    from gspread.exceptions import APIError
    agora = agora_br().strftime("%d/%m/%Y %H:%M:%S")
    linhas = []
    for _, r in df.iterrows():
        if r["_status"] == "erro":
            resultado = f"ERRO: {r['Observação']}"
        else:
            resultado = "FORNECEDOR" if r["_fornecedor"] else "OK"
        peso = "" if pd.isna(r["Peso"]) else formatar_ton(r["Peso"])
        linhas.append([agora, unidade, r["Localização"], r["Leitura"], resultado, r["Lote"], peso, envio])
    aba = _aba_coletor()
    for tentativa in range(3):
        try:
            aba.append_rows(linhas, value_input_option="RAW")
            carregar_leituras_coletor.clear()   # a contagem do dia já vê o envio novo
            return len(linhas)
        except APIError as e:
            if ("429" in str(e) or "Quota" in str(e)) and tentativa < 2:
                time.sleep(10)
                continue
            raise


def filtrar_leituras_coletor(valores, unidade, data_ini, data_fim):
    """
    Pega na aba Leituras_Coletor as leituras da unidade entre as duas datas (inclusive) e devolve:
      - linhas: no mesmo formato da caixa do Zebra (QR do local + etiquetas), para passar
        pelas mesmas regras do Leitor de Mão;
      - resumo: quantidade, locais e horário da primeira e da última leitura (para o aviso azul).
    """
    linhas, locais, horas = [], [], []
    ultimo_local = None
    for l in valores[1:]:
        if len(l) < 4 or l[1].strip().zfill(2) != unidade:
            continue                                   # leitura de outra unidade
        try:
            momento = datetime.strptime(l[0].strip(), "%d/%m/%Y %H:%M:%S")
        except ValueError:
            continue
        if not (data_ini <= momento.date() <= data_fim):
            continue                                   # fora do período escolhido
        local, leitura = l[2].strip(), l[3].strip()
        if not leitura:
            continue
        if local and local != ultimo_local:
            linhas.append(PREFIXO_LOC + local)         # recria o "QR do local" antes das etiquetas
            ultimo_local = local
        linhas.append(leitura)
        horas.append(momento)
        if local not in locais:
            locais.append(local)
    resumo = {"n": len(horas), "locais": locais,
              "inicio": min(horas) if horas else None, "fim": max(horas) if horas else None}
    return linhas, resumo


def _coletor_limpar():
    """Botão Limpar caixa: apaga as leituras da caixa sem enviar."""
    st.session_state.caixa_coletor = ""
    st.session_state.pop("coletor_msg", None)


def _coletor_proximo():
    """Botão Ler próximo local: volta para a caixa vazia."""
    st.session_state.pop("coletor_resultado", None)
    st.session_state.pop("coletor_msg", None)


def _coletor_enviar(unidade):
    """
    Botão Enviar leituras. Confere tudo com as MESMAS regras do Leitor de Mão e:
      - se estiver tudo certo: grava na aba Leituras_Coletor E na Base de Localização, e limpa a caixa;
      - se tiver problema (sem QR de local, unidade errada, sem internet): NÃO grava nada
        e as leituras continuam na caixa.
    """
    from html import escape
    st.session_state.pop("coletor_msg", None)
    linhas = [l.strip() for l in st.session_state.get("caixa_coletor", "").splitlines() if l.strip()]
    if not linhas:
        st.session_state.coletor_msg = ("aviso", "⚠️ A caixa está vazia. Toque nela e bipe o QR do local "
                                                 "e as etiquetas.")
        return

    # QR do local: tem que existir. Se só tiver um e foi bipado depois das etiquetas, vale para a caixa toda.
    tipos = [interpretar_leitura_mao(l)["tipo"] for l in linhas]
    pos_locais = [i for i, t in enumerate(tipos) if t == "local"]
    if not pos_locais:
        st.session_state.coletor_msg = ("erro", "🚫 **Falta o QR do local.** Bipe agora o QR da localização "
                                                "(pode ser no final da caixa) e toque em Enviar de novo. "
                                                "Nada foi salvo.")
        return
    if tipos[0] != "local":
        if len(pos_locais) == 1:
            linhas.insert(0, linhas.pop(pos_locais[0]))
        else:
            st.session_state.coletor_msg = ("erro", "🚫 **As primeiras etiquetas ficaram sem local.** Tem mais de "
                                                    "um QR de local na caixa e as primeiras etiquetas vieram antes "
                                                    "de todos eles. Toque em Limpar caixa e bipe de novo, começando "
                                                    "pelo QR do local. Nada foi salvo.")
            return

    df = processar_leituras_texto(linhas)
    if df.empty:
        st.session_state.coletor_msg = ("aviso", "⚠️ Só tem QR de local na caixa. Bipe as etiquetas e toque "
                                                 "em Enviar.")
        return

    df, bloquear, n_outra, n_itens, filiais_outra = conferir_filial(df, unidade)
    if bloquear:
        st.session_state.coletor_msg = ("erro", f"🚫 **Unidade errada?** {n_outra} de {n_itens} etiquetas são da "
                                                f"filial {', '.join(filiais_outra)}, mas este coletor está na unidade "
                                                f"{unidade} - {UNIDADES[unidade]}. Nada foi salvo. Chame o PCP.")
        return
    df, _, _, aviso_forn = completar_fornecedor(df, unidade)
    df = marcar_duplicados(df)

    envio = agora_br().strftime("%Y%m%d-%H%M%S")
    try:
        gravar_leituras_coletor(df, unidade, envio)
    except Exception:
        st.session_state.coletor_msg = ("erro", "📶 **Não consegui enviar** (sem internet ou o sistema demorou). "
                                                "Nada foi perdido: as leituras continuam na caixa. Confira o Wi-Fi "
                                                "e toque em Enviar de novo.")
        return

    avisos = [aviso_forn] if aviso_forn else []
    try:
        gravar_base_localizacao(linhas_para_base(df, f"Coletor Zebra {envio}"))
    except Exception:
        avisos.append("As leituras foram salvas, mas a Base de Localização não foi atualizada agora. Avise o PCP.")
    n_erro = int((df["_status"] == "erro").sum())
    if n_erro:
        avisos.append(f"{n_erro} leitura(s) com ERRO não foram para a Base de Localização. Veja abaixo o motivo; "
                      "se precisar, bipe o QR do local e essa etiqueta de novo.")
    if int(df["_dup"].sum()):
        avisos.append("Tem etiqueta bipada mais de uma vez (marcada com LIDA 2x OU MAIS). Não tem problema.")

    itens_html = []
    for _, r in df.iterrows():
        peso = "sem peso" if pd.isna(r["Peso"]) else f"{formatar_ton(r['Peso'])} t"
        fundo = ""
        if r["_status"] == "erro":
            txt = (f"<b>ERRO</b> · {escape(str(r['Leitura']))}<br>"
                   f"<span style='font-size:0.8rem'>{escape(str(r['Observação']))}</span>")
            fundo = "background:#FFD9D9;"
        elif r["_fornecedor"]:
            txt = f"<b>FORNEC.</b> · {escape(str(r['Lote']))} · {peso}"
            if "não encontrado" in str(r["Observação"]):
                txt += " · <i>não achado no Protheus</i>"
        else:
            txt = f"<b>OK</b> · {escape(str(r['Lote']))} · {peso}"
        if r["_dup"]:
            txt += " · <b>LIDA 2x OU MAIS</b>"
        itens_html.append(f"<div style='padding:6px 8px;border-bottom:1px solid #ddd;{fundo}'>{txt}</div>")

    st.session_state.coletor_resultado = {
        "locais": " / ".join(dict.fromkeys(df["Localização"])),
        "n_validas": int((df["_status"] != "erro").sum()),
        "hora": agora_br().strftime("%H:%M"),
        "avisos": avisos,
        "conferencia": "<div style='border:1px solid #ddd;border-radius:6px;font-size:0.9rem'>"
                       + "".join(itens_html) + "</div>",
    }
    st.session_state.caixa_coletor = ""


def _coletor_contagem_hoje(unidade):
    """Mostra quantos locais e etiquetas válidas já foram enviados hoje nesta unidade."""
    try:
        valores = carregar_leituras_coletor()
    except Exception:
        return
    hoje = agora_br().strftime("%d/%m/%Y")
    validas = [l for l in valores[1:] if len(l) >= 5 and l[0].startswith(hoje)
               and l[1].strip().zfill(2) == unidade and not l[4].startswith("ERRO")]
    if validas:
        st.caption(f"📊 Hoje nesta unidade: **{len(set(l[2] for l in validas))} local(is)** · "
                   f"**{len(validas)} etiqueta(s)** enviada(s).")


def tela_coletor(unidade):
    """Tela do Zebra. Dois momentos: lendo um local (caixa) e depois de enviar (conferência)."""
    st.markdown(f"### 📲 Coletor Zebra <span style='font-size:0.8rem;background:#E8F5E9;color:#1B5E20;"
                f"padding:2px 8px;border-radius:6px;vertical-align:middle'>{unidade} - {UNIDADES[unidade]}</span>",
                unsafe_allow_html=True)

    # --- Momento 2: depois de enviar ---
    res = st.session_state.get("coletor_resultado")
    if res:
        st.success(f"✅ **Enviado: local {res['locais']}**  \n"
                   f"{res['n_validas']} etiqueta(s) válida(s) salva(s) às {res['hora']}.")
        for aviso in res["avisos"]:
            st.warning(f"⚠️ {aviso}")
        st.markdown("**Conferência**")
        st.markdown(res["conferencia"], unsafe_allow_html=True)
        st.caption("OK = etiqueta Dox · FORNEC. = etiqueta do fornecedor (reetiquetar) · "
                   "ERRO = não aproveitada")
        st.markdown("")
        st.button("➡️ Ler próximo local", type="primary", use_container_width=True,
                  on_click=_coletor_proximo, key="btn_proximo")
        _coletor_contagem_hoje(unidade)
        return

    # --- Momento 1: lendo um local ---
    st.info("**Passo a passo:** 1) toque na caixa · 2) bipe o **QR do local** · "
            "3) bipe as etiquetas · 4) toque em **Enviar leituras**")
    msg = st.session_state.get("coletor_msg")
    if msg:
        (st.error if msg[0] == "erro" else st.warning)(msg[1])
    st.text_area(
        "Leituras (o cursor tem que estar piscando aqui)", key="caixa_coletor", height=220,
        placeholder="Toque aqui e bipe primeiro o QR do local",
        help="Toque aqui antes de apertar o botão amarelo. Cada leitura entra numa linha nova.")
    st.caption("Cada leitura entra numa linha nova. **Nada é salvo até tocar em Enviar.**")
    st.button("📤 Enviar leituras", type="primary", use_container_width=True,
              on_click=_coletor_enviar, args=(unidade,), key="btn_enviar")
    st.button("🧹 Limpar caixa", use_container_width=True, on_click=_coletor_limpar, key="btn_limpar",
              help="Apaga tudo o que está na caixa, SEM enviar. Use só se bipou errado.")
    _coletor_contagem_hoje(unidade)
    with st.expander("ℹ️ Ajuda"):
        st.markdown(
            "- **O botão amarelo não faz nada?** Toque na caixa primeiro: o cursor tem que estar piscando nela.\n"
            "- **Esqueceu o QR do local?** Bipe ele agora, mesmo no final da caixa, e toque em Enviar.\n"
            "- **Apareceu \"Não consegui enviar\"?** Nada foi perdido. Confira o Wi-Fi e toque em Enviar de novo.\n"
            "- **OK:** etiqueta Dox lida certinho.\n"
            "- **FORNEC.:** bobina ainda com etiqueta do fornecedor. Precisa ser reetiquetada.\n"
            "- **ERRO:** etiqueta fora do padrão ou de outra filial. Não vai para a localização.")

# =====================================================================================
# INTERFACE DO STREAMLIT (UI)
# =====================================================================================

st.set_page_config(page_title="Conversor de Inventário Dox", layout="wide")
if st.query_params.get("modo", "") != "coletor":
    st.title("Conversor de Inventário Unificado")

# ---------------- SELETOR DE UNIDADE (obrigatório nas abas que usam a base) ----------------
UNIDADES = {
    "01": "São Francisco do Sul",
    "02": "São Joaquim de Bicas",
    "05": "Pinheiral",
}
AVISO_SEM_UNIDADE = "⚠️ Escolha a **unidade** no topo da página para usar esta aba."
MSG_ORDEM_OUTRA = ("🚫 Ordem(ns) de outra unidade, **não preenchida(s)**: {lista}. A unidade escolhida no "
                   "topo é **{unidade}**. Se a unidade do topo estiver errada, corrija e clique em "
                   "**Preencher Ordens** de novo.")

# ---------------- MODO COLETOR (celular Zebra) ----------------
# Endereço do site com ?modo=coletor  (ex: ...streamlit.app/?modo=coletor&unidade=05)
# Mostra SÓ a tela do Coletor, sem as abas. Sem o ?modo=coletor, o site fica igual a sempre.
if st.query_params.get("modo", "") == "coletor":
    st.markdown(CSS_COLETOR, unsafe_allow_html=True)
    unidade_coletor = st.query_params.get("unidade", "")
    if unidade_coletor not in UNIDADES:
        unidade_coletor = st.selectbox(
            "🏭 Unidade:", options=list(UNIDADES.keys()), index=None,
            format_func=lambda c: f"{c} - {UNIDADES[c]}", placeholder="— Selecione a unidade —",
            key="unidade_coletor", help="Filial onde você está fazendo as leituras.")
    if unidade_coletor:
        tela_coletor(unidade_coletor)
    else:
        st.warning("⚠️ Escolha a unidade para começar.")
    st.stop()


def trocar_unidade():
    # Ao trocar de unidade, apaga os resultados que estavam na tela (eram da unidade anterior)
    for chave in ("resultado_mao", "resultado_ordem"):
        st.session_state.pop(chave, None)

col_uni, col_uni_msg = st.columns([1, 2])
with col_uni:
    unidade = st.selectbox(
        "🏭 Unidade:", options=list(UNIDADES.keys()), index=None,
        format_func=lambda c: f"{c} - {UNIDADES[c]}",
        placeholder="— Selecione a unidade —", key="unidade", on_change=trocar_unidade,
        help="Filial onde você está trabalhando. Obrigatória nas abas Leitor de Mão, Ordem de "
             "Carregamento e Localizar: cada unidade só enxerga e grava as suas próprias localizações. "
             "As abas App Celular e Etiquetas funcionam sem escolher.")
with col_uni_msg:
    st.markdown("<div style='height: 28px'></div>", unsafe_allow_html=True)  # alinha com a caixinha
    if unidade:
        st.success(f"🏭 Trabalhando na unidade **{unidade} - {UNIDADES[unidade]}**.")
    else:
        st.warning("⚠️ Escolha a unidade para usar as abas **Leitor de Mão**, "
                   "**Ordem de Carregamento** e **Localizar**.")

st.markdown("---")

aba_celular, aba_mao, aba_etiquetas, aba_ordem, aba_localizar, aba_zebra = st.tabs(
    ["📱 App Celular", "🔫 Leitor de Mão", "🏷️ Etiquetas de Localização", "🚚 Ordem de Carregamento",
     "🔎 Localizar", "📲 Zebra"])

# =====================================================================================
# ABA 1: APP CELULAR (sem alterações)
# =====================================================================================
with aba_celular:

    # --- LÓGICA DO BOTÃO LIMPAR (SESSION STATE) ---
    if 'uploader_key' not in st.session_state:
        st.session_state.uploader_key = 0

    def limpar_lista():
        st.session_state.uploader_key += 1

    col1, col2 = st.columns([2, 1])

    with col1:
        # O parametro 'key' muda cada vez que clicamos em Limpar, resetando o widget
        uploaded_files = st.file_uploader(
            "Importar arquivos .csv (Aceita Bobina e Produto Acabado misturados)",
            type="csv",
            accept_multiple_files=True,
            key=str(st.session_state.uploader_key)
        )
        
        # --- FRASE DE CONTAGEM E BOTÃO LIMPAR ---
        if uploaded_files:
            qtd_arquivos = len(uploaded_files)
            col_msg, col_btn = st.columns([3, 1])
            with col_msg:
                st.info(f"📂 **{qtd_arquivos} arquivos anexados.**")
            with col_btn:
                st.button("🗑️ Limpar Lista", on_click=limpar_lista, type="secondary", use_container_width=True)

    with col2:
        st.info("Configurações de Saída")
        nome_arquivo_usuario = st.text_input("Nome do Arquivo Final (sem .xlsx):", value="")

    # --- BOTÃO CONVERTER ---
    st.markdown("###") # Espaçamento
    if st.button("Converter Arquivos", type="primary"):
        if not uploaded_files:
            st.warning("⚠️ Por favor, carregue pelo menos um arquivo .csv.")
        else:
            with st.spinner("Processando..."):
                try:
                    todos_dfs = []
                    for uploaded_file in uploaded_files:
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.csv') as tmp_file:
                            tmp_file.write(uploaded_file.getbuffer())
                            tmp_path = tmp_file.name
                        
                        df_temp, erro = processar_arquivo_generico(tmp_path)
                        
                        if erro:
                            st.error(f"Erro no arquivo {uploaded_file.name}: {erro}")
                        elif not df_temp.empty:
                            df_temp["Localização"] = uploaded_file.name.replace('.csv', '')
                            todos_dfs.append(df_temp)
                        
                        os.unlink(tmp_path)

                    if todos_dfs:
                        df_final = pd.concat(todos_dfs, ignore_index=True)
                        
                        # Tratamento estético
                        if "Armazém" in df_final.columns:
                            df_final["Armazém"] = df_final["Armazém"].fillna('').apply(lambda x: str(x).split('.')[0].zfill(2) if str(x).replace('.','').isdigit() else str(x))
                        
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine='openpyxl') as writer:
                            df_final.to_excel(writer, index=False, sheet_name='Inventario Geral')
                            ws = writer.sheets['Inventario Geral']
                            for col in ws.columns:
                                max_len = max((len(str(cell.value)) for cell in col if cell.value is not None), default=0)
                                ws.column_dimensions[get_column_letter(col[0].column)].width = max_len + 4
                                
                                if col[0].value == "Peso":
                                    for cell in col[1:]:
                                        if cell.value is not None:
                                            cell.number_format = '0.000'

                        output.seek(0)
                        nome_download = f"{nome_arquivo_usuario.strip()}.xlsx" if nome_arquivo_usuario.strip() else "Inventario.xlsx"

                        st.success(f"✅ Sucesso! {len(todos_dfs)} arquivos processados.")
                        st.download_button(
                            label="📥 Baixar Excel Consolidado",
                            data=output,
                            file_name=nome_download,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        st.warning("Os arquivos foram lidos, mas nenhum dado válido foi encontrado.")

                except Exception as e:
                    st.error(f"Ocorreu um erro crítico: {e}")

# =====================================================================================
# ABA 2: LEITOR DE MÃO
# =====================================================================================
with aba_mao:
    if not unidade:
        st.warning(AVISO_SEM_UNIDADE)
    if 'uploader_key_mao' not in st.session_state:
        st.session_state.uploader_key_mao = 0

    def limpar_lista_mao():
        st.session_state.uploader_key_mao += 1
        st.session_state.pop("resultado_mao", None)

    with st.expander("ℹ️ Como usar o Leitor de Mão", expanded=False):
        st.markdown(
            "1. Escolha a **unidade** no topo da página (a filial onde o inventário foi feito).\n"
            "2. Abra uma planilha Excel em branco e clique na célula **A1**.\n"
            "3. Ao chegar em cada local, **leia primeiro o QR da localização** (ex: `LOC:N4F1`) "
            "e depois todas as etiquetas daquele local.\n"
            "4. Ao terminar, salve a planilha e anexe abaixo.\n\n"
            "📲 **Coletor Zebra:** se as leituras foram feitas no celular Zebra, escolha **Puxar leituras do "
            "Coletor Zebra**, as datas, e clique em **Converter leituras**. Não precisa anexar nada. A Base de "
            "Localização já foi atualizada na hora, quando o Zebra enviou.\n\n"
            "Formato esperado da etiqueta: `FILIAL-PRODUTO -ARMAZÉM-LOTE-PESO`\n\n"
            "📦 **Etiqueta de fornecedor** (bobina ainda sem etiqueta Dox): o sistema tenta achar o lote "
            "na etiqueta, usa a unidade do topo como filial e busca código e armazém no Protheus. "
            "Na coluna Observação aparece *Etiqueta de fornecedor*: é a lista de bobinas para reetiquetar.\n\n"
            "🏭 **Conferência da filial:** se a **maioria** das etiquetas for de outra filial, o sistema "
            "entende que a unidade do topo está errada e **não grava nada** até você corrigir. Se forem "
            "só **algumas** (ex: bobina transferida com etiqueta antiga), só essas ficam em vermelho e "
            "não são gravadas.\n\n"
            "🎨 **Legenda das cores:** 🟨 lote lido mais de uma vez · "
            "🟧 item sem localização · 🟥 leitura com erro (fora do padrão ou de outra filial)"
        )

    col1_m, col2_m = st.columns([2, 1])

    with col1_m:
        origem_mao = st.radio(
            "De onde vêm as leituras?",
            ["📎 Anexar planilha do leitor (.xlsx)", "📲 Puxar leituras do Coletor Zebra"],
            horizontal=True, key="origem_mao",
            help="Planilha: arquivo Excel gerado pelo leitor de mão. Coletor Zebra: leituras enviadas pelo "
                 "celular Zebra, guardadas na aba Leituras_Coletor da planilha Sistema Dox.")
        usar_coletor = origem_mao.startswith("📲")
        linhas_coletor, resumo_coletor = [], {"n": 0}
        if usar_coletor:
            c_ini, c_fim = st.columns(2)
            with c_ini:
                coletor_ini = st.date_input(
                    "Leituras de:", value=agora_br().date(), format="DD/MM/YYYY", key="coletor_ini",
                    help="Primeiro dia das leituras do Zebra que você quer puxar.")
            with c_fim:
                coletor_fim = st.date_input(
                    "Até:", value=agora_br().date(), format="DD/MM/YYYY", key="coletor_fim",
                    help="Último dia (inclusive). Para um dia só, deixe as duas datas iguais.")
            if not unidade:
                st.info("🏭 Escolha a unidade no topo da página para ver as leituras do Zebra.")
            elif coletor_ini > coletor_fim:
                st.warning("⚠️ A data **Leituras de** está depois da data **Até**.")
            else:
                try:
                    linhas_coletor, resumo_coletor = filtrar_leituras_coletor(
                        carregar_leituras_coletor(), unidade, coletor_ini, coletor_fim)
                except Exception:
                    st.warning("⚠️ Não consegui ler as leituras do Zebra agora. Tente de novo em instantes.")
                else:
                    if resumo_coletor["n"]:
                        locais_c = resumo_coletor["locais"]
                        lista_c = ", ".join(locais_c[:8]) + (" ..." if len(locais_c) > 8 else "")
                        st.info(f"📲 Encontradas **{resumo_coletor['n']} etiqueta(s)** em "
                                f"**{len(locais_c)} local(is)** ({lista_c}), unidade "
                                f"**{unidade} - {UNIDADES[unidade]}**, lidas entre "
                                f"{resumo_coletor['inicio'].strftime('%d/%m %H:%M')} e "
                                f"{resumo_coletor['fim'].strftime('%d/%m %H:%M')}.")
                    else:
                        st.warning("⚠️ Nenhuma leitura do Zebra nesse período para esta unidade.")
        arquivos_mao = [] if usar_coletor else st.file_uploader(
            "Importar planilhas do leitor (.xlsx)",
            type="xlsx",
            accept_multiple_files=True,
            key=f"mao_{st.session_state.uploader_key_mao}",
            help="Planilhas Excel geradas pelo leitor de mão. Pode anexar várias de uma vez. "
                 "Cada planilha começa sem localização: leia o QR do local antes dos itens."
        )
        comparar_estoque = st.checkbox(
            "🔍 Comparar com o estoque do Protheus", value=False, key="comparar_est",
            help="Cruza os lotes lidos com o estoque do Protheus (aba Dados_Estoque, atualizada pelo robô) "
                 "da unidade escolhida no topo, todos os armazéns. Mostra o que está no sistema e não "
                 "foi lido (Falta) e o que foi lido e não está no sistema (Sobra).")
        st.caption("Deixe desmarcado quando for só uma releitura de área para atualizar localização.")
        if usar_coletor:
            st.caption("📍 A **Base de Localização** já foi atualizada na hora, quando o Zebra enviou as "
                       "leituras. Por isso essa opção não aparece aqui: gravar de novo poderia passar por "
                       "cima de uma releitura mais nova.")
        atualizar_base = False if usar_coletor else st.checkbox(
            "📍 Atualizar Base de Localização", value=False, key="atualizar_base",
            help="Grava a localização dos itens lidos na Base de Localização online. É ela que a aba "
                 "Ordem de Carregamento consulta. Itens sem localização e leituras com erro não são gravados.")
        if arquivos_mao:
            col_msg_m, col_btn_m = st.columns([3, 1])
            with col_msg_m:
                st.info(f"📂 **{len(arquivos_mao)} arquivo(s) anexado(s).**")
            with col_btn_m:
                st.button("🗑️ Limpar Lista", on_click=limpar_lista_mao, type="secondary",
                          use_container_width=True, key="limpar_mao")

    with col2_m:
        st.info("Configurações de Saída")
        nome_arquivo_mao = st.text_input(
            "Nome do Arquivo Final (sem .xlsx):", value="", key="nome_mao",
            help='Se ficar em branco, o arquivo será salvo como "Inventario_LeitorMao.xlsx".'
        )
        data_inventario = st.date_input(
            "Data do inventário:", value=agora_br().date(), format="DD/MM/YYYY", key="data_inv",
            help="Dia em que as leituras foram feitas. Fica gravada no Excel e aparece no Roteiro de "
                 "Separação da aba Ordem de Carregamento."
        )

    st.markdown("###")
    if st.button("Converter leituras" if usar_coletor else "Converter Planilhas", type="primary",
                 key="converter_mao", disabled=not unidade):
        if usar_coletor and not linhas_coletor:
            st.warning("⚠️ Nenhuma leitura do Zebra para converter nesse período. Confira as datas e a unidade.")
        elif not usar_coletor and not arquivos_mao:
            st.warning("⚠️ Por favor, carregue pelo menos uma planilha .xlsx.")
        else:
            with st.spinner("Processando..."):
                try:
                    dfs = []
                    if usar_coletor:
                        dfs.append(processar_leituras_texto(linhas_coletor).drop(columns=["Leitura"]))
                    for arq in arquivos_mao:
                        try:
                            df_arq = processar_planilha_leitor(arq)
                            if df_arq.empty:
                                st.warning(f"⚠️ O arquivo **{arq.name}** não tem nenhuma leitura.")
                            else:
                                dfs.append(df_arq)
                        except Exception as e:
                            st.error(f"Erro ao ler o arquivo {arq.name}: {e}")

                    if dfs:
                        df_mao, bloqueio_filial, n_outra, n_itens, filiais_outra = conferir_filial(
                            pd.concat(dfs, ignore_index=True), unidade)
                        df_mao, n_forn, n_forn_nao, aviso_forn = completar_fornecedor(df_mao, unidade)
                        df_mao = marcar_duplicados(df_mao)
                        msg_bloqueio, aviso_filial = "", ""
                        if bloqueio_filial:
                            msg_bloqueio = (
                                f"🚫 **A unidade selecionada parece errada.** {n_outra} de {n_itens} etiquetas "
                                f"Dox são da filial **{', '.join(filiais_outra)}**, mas a unidade "
                                f"escolhida no topo é **{unidade} - {UNIDADES[unidade]}**. Por segurança, "
                                "**nada foi gravado** na Base de Localização e a comparação com o estoque "
                                "**não foi feita**. Corrija a unidade no topo e clique em "
                                "**Converter Planilhas** de novo.")
                        elif n_outra:
                            aviso_filial = (
                                f"{n_outra} leitura(s) com etiqueta de outra filial "
                                f"({', '.join(filiais_outra)}). Elas ficaram em vermelho, com a observação, "
                                "e **não** foram gravadas na base nem entram na comparação. Pode ser bobina "
                                "transferida com etiqueta antiga: vale conferir.")
                        df_locais = resumo_por_local(df_mao)

                        # Descrição do produto (lista vinda do Protheus via robô)
                        aviso_desc = ""
                        try:
                            produtos = carregar_produtos()
                        except Exception:
                            produtos = None
                            aviso_desc = ("Não consegui ler a lista de produtos do Protheus agora. "
                                          "O arquivo foi gerado com a coluna Descrição em branco.")
                        df_mao.insert(2, "Descrição",
                                      df_mao["Código"].map(produtos).fillna("") if produtos else "")
                        if produtos:
                            sem_desc = sorted(set(df_mao.loc[(df_mao["Código"] != "") &
                                                             (df_mao["Descrição"] == ""), "Código"]))
                            if sem_desc:
                                aviso_desc = (f"{len(sem_desc)} código(s) sem descrição (produto novo ou "
                                              f"código lido errado): {', '.join(sem_desc[:10])}"
                                              + (" ..." if len(sem_desc) > 10 else ""))
                        # Comparação com o estoque (opcional)
                        comparacao, aviso_estoque, hora_estoque = None, "", ""
                        if comparar_estoque and not bloqueio_filial:
                            try:
                                estoque, hora_estoque = carregar_estoque()
                                comparacao = comparar_com_estoque(df_mao, estoque, unidade)
                            except Exception:
                                aviso_estoque = ("Não consegui ler o estoque do Protheus agora. "
                                                 "A conversão foi feita sem a comparação.")

                        # Base de Localização (opcional)
                        msg_base, aviso_base = "", ""
                        if atualizar_base and not bloqueio_filial:
                            try:
                                origem = ", ".join(a.name for a in arquivos_mao)[:100]
                                n = gravar_base_localizacao(linhas_para_base(df_mao, origem))
                                msg_base = (f"📍 {n} leitura(s) gravada(s) na Base de Localização."
                                            if n else "📍 Nenhum item com localização para gravar na base.")
                            except Exception as e:
                                aviso_base = ("Não consegui gravar na Base de Localização agora. "
                                              f"Detalhe: {type(e).__name__}: {str(e)[:300]}")

                        nome = nome_arquivo_mao.strip() or "Inventario_LeitorMao"
                        st.session_state.resultado_mao = {
                            "df": df_mao,
                            "locais": df_locais,
                            "excel": gerar_excel_leitor(df_mao, df_locais,
                                                        data_inventario.strftime("%d/%m/%Y"),
                                                        comparacao).getvalue(),
                            "nome": f"{nome}.xlsx",
                            "qtd_arquivos": len(dfs),
                            "do_coletor": usar_coletor,
                            "aviso_desc": aviso_desc,
                            "comparacao": comparacao,
                            "aviso_estoque": aviso_estoque,
                            "hora_estoque": hora_estoque,
                            "msg_base": msg_base,
                            "aviso_base": aviso_base,
                            "msg_bloqueio": msg_bloqueio,
                            "aviso_filial": aviso_filial,
                            "n_forn": n_forn,
                            "n_forn_nao": n_forn_nao,
                            "aviso_forn": aviso_forn,
                        }
                    else:
                        st.session_state.pop("resultado_mao", None)
                except Exception as e:
                    st.error(f"Ocorreu um erro crítico: {e}")

    # --- RESULTADO (fica na tela mesmo depois de clicar em baixar) ---
    res = st.session_state.get("resultado_mao")
    if res:
        df_mao = res["df"]
        if res.get("do_coletor"):
            st.success("✅ Conversão concluída! Leituras puxadas do Coletor Zebra.")
        else:
            st.success(f"✅ Conversão concluída! {res['qtd_arquivos']} arquivo(s) processado(s).")
        if res.get("msg_bloqueio"):
            st.error(res["msg_bloqueio"])
        if res.get("aviso_filial"):
            st.warning(f"⚠️ {res['aviso_filial']}")
        if res.get("aviso_forn"):
            st.warning(f"⚠️ {res['aviso_forn']}")
        if res.get("n_forn_nao"):
            st.warning(f"⚠️ {res['n_forn_nao']} etiqueta(s) de fornecedor com lote **não encontrado** no estoque "
                       f"do Protheus da unidade {unidade}. Elas entram na base normalmente (a localização física "
                       "vale), mas confira: pode ser etiqueta lida errada ou lote cadastrado diferente no Protheus.")
        if res.get("aviso_desc"):
            st.warning(f"⚠️ {res['aviso_desc']}")
        if res.get("msg_base"):
            st.info(res["msg_base"])
        if res.get("aviso_base"):
            st.warning(f"⚠️ {res['aviso_base']}")

        st.subheader("📊 Resumo da conversão")
        m1, m2, m3, m4, m5, m6 = st.columns(6)
        m1.metric("Itens lidos", len(df_mao),
                  help="Total de leituras de etiquetas (sem contar os QR de localização).")
        m2.metric("Localizações", int((res["locais"]["Localização"] != "SEM LOCALIZAÇÃO").sum()),
                  help="Quantidade de locais diferentes lidos (QR com LOC:).")
        m3.metric("Lotes duplicados", int(df_mao.loc[df_mao["_dup"], "Lote"].nunique()),
                  help="Lotes lidos mais de uma vez. Todas as leituras repetidas ficam em amarelo.")
        m4.metric("Sem localização", int((df_mao["_status"] == "semloc").sum()),
                  help="Itens lidos antes de qualquer QR de localização na planilha. Ficam em laranja.")
        m5.metric("Leituras com erro", int((df_mao["_status"] == "erro").sum()),
                  help="Leituras que não deu para aproveitar (etiqueta Dox incompleta, só o peso, QR de "
                       "local sem nome) ou etiqueta Dox de outra filial. Ficam em vermelho.")
        m6.metric("Etiq. de fornecedor", res.get("n_forn", 0),
                  help="Bobinas lidas com a etiqueta do fornecedor (ainda sem etiqueta Dox). A filial vem da "
                       "unidade do topo; código e armazém vêm do estoque do Protheus. Veja a coluna Observação.")

        st.markdown("#### 📍 Itens por localização")
        st.info("💡 Confira se as quantidades fazem sentido. Um local com muito mais itens que o normal, "
                "ou um local que deveria aparecer e não está na lista, pode indicar que alguém "
                "esqueceu de bipar a placa de localização.")
        df_loc = res["locais"]
        st.dataframe(
            df_loc.style.apply(
                lambda r: ["background-color: #FFE8CC" if r["Localização"] == "SEM LOCALIZAÇÃO" else ""] * len(r),
                axis=1),
            column_config={"Itens": st.column_config.ProgressColumn(
                "Itens", format="%d", min_value=0,
                max_value=int(df_loc["Itens"].max()) if not df_loc.empty else 1)},
            hide_index=True, use_container_width=False, width=520,
        )
        st.caption(f"Total: {int(df_loc['Itens'].sum())} itens. As leituras com erro não entram nesta "
                   "tabela. Os locais aparecem na ordem em que foram lidos.")

        st.markdown("#### 👀 Prévia do arquivo")
        st.caption("🟨 Lote lido mais de uma vez · 🟧 Sem localização · "
                   "🟥 Leitura com erro (fora do padrão ou de outra filial)")
        colunas_vis = ["Filial", "Código", "Descrição", "Armazém", "Lote", "Peso", "Localização", "Observação"]

        def _colorir(row):
            cor = cor_da_linha(df_mao.at[row.name, "_status"], df_mao.at[row.name, "_dup"])
            return [f"background-color: #{cor}" if cor else ""] * len(row)

        df_vis = df_mao[colunas_vis].copy()
        df_vis["Peso"] = df_vis["Peso"].apply(lambda v: "" if pd.isna(v) else f"{v:.3f}".replace(".", ","))
        st.dataframe(df_vis.style.apply(_colorir, axis=1), hide_index=True, use_container_width=True)
        st.caption("O Excel baixado sai com as mesmas cores, a coluna Observação e uma segunda aba "
                   "com os itens por localização.")

        # --- COMPARAÇÃO COM O ESTOQUE ---
        if res.get("aviso_estoque"):
            st.warning(f"⚠️ {res['aviso_estoque']}")
        comp = res.get("comparacao")
        if comp:
            st.subheader("🔍 Comparação com o estoque do Protheus")
            hora_txt = (f" · Estoque do Protheus copiado pelo robô em **{res['hora_estoque']}**"
                        if res.get("hora_estoque") else "")
            st.info(f"Filial **{', '.join(comp['filiais']) or '—'}**, todos os armazéns{hora_txt}. "
                    "Movimentações feitas durante o inventário (faturamento, produção, transferências) "
                    "podem gerar divergências que não são erro.")
            c1, c2, c3, c4, c5, c6 = st.columns(6)
            c1.metric("Lotes no Protheus", comp["n_protheus"],
                      help="Lotes com saldo no Protheus na unidade escolhida no topo.")
            c2.metric("Lotes lidos", comp["n_lidos"], help="Lotes diferentes lidos no inventário.")
            c3.metric("Encontrados", comp["n_encontrados"],
                      help="Lotes que estão no Protheus e foram lidos.")
            c4.metric("Falta", comp["n_falta"],
                      help="Lotes com saldo no Protheus que não foram lidos no inventário.")
            c5.metric("Sobra", comp["n_sobra"],
                      help="Lotes lidos que não estão no estoque do Protheus "
                           "(material sem entrada, já faturado ou etiqueta errada).")
            acur = comp["acuracidade"]
            c6.metric("Acuracidade", f"{acur:.1f}%".replace(".", ",") if acur is not None else "—",
                      help="Encontrados ÷ Lotes no Protheus.")

            aba_falta, aba_sobra = st.tabs([f"🟥 Falta ({comp['n_falta']})", f"🟦 Sobra ({comp['n_sobra']})"])
            with aba_falta:
                st.caption("Lotes com saldo no Protheus que **não foram lidos** no inventário.")
                st.dataframe(comp["falta"].style.format({"Saldo Protheus (t)": formatar_ton}),
                             hide_index=True, use_container_width=True)
            with aba_sobra:
                st.caption("Lotes **lidos** que não estão no estoque do Protheus, com o local onde foram lidos.")
                st.dataframe(comp["sobra"].style.format({"Peso lido (t)": formatar_ton}),
                             hide_index=True, use_container_width=True)
            st.caption("O Excel baixado ganha as abas **Falta** e **Sobra**.")

        st.download_button(
            label="📥 Baixar Excel Consolidado",
            data=res["excel"],
            file_name=res["nome"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="baixar_mao",
        )

# =====================================================================================
# ABA 3: ETIQUETAS DE LOCALIZAÇÃO
# =====================================================================================
with aba_etiquetas:
    st.info("Gere aqui os QR Codes das localizações para imprimir e fixar nos locais. "
            "Cada QR já sai com o prefixo `LOC:`, que o sistema usa para reconhecer que a "
            "leitura é um local e não um item.")

    col1_e, col2_e = st.columns([2, 1])
    with col1_e:
        texto_locais = st.text_area(
            "Localizações (uma por linha)", height=180, key="lista_locais",
            placeholder="N4F1\nN4F2\nN4F3",
            help="Digite ou cole as localizações, uma por linha. Pode colar direto de uma coluna "
                 "do Excel. Linhas em branco e nomes repetidos são ignorados."
        )
    with col2_e:
        layout_escolhido = st.selectbox(
            "Etiquetas por folha A4", list(LAYOUTS_ETIQUETA.keys()), index=2, key="layout_etq",
            help="Quanto menos etiquetas por folha, maior o QR. Etiquetas maiores são mais fáceis "
                 "de ler à distância."
        )
        nome_pdf = st.text_input("Nome do PDF (sem .pdf)", value="", key="nome_pdf",
                                 help='Se ficar em branco, será salvo como "Etiquetas_Localizacao.pdf".')

    if st.button("Gerar Etiquetas", type="primary", key="gerar_etq"):
        locais = limpar_lista_locais(texto_locais)
        if not locais:
            st.warning("⚠️ Digite pelo menos uma localização.")
            st.session_state.pop("resultado_etq", None)
        else:
            with st.spinner("Gerando etiquetas..."):
                cols_l, lins_l = LAYOUTS_ETIQUETA[layout_escolhido]
                paginas = -(-len(locais) // (cols_l * lins_l))
                st.session_state.resultado_etq = {
                    "locais": locais,
                    "pdf": gerar_pdf_etiquetas(locais, cols_l, lins_l).getvalue(),
                    "nome": f"{nome_pdf.strip() or 'Etiquetas_Localizacao'}.pdf",
                    "paginas": paginas,
                }

    res_e = st.session_state.get("resultado_etq")
    if res_e:
        st.success(f"✅ {len(res_e['locais'])} etiqueta(s) gerada(s) em {res_e['paginas']} página(s).")
        st.download_button("📥 Baixar PDF para Impressão", data=res_e["pdf"],
                           file_name=res_e["nome"], mime="application/pdf", key="baixar_etq")

        st.markdown("#### 👀 Prévia das etiquetas")
        LIMITE_PREVIA = 8
        mostrar = res_e["locais"][:LIMITE_PREVIA]
        cols_prev = st.columns(4)
        for i, local in enumerate(mostrar):
            with cols_prev[i % 4]:
                st.image(gerar_qr_png(PREFIXO_LOC + local, escala=6), width=150)
                st.markdown(f"<div style='font-size:24px;font-weight:700;margin-top:-8px'>{local}</div>",
                            unsafe_allow_html=True)
        if len(res_e["locais"]) > LIMITE_PREVIA:
            st.caption(f"Mostrando {LIMITE_PREVIA} de {len(res_e['locais'])}. O PDF contém todas.") 

# =====================================================================================
# ABA 4: ORDEM DE CARREGAMENTO
# =====================================================================================
with aba_ordem:
    if not unidade:
        st.warning(AVISO_SEM_UNIDADE)
    if 'uploader_key_ordem' not in st.session_state:
        st.session_state.uploader_key_ordem = 0

    def limpar_lista_ordem():
        st.session_state.uploader_key_ordem += 1
        st.session_state.pop("resultado_ordem", None)

    with st.expander("ℹ️ Como usar a Ordem de Carregamento", expanded=False):
        st.markdown(
            "1. Anexe um ou mais PDFs de **Pick-list de Carregamento** gerados no Protheus.\n"
            "2. Escolha de onde vêm as localizações: da **Base de Localização online** (padrão, alimentada "
            "pela aba Leitor de Mão) ou de um **Excel do inventário** anexado.\n"
            "3. Clique em **Preencher Ordens** e baixe o PDF.\n\n"
            "📄 O PDF final traz, para cada carga: a **ordem original com a localização preenchida** "
            "na coluna *Localizac* e logo depois o **Roteiro de Separação**, com os itens agrupados por local.\n\n"
            "✏️ Lotes que não estão no inventário ficam com a localização **em branco**, para o "
            "conferente preencher à mão. No roteiro eles aparecem no final, em laranja.\n\n"
            "🏭 Só são usadas as localizações da **unidade escolhida no topo**. Se anexar uma ordem de "
            "outra unidade (o sistema confere pelo cabeçalho do PDF), ela **não é preenchida** e aparece um aviso."
        )

    origem_loc = st.radio(
        "Origem das localizações:", ["🌐 Base de Localização (online)", "📎 Anexar Excel do inventário"],
        horizontal=True, key="origem_loc",
        help="Base online: usa a leitura mais recente de cada lote gravada pela aba Leitor de Mão "
             "(caixinha 'Atualizar Base de Localização'). Excel: usa só o arquivo que você anexar.")
    usar_online = origem_loc.startswith("🌐")

    col1_o, col2_o = st.columns([1, 1])
    with col1_o:
        ordens_pdf = st.file_uploader(
            "1️⃣ Ordens de Carregamento (.pdf)", type="pdf", accept_multiple_files=True,
            key=f"ordens_{st.session_state.uploader_key_ordem}",
            help="PDFs 'Pick-list de Carregamento' do Protheus. Pode anexar várias ordens de uma vez."
        )
    with col2_o:
        if usar_online:
            bases_inv = []
            st.info("🌐 As localizações virão da **Base de Localização online**. No roteiro, a coluna "
                    "**Lido em** mostra há quantos dias cada lote foi lido.")
        else:
            bases_inv = st.file_uploader(
                "2️⃣ Base do inventário (.xlsx)", type="xlsx", accept_multiple_files=True,
                key=f"base_{st.session_state.uploader_key_ordem}",
                help="Excel convertido nas abas Leitor de Mão ou App Celular (aba 'Inventario Geral'). "
                     "Use sempre o inventário mais recente."
            )

    col_nome_o, col_data_o = st.columns([1, 1])
    with col_nome_o:
        nome_pdf_ordem = st.text_input(
            "Nome do PDF final (sem .pdf):", value="", key="nome_ordem",
            help='Se ficar em branco, será salvo como "Ordens_Preenchidas.pdf".')
    data_manual = ""
    with col_data_o:
        if not usar_online:
            data_manual = st.text_input(
                "Data do inventário (só se não for preenchida sozinha):", value="", key="data_manual",
                placeholder="DD/MM/AAAA",
                help="Excel gerado pela aba Leitor de Mão já traz a data gravada. Para arquivos antigos "
                     "ou do App Celular, digite aqui a data em que o inventário foi feito.")

    if ordens_pdf or bases_inv:
        col_msg_o, col_btn_o = st.columns([3, 1])
        with col_msg_o:
            st.info(f"📂 **{len(ordens_pdf or [])} ordem(ns)** e **{len(bases_inv or [])} base(s)** anexadas.")
        with col_btn_o:
            st.button("🗑️ Limpar Lista", on_click=limpar_lista_ordem, type="secondary",
                      use_container_width=True, key="limpar_ordem")

    st.markdown("###")
    if st.button("Preencher Ordens", type="primary", key="preencher_ordem", disabled=not unidade):
        if not ordens_pdf:
            st.warning("⚠️ Anexe pelo menos uma Ordem de Carregamento (.pdf).")
        elif not usar_online and not bases_inv:
            st.warning("⚠️ Anexe o Excel do inventário para buscar as localizações.")
        else:
            with st.spinner("Lendo ordens e buscando localizações..."):
                try:
                    from pypdf import PdfWriter
                    if usar_online:
                        base, lidos = montar_base(carregar_base_localizacao(), filial=unidade)
                        origem_txt = (f"unidade {UNIDADES[unidade]} - Base de Localização (consultada em "
                                      f"{agora_br().strftime('%d/%m/%Y %H:%M')})")
                    else:
                        base, datas = ler_base_inventario(bases_inv, filial=unidade)
                        lidos = None
                        # Data que vai no roteiro
                        datas = sorted(set(d for d in datas if d))
                        if data_manual.strip():
                            data_base = data_manual.strip()
                        elif len(datas) == 1:
                            data_base = datas[0]
                        elif len(datas) > 1:
                            data_base = " / ".join(datas)
                        else:
                            data_base = "data não informada"
                        origem_txt = f"unidade {UNIDADES[unidade]} - inventário de {data_base}"

                    pdf_final = PdfWriter()
                    resumo, ordens_outra = [], []
                    for arq in ordens_pdf:
                        pdf_bytes = arq.getvalue()
                        cab, itens = ler_ordem_carregamento(io.BytesIO(pdf_bytes))
                        if not itens:
                            st.warning(f"⚠️ Não encontrei itens no arquivo **{arq.name}**. "
                                       "Confira se é um Pick-list de Carregamento do Protheus.")
                            continue
                        unid_pdf = unidade_da_ordem(cab.get("filial_txt"))
                        if unid_pdf and unid_pdf != unidade:
                            ordens_outra.append(f"**{arq.name}** ({cab.get('filial_txt')})")
                            continue                  # ordem de outra unidade: não preenche
                        for pagina in carimbar_ordem(io.BytesIO(pdf_bytes), itens, base).pages:
                            pdf_final.add_page(pagina)
                        for pagina in gerar_roteiro(cab, itens, base, origem_txt, lidos).pages:
                            pdf_final.add_page(pagina)

                        n_ok = sum(1 for it in itens if buscar_local(base, it["lote"]))
                        clientes = list(dict.fromkeys(it["cliente"] for it in itens if it["cliente"]))
                        resumo.append({
                            "Carga": cab.get("carga", ""), "Pré-carga": cab.get("precarga", ""),
                            "Cliente(s)": ", ".join(clientes), "Itens": len(itens),
                            "Localizados": n_ok, "Sem localização": len(itens) - n_ok,
                        })

                    if resumo:
                        buf_pdf = io.BytesIO()
                        pdf_final.write(buf_pdf)
                        st.session_state.resultado_ordem = {
                            "pdf": buf_pdf.getvalue(),
                            "nome": f"{nome_pdf_ordem.strip() or 'Ordens_Preenchidas'}.pdf",
                            "resumo": pd.DataFrame(resumo),
                            "origem_txt": origem_txt,
                            "lotes_base": len(base),
                            "ordens_outra": ordens_outra,
                        }
                    else:
                        st.session_state.pop("resultado_ordem", None)
                        if ordens_outra:
                            st.error(MSG_ORDEM_OUTRA.format(unidade=f"{unidade} - {UNIDADES[unidade]}",
                                                            lista="; ".join(ordens_outra)))
                except Exception as e:
                    st.error(f"Ocorreu um erro: {e}")

    # --- RESULTADO ---
    res_o = st.session_state.get("resultado_ordem")
    if res_o:
        df_res = res_o["resumo"]
        st.success(f"✅ {len(df_res)} ordem(ns) preenchida(s). Base com {res_o['lotes_base']} lotes "
                   f"({res_o.get('origem_txt', '')}).")
        if res_o.get("ordens_outra"):
            st.error(MSG_ORDEM_OUTRA.format(unidade=f"{unidade} - {UNIDADES[unidade]}",
                                            lista="; ".join(res_o["ordens_outra"])))

        st.subheader("📊 Resumo")
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Cargas", len(df_res), help="Quantidade de ordens de carregamento lidas.")
        r2.metric("Itens", int(df_res["Itens"].sum()), help="Total de linhas (lotes) somando todas as ordens.")
        r3.metric("Localizados", int(df_res["Localizados"].sum()),
                  help="Lotes encontrados no inventário. A localização foi escrita na ordem.")
        r4.metric("Sem localização", int(df_res["Sem localização"].sum()),
                  help="Lotes que não estão no inventário. Ficam em branco para o conferente preencher.")

        st.dataframe(
            df_res.style.apply(
                lambda r: ["background-color: #FFE8CC" if r["Sem localização"] > 0 else ""] * len(r), axis=1),
            hide_index=True, use_container_width=True)
        st.caption("🟧 Cargas com algum lote sem localização. O PDF traz, para cada carga, a ordem "
                   "preenchida seguida do Roteiro de Separação.")

        st.download_button("📥 Baixar PDF das Ordens", data=res_o["pdf"], file_name=res_o["nome"],
                           mime="application/pdf", key="baixar_ordem")   

# =====================================================================================
# ABA 5: LOCALIZAR LOTE
# =====================================================================================
with aba_localizar:
    if not unidade:
        st.warning(AVISO_SEM_UNIDADE)
    st.info("Digite o **lote** (ex: `07700401003` ou `MIX 03`) para ver onde ele está. Se o lote exato "
            "não existir, o sistema mostra todos os lotes que **começam** com o que foi digitado "
            "(ex: `07700401` lista toda a família). A busca é feita só na **unidade escolhida no topo**.")
    termo_busca = st.text_input(
        "Lote", value="", key="termo_lote", placeholder="07700401003", disabled=not unidade,
        help="Lote encontrado: mostra a localização, quando foi lido e o saldo no Protheus. "
             "Lote não encontrado: lista os lotes que começam com o que foi digitado. Aperte Enter para buscar.")

    termo_limpo = termo_busca.strip() if unidade else ""
    if termo_limpo:
        if len(termo_limpo) < 3:
            st.warning("⚠️ Digite pelo menos **3 caracteres** do lote.")
        else:
            with st.spinner("Procurando..."):
                try:
                    valores_base = carregar_base_localizacao()
                except Exception:
                    valores_base = [[]]
                    st.warning("⚠️ Não consegui ler a Base de Localização agora. Mostrando só o estoque.")
                try:
                    estoque_loc, hora_est = carregar_estoque()
                except Exception:
                    estoque_loc, hora_est = None, ""
                    st.warning("⚠️ Não consegui ler o estoque do Protheus agora. Mostrando só a localização.")
                try:
                    produtos_loc = carregar_produtos()
                except Exception:
                    produtos_loc = {}
                achados, exato = buscar_lote(termo_limpo, valores_base, estoque_loc, filial=unidade)
                outras_unidades = []
                if not achados:   # não achou aqui: confere se existe em outra unidade
                    outros, _ = buscar_lote(termo_limpo, valores_base, estoque_loc)
                    outras_unidades = sorted(set(str(r["filial"]).zfill(2) for r in outros if r["filial"]))

            def _descricao(r):
                return produtos_loc.get(r["codigo"], "") or r["produto"]

            def _saldo_txt(r):
                if r["saldo"] is None:
                    return "Sem saldo no Protheus"
                return f"{formatar_ton(r['saldo'])} t (armazém {r['armazens_saldo']})"

            if not achados:
                st.error(f"❌ Nenhum lote encontrado para **{termo_limpo}** na unidade "
                         f"**{unidade} - {UNIDADES[unidade]}**, nem na Base de Localização nem no estoque "
                         "do Protheus. Confira se digitou certo.")
                if outras_unidades:
                    nomes = ", ".join(f"**{c} - {UNIDADES.get(c, 'outra filial')}**" for c in outras_unidades)
                    st.info(f"ℹ️ Mas existe lote com esse número em: {nomes}. Para ver os detalhes, "
                            "troque a unidade no topo.")

            elif exato and len(achados) == 1:
                r = achados[0]
                if r["locais"]:
                    local_txt = " / ".join(r["locais"])
                    st.markdown(
                        f"<div style='font-size:13px;color:#808495;margin-top:8px'>📍 LOCALIZAÇÃO</div>"
                        f"<div style='font-size:48px;font-weight:800;line-height:1.1'>{local_txt}</div>",
                        unsafe_allow_html=True)
                    quando = "hoje" if r["dias"] <= 0 else ("há 1 dia" if r["dias"] == 1 else f"há {r['dias']} dias")
                    data_txt = r["data"].strftime("%d/%m/%Y às %H:%M")
                    if r["dias"] > DIAS_LEITURA_ANTIGA:
                        st.warning(f"⚠️ Lido em **{data_txt}** ({quando}). A localização pode estar "
                                   "desatualizada, confira no local.")
                    else:
                        st.success(f"✅ Lido em **{data_txt}** ({quando}).")
                    if len(r["locais"]) > 1:
                        st.caption("Este lote foi lido em mais de um local na mesma leitura.")
                else:
                    st.warning(f"🔍 O lote **{r['lote']}** não está na Base de Localização. "
                               + (f"**Saldo no Protheus: {_saldo_txt(r)}**, ou seja, o material existe "
                                  "mas ainda não foi lido em nenhum local." if r["saldo"] is not None else ""))

                campos = [
                    ("Lote", r["lote"]), ("Código", r["codigo"] or "—"),
                    ("Descrição", _descricao(r) or "—"),
                    ("Filial / Armazém", f"{r['filial'] or '—'} / {r['armazem'] or '—'}"),
                    ("Saldo no Protheus", _saldo_txt(r)), ("Leitura de origem", r["origem"] or "—"),
                ]
                celulas = "".join(
                    f"<div><div style='font-size:13px;color:#808495'>{rot}</div>"
                    f"<div style='font-size:16px;font-weight:600'>{val}</div></div>" for rot, val in campos)
                st.markdown(f"<div style='display:grid;grid-template-columns:1fr 1fr 2fr;gap:14px 24px;"
                            f"margin:12px 0'>{celulas}</div>", unsafe_allow_html=True)
                if hora_est:
                    st.caption(f"Estoque do Protheus copiado pelo robô em {hora_est}.")

            else:
                st.warning(f"🔎 Lote **{termo_limpo}** não encontrado, porém foram encontrados os "
                           f"**{len(achados)} lote(s)** abaixo que iniciam com a mesma sequência:")
                LIMITE_LISTA = 200
                if len(achados) > LIMITE_LISTA:
                    st.caption(f"Mostrando os {LIMITE_LISTA} primeiros. Digite mais caracteres para filtrar.")
                    achados = achados[:LIMITE_LISTA]
                tabela = pd.DataFrame([{
                    "Lote": r["lote"],
                    "Localização": " / ".join(r["locais"]) or "NÃO LIDO",
                    "Lido em": (r["data"].strftime("%d/%m/%Y") if r["data"] else ""),
                    "Dias": "" if r["dias"] is None else str(r["dias"]),
                    "Descrição": _descricao(r),
                    "Saldo Protheus (t)": "Sem saldo" if r["saldo"] is None else formatar_ton(r["saldo"]),
                } for r in achados])
                cores = ["#FFE8CC" if not r["locais"] else
                         ("#FFF6CC" if r["dias"] is not None and r["dias"] > DIAS_LEITURA_ANTIGA else "")
                         for r in achados]
                st.dataframe(
                    tabela.style.apply(lambda row: [f"background-color: {cores[row.name]}" if cores[row.name]
                                                    else ""] * len(row), axis=1),
                    hide_index=True, use_container_width=True)
                st.caption(f"🟧 Não lido em nenhum local (só existe no estoque do Protheus) · "
                           f"🟨 Lido há mais de {DIAS_LEITURA_ANTIGA} dias. Para ver os detalhes de um lote, "
                           "digite o número completo.")
                if hora_est:
                    st.caption(f"Estoque do Protheus copiado pelo robô em {hora_est}.")                                    

# =====================================================================================
# ABA 6: ZEBRA (atalho para a tela do Coletor no celular Zebra)
# =====================================================================================
with aba_zebra:
    URL_SITE = "https://conversorinventariov4.streamlit.app/"
    st.info("📲 **Para usar no celular Zebra.** O botão abaixo abre a tela do **Coletor**: o operador bipa o "
            "QR do local e as etiquetas, e as leituras vão direto para o sistema, sem arquivo. "
            "Depois, no notebook, elas são puxadas na aba **Leitor de Mão** → *Puxar leituras do Coletor Zebra*.")
    if not unidade:
        st.warning(AVISO_SEM_UNIDADE)
    else:
        url_coletor = f"{URL_SITE}?modo=coletor&unidade={unidade}"
        st.link_button(f"📲 Abrir Coletor Zebra ({unidade} - {UNIDADES[unidade]})", url_coletor,
                       type="primary", use_container_width=True,
                       help="Abre a tela do Coletor numa guia nova do Chrome, já com esta unidade.")
        st.markdown("---")
        st.markdown("**Endereço direto do Coletor desta unidade:**")
        st.code(url_coletor, language=None)
        st.caption("💡 Para o Coletor abrir sozinho num Zebra: no Chrome do aparelho, vá em ⋮ → Configurações → "
                   "Página inicial, ative e cole este endereço. Depois é só tocar na casinha 🏠 do Chrome. "
                   "Cada unidade tem o seu endereço (muda só o número no final).")                    