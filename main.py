import zipfile
from io import TextIOWrapper
import pandas as pd

zip_path = "Estabelecimentos0.zip"
arquivo_com_cnpj = None
manipula_linha = ""

campos_estabelecimentos = [
    "CNPJ BÁSICO",
    "CNPJ ORDEM",
    "CNPJ DV",
    "IDENTIFICADOR MATRIZ/FILIAL",
    "NOME FANTASIA",
    "SITUAÇÃO CADASTRAL",
    "DATA SITUAÇÃO CADASTRAL",
    "MOTIVO SITUAÇÃO CADASTRAL",
    "NOME DA CIDADE NO EXTERIOR",
    "PAIS",
    "DATA DE INÍCIO ATIVIDADE",
    "CNAE FISCAL PRINCIPAL",
    "CNAE FISCAL SECUNDÁRIA",
    "TIPO DE LOGRADOURO",
    "LOGRADOURO",
    "NÚMERO",
    "COMPLEMENTO",
    "BAIRRO",
    "CEP",
    "UF",
    "MUNICÍPIO",
    "DDD 1",
    "TELEFONE 1",
    "DDD 2",
    "TELEFONE 2",
    "DDD DO FAX",
    "FAX",
    "CORREIO ELETRÔNICO",
    "SITUAÇÃO ESPECIAL",
    "DATA DA SITUAÇÃO ESPECIAL"
]

cep_carandai = "36280"

empresas_carandai = []

with zipfile.ZipFile(zip_path, "r") as zf:
    arquivo_com_cnpj = zf.namelist()[0]

    print(f'Lendo arquivo: {arquivo_com_cnpj}')

    with zf.open(arquivo_com_cnpj) as fbin:
        with TextIOWrapper(fbin, encoding='latin1') as ftxt:
            for i, linha in enumerate(ftxt, start=1):
                manipula_linha = linha.strip()
                dados_linha = manipula_linha.split(";")
                cep_desformatado = dados_linha[18] if len(dados_linha) > 17 else ''
                cep_formatado = cep_desformatado.replace('"', "")[:5]
                if cep_formatado == cep_carandai:
                    empresas_carandai.append(linha)
                # if i == 1:
                #     break

# Posição com CEP: 18

if not empresas_carandai:
    print("Nenhuma empresa encontrada.")
else:
    df = pd.Series(empresas_carandai).str.split(";", expand=True)
    df.columns = campos_estabelecimentos    

    with pd.ExcelWriter("empresas.xlsx", engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    
    print(f"Ok! {len(df)} linha(s) exportadas.")
