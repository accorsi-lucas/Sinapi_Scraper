import os
import re
import sys
import argparse
from openpyxl import load_workbook, Workbook

def extrair_codigo_hyperlink(valor_celula):
    if isinstance(valor_celula, (int, float)):
        return int(valor_celula) if valor_celula != 0 else None
    
    if isinstance(valor_celula, str):
        if 'HYPERLINK' in valor_celula.upper():
            # MATCH pode ter um ,0) no meio. O código final está no fim da formula.
            match = re.search(r',\s*(\d+)\s*\)$', valor_celula)
            if match:
                return int(match.group(1))
        if valor_celula.isdigit():
            return int(valor_celula)
            
    return None

def limpar_valor_numerico(valor):
    if valor in (None, '-', '', ' '):
        return 0.0
    if isinstance(valor, str):
        valor = valor.strip()
        if valor == '-':
            return 0.0
        try:
            return float(valor.replace(',', '.'))
        except ValueError:
            return 0.0
    return float(valor)

def extrair_csd(ws, ufs):
    print("extraindo aba CSD (serviços)...")
    header_row = 9
    indices_ufs = {}
    
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
        temp_indices = {}
        for c_idx, val in enumerate(row):
            if val and isinstance(val, str):
                v_upper = val.strip().upper()
                if v_upper in ufs and v_upper not in temp_indices:
                    temp_indices[v_upper] = c_idx
        if all(uf in temp_indices for uf in ufs):
            header_row = r_idx
            indices_ufs = temp_indices
            break

    if not indices_ufs:
        raise ValueError(f"nao localizou {ufs} no cabeçalho do CSD.")

    dados = []
    falhas_codigo = 0
    
    for r_idx, row in enumerate(ws.iter_rows(min_row=header_row + 2, values_only=True), start=header_row + 2):
        if not row or len(row) < 4:
            continue
            
        grupo = row[0]
        codigo_raw = row[1]
        descricao = row[2]
        unidade = row[3]
        
        if not codigo_raw and not descricao:
            continue
            
        codigo = extrair_codigo_hyperlink(codigo_raw)
        
        if codigo is None:
            if descricao and not unidade:
                pass # cabecalho de secao pai no meio da tabela
            elif codigo_raw:
                falhas_codigo += 1
            continue
            
        custo_pr = limpar_valor_numerico(row[indices_ufs['PR']])
        custo_sc = limpar_valor_numerico(row[indices_ufs['SC']])
        custo_sp = limpar_valor_numerico(row[indices_ufs['SP']])
        
        dados.append([
            grupo if grupo else "",
            codigo,
            descricao if descricao else "",
            unidade if unidade else "",
            custo_pr,
            custo_sc,
            custo_sp
        ])
        
    return dados, falhas_codigo

def extrair_isd(ws, ufs):
    print("extraindo aba ISD (insumos)...")
    header_row = 4
    indices_ufs = {}
    
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
        temp_indices = {}
        for c_idx, val in enumerate(row):
            if val and isinstance(val, str):
                v_upper = val.strip().upper()
                if v_upper in ufs and v_upper not in temp_indices:
                    temp_indices[v_upper] = c_idx
        if all(uf in temp_indices for uf in ufs):
            header_row = r_idx
            indices_ufs = temp_indices
            break
            
    if not indices_ufs:
        raise ValueError(f"nao localizou {ufs} no cabecalho do ISD.")

    dados = []
    
    for row in ws.iter_rows(min_row=header_row + 2, values_only=True):
        if not row or len(row) < 4:
            continue
            
        classificacao = row[0]
        codigo_raw = row[1]
        descricao = row[2]
        unidade = row[3]
        
        if not codigo_raw:
            continue
            
        codigo = extrair_codigo_hyperlink(codigo_raw)
        if codigo is None:
            continue
            
        preco_pr = limpar_valor_numerico(row[indices_ufs['PR']])
        preco_sc = limpar_valor_numerico(row[indices_ufs['SC']])
        preco_sp = limpar_valor_numerico(row[indices_ufs['SP']])
        
        dados.append([
            classificacao if classificacao else "",
            codigo,
            descricao if descricao else "",
            unidade if unidade else "",
            preco_pr,
            preco_sc,
            preco_sp
        ])
        
    return dados

def extrair_mo(ws, ufs):
    print("extraindo aba de mo...")
    header_row = 6
    indices_ufs = {}
    
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
        temp_indices = {}
        for c_idx, val in enumerate(row):
            if val and isinstance(val, str):
                v_upper = val.strip().upper()
                if v_upper in ufs and v_upper not in temp_indices:
                    temp_indices[v_upper] = c_idx
        if all(uf in temp_indices for uf in ufs):
            header_row = r_idx
            indices_ufs = temp_indices
            break
            
    if not indices_ufs:
        raise ValueError(f"nao localizou {ufs} no cabecalho da aba MO.")

    dados = []
    
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or len(row) < 4:
            continue
            
        grupo = row[0]
        codigo_raw = row[1]
        descricao = row[2]
        unidade = row[3]
        
        if not codigo_raw:
            continue
            
        codigo = extrair_codigo_hyperlink(codigo_raw)
        if codigo is None:
            continue
            
        mo_pr = limpar_valor_numerico(row[indices_ufs['PR']])
        mo_sc = limpar_valor_numerico(row[indices_ufs['SC']])
        mo_sp = limpar_valor_numerico(row[indices_ufs['SP']])
        
        dados.append([
            grupo if grupo else "",
            codigo,
            descricao if descricao else "",
            unidade if unidade else "",
            mo_pr,
            mo_sc,
            mo_sp
        ])
        
    return dados

def gerar_arquivo_saida(dados_csd, falhas_csd, dados_isd, dados_mo, saida_path):
    print(f"\nescrevendo excel final em: {saida_path}")
    wb_out = Workbook()
    
    ws_csd = wb_out.active
    ws_csd.title = "Serviços SD"
    ws_csd.append(["Grupo", "Código da\nComposição", "Descrição", "Unidade", "PR - Custos (R$)", "SC - Custos (R$)", "SP - Custo (R$)"])
    for row in dados_csd:
        ws_csd.append(row)
        
    ws_isd = wb_out.create_sheet(title="Insumos SD")
    ws_isd.append(["Classificação", "Código do\nInsumo", "Descrição do Insumo", "Unidade", "PR", "SC", "SP"])
    for row in dados_isd:
        ws_isd.append(row)
        
    ws_mo = wb_out.create_sheet(title="Mão de Obra SD")
    ws_mo.append(["Grupo", "Código da\nComposição", "Descrição", "Unidade", "PR", "SC", "SP"])
    for row in dados_mo:
        ws_mo.append(row)
        
    wb_out.save(saida_path)
    
    print("\n" + "="*40)
    print("RELATÓRIO DE PROCESSAMENTO SINAPI")
    print("="*40)
    
    print("\n=== Serviços SD ===")
    print(f"Linhas carregadas: {len(dados_csd)}")
    if falhas_csd > 0:
        print(f"Atenção: {falhas_csd} códigos ignorados (falha no parse da formula ou vazios)")
    if dados_csd:
        ex = dados_csd[0]
        desc = ex[2][:40] + "..." if len(ex[2]) > 40 else ex[2]
        print(f"Exemplo: {ex[1]} | {desc} | {ex[3]} | PR: {ex[4]} | SC: {ex[5]} | SP: {ex[6]}")
        
    print("\n=== Insumos SD ===")
    print(f"Linhas carregadas: {len(dados_isd)}")
    if dados_isd:
        ex = dados_isd[0]
        desc = ex[2][:40] + "..." if len(ex[2]) > 40 else ex[2]
        print(f"Exemplo: {ex[1]} | {desc} | {ex[3]} | PR: {ex[4]} | SC: {ex[5]} | SP: {ex[6]}")
        
    print("\n=== Mão de Obra SD ===")
    print(f"Linhas carregadas: {len(dados_mo)}")
    if dados_mo:
        ex = dados_mo[0]
        desc = ex[2][:40] + "..." if len(ex[2]) > 40 else ex[2]
        print(f"Exemplo: {ex[1]} | {desc} | {ex[3]} | PR: {ex[4]} | SC: {ex[5]} | SP: {ex[6]}")
        
    print(f"\nfeito! planilha exportada pra {saida_path}\n")

def processar_relatorios(ref_file, mo_file, out_file):
    if not os.path.exists(ref_file):
        print(f"Erro: arquivo de referência não encontrado ({ref_file})", file=sys.stderr)
        return False
        
    if not os.path.exists(mo_file):
        print(f"Erro: arquivo de mão de obra não encontrado ({mo_file})", file=sys.stderr)
        return False
        
    ufs_alvo = ['PR', 'SC', 'SP']
    
    print("Lendo o relatório de referência...")
    ref_wb = load_workbook(ref_file, data_only=False, read_only=True)
    
    print("Lendo o relatório de mão de obra...")
    mo_wb = load_workbook(mo_file, data_only=False, read_only=True)
    
    try:
        dados_csd, falhas_csd = extrair_csd(ref_wb['CSD'], ufs_alvo)
        dados_isd = extrair_isd(ref_wb['ISD'], ufs_alvo)
        
        s_name_mo = None
        for s in mo_wb.sheetnames:
            if 'SEM' in s.upper() and 'DESONERA' in s.upper():
                s_name_mo = s
                break
                
        if not s_name_mo:
            raise ValueError("nao achei aba SEM Desoneracao no mo_file")
            
        dados_mo = extrair_mo(mo_wb[s_name_mo], ufs_alvo)
        
        gerar_arquivo_saida(dados_csd, falhas_csd, dados_isd, dados_mo, out_file)
        return True
    except Exception as e:
        print(f"Erro ao processar: {e}", file=sys.stderr)
        return False
    finally:
        ref_wb.close()
        mo_wb.close()

def main():
    parser = argparse.ArgumentParser(description="Consolida relatórios SINAPI sem desoneração para PR, SC e SP.")
    parser.add_argument("ref_file", help="Caminho do SINAPI_Referência_AAAA_MM.xlsx")
    parser.add_argument("mo_file", help="Caminho do SINAPI_mao_de_obra_AAAA_MM.xlsx")
    parser.add_argument("--out", dest="out_file", help="Destino XLSX opcional", default="")
    
    args = parser.parse_args()
    
    ref_file = args.ref_file
    mo_file = args.mo_file
    out_file = args.out_file
    
    match_data = re.search(r'(\d{4}_\d{2})', os.path.basename(ref_file))
    ano_mes = match_data.group(1) if match_data else "AAAA_MM"
    
    if not out_file:
        out_file = os.path.join(os.path.dirname(ref_file), f"SINAPI_base_PR_SC_SP_{ano_mes}.xlsx")
        
    return 0 if processar_relatorios(ref_file, mo_file, out_file) else 1

if __name__ == "__main__":
    sys.exit(main())
