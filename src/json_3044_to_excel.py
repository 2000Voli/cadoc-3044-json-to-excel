
import json
import re
import pandas as pd
import chardet
from pathlib import Path


input_dir = Path("data/jsons")
output_file = r"outputs/3044.xlsx"
EXCEL_MAX_ROWS = 1_048_000


def detectar_encoding(caminho: Path) -> str:
    with open(caminho, "rb") as f:
        raw = f.read(10000)
    enc = chardet.detect(raw)["encoding"] or "utf-8"
    if raw.startswith(b"\xef\xbb\xbf") and "utf-8" in enc.lower():
        return "utf-8-sig"
    return enc

def _contexto_erro(texto: str, pos: int, largura: int = 80) -> str:
    i = max(0, pos - largura)
    f = min(len(texto), pos + largura)
    return texto[i:f].replace("\n", "\\n")

_re_trailing_commas = re.compile(r",\s*([\]}])")
_re_line_comment = re.compile(r"//.*?$", re.MULTILINE)
_re_block_comment = re.compile(r"/\*.*?\*/", re.DOTALL)
_re_nan_inf = re.compile(r"\b(?:NaN|Infinity|-Infinity)\b")
_re_ctrl = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

def _append_missing_closers(texto: str) -> str:
    """
    Ignora conteúdo dentro de strings e, ao final,
    acrescenta os fechamentos que faltarem na ordem correta.
    """
    pares = {'{': '}', '[': ']'}
    aberturas = set(pares.keys())
    fechamentos = set(pares.values())

    stack = []
    em_string = False
    escape = False

    for ch in texto:
        if em_string:
            if escape:
                escape = False
            elif ch == '\\':
                escape = True
            elif ch == '"':
                em_string = False
            continue
        else:
            if ch == '"':
                em_string = True
                continue
            if ch in aberturas:
                stack.append(ch)
            elif ch in fechamentos:
                if stack and pares.get(stack[-1]) == ch:
                    stack.pop()
                else:
                    # fechamento inesperado: ignora
                    pass

    while stack:
        ch_abre = stack.pop()
        texto += pares[ch_abre]
    return texto

def _safe_insert_commas_between_objects(texto: str) -> str:
    """
    Insere vírgulas entre '}{' fora de strings.
    """
    out = []
    em_string = False
    escape = False
    prev = ''

    for ch in texto:
        if em_string:
            out.append(ch)
            if escape:
                escape = False
            elif ch == '\\':
                escape = True
            elif ch == '"':
                em_string = False
            continue
        else:
            if ch == '"':
                em_string = True
                out.append(ch)
                continue

            if prev == '}' and ch == '{':
                out.append(', ')
            out.append(ch)
            prev = ch
    return ''.join(out)

# sanitizando o arquivo JSON

def sanear_json(texto: str) -> str:
    # Remove BOM textual
    if texto.startswith("\ufeff"):
        texto = texto.lstrip("\ufeff")

    # Limpeza básica
    texto = _re_block_comment.sub("", texto)      # /* ... */
    texto = _re_line_comment.sub("", texto)       # // ...
    texto = _re_nan_inf.sub("null", texto)        # NaN/Infinity
    texto = _re_ctrl.sub("", texto)               # controles ASCII
    texto = _re_trailing_commas.sub(r"\1", texto) # vírgula antes de } ]

    # Possíveis erros
    # a) ']}}, {' -> ']}, {' (remove '}' extra antes da vírgula)
    texto = re.sub(r"\]\s*\}\s*\}\s*,\s*\{", r"]}, {", texto)
    # b) '}}]' -> '}]' (chave extra antes de ])
    texto = re.sub(r"\}\s*\}(?=\s*\])", r"}", texto)
    # c) '}, ]' -> '}]' (vírgula antes de fechar array)
    texto = re.sub(r"\}\s*,\s*(?=\])", r"}", texto)

    # Vírgula entre objetos colados via regex 
    texto = re.sub(r"\}\s*\{", r"}, {", texto)

    # Colapsar sequências de fechamentos redundantes até estabilizar
    def _fix_closers(s: str) -> str:
        before = None
        after = s
        while before != after:
            before = after
            after = re.sub(r"\]\s*\](?!\s*[,}\]])", r"]", after)  # ']]' -> ']'
            after = re.sub(r"\}\s*\}(?!\s*[,}\]])", r"}", after)  # '}}' -> '}'
            after = re.sub(r"\}\s*\]\s*\]", r"}]", after)         # '}]]' -> '}]'
            after = re.sub(r"\]\s*\}\s*\}", r"]}", after)         # ']} }' -> ']}'
        return after

    texto = _fix_closers(texto)

    # Normalizações finais (fora de strings)
    texto = _safe_insert_commas_between_objects(texto)  # reforça vírgulas entre '}{'
    texto = _append_missing_closers(texto)              # fecha '}]' (ou mais) se faltar
    return texto.strip()

# Faz a leitura do JSON sanitizado

def _ler_json_padrao(conteudo: str):
    data = json.loads(conteudo, strict=False)
    if isinstance(data, dict):
        return [data]
    if isinstance(data, list):
        return data
    raise ValueError("Topo do JSON não é objeto nem lista.")

def _ler_json_lines(conteudo: str):
    linhas = [l for l in conteudo.splitlines() if l.strip()]
    objs = []
    for l in linhas:
        objs.append(json.loads(l, strict=False))
    return objs

def carregar_json_robusto(caminho: Path):
    enc = detectar_encoding(caminho)
    with open(caminho, "r", encoding=enc, errors="replace") as f:
        bruto = f.read()

    # JSON padrão
    try:
        return _ler_json_padrao(bruto)
    except json.JSONDecodeError:
        pass

    # JSON-Lines
    try:
        return _ler_json_lines(bruto)
    except Exception:
        pass

    # Sanitização + tentativas novamente
    sane = sanear_json(bruto)

    # Dump do sanitizado para inspeção
    dump_path = str(caminho).rsplit(".", 1)[0] + ".sanitized.json"
    with open(dump_path, "w", encoding="utf-8") as _f:
        _f.write(sane)

    # Checagem de balanceamento 
    def checar_balanceamento(s: str):
        pares = {'{': '}', '[': ']'}
        stack = []
        em_string = False
        escape = False
        for ch in s:
            if em_string:
                if escape:
                    escape = False
                elif ch == '\\':
                    escape = True
                elif ch == '"':
                    em_string = False
                continue
            else:
                if ch == '"':
                    em_string = True
                    continue
                if ch in pares:
                    stack.append(ch)
                elif ch in (']', '}'):
                    if stack and pares[stack[-1]] == ch:
                        stack.pop()
                    else:
                        return f"Fechamento inesperado '{ch}'"
        return "OK" if not stack else f"Aberturas sem fechamento: {stack}"

    bal = checar_balanceamento(sane)
    if bal != "OK":
        print(f"[SANITIZAÇÃO] {caminho.name}: {bal}")

    try:
        return _ler_json_padrao(sane)
    except json.JSONDecodeError as e1:
        try:
            return _ler_json_lines(sane)
        except Exception:
            ctx = _contexto_erro(sane, e1.pos)
            raise ValueError(
                f"JSON inválido mesmo após sanitização: "
                f"linha {e1.lineno}, coluna {e1.colno}, pos {e1.pos}. "
                f"Trecho: ...{ctx}..."
            ) from e1

# Extraindo dados

def extrair_tabelas(remessas, nome_arquivo):
    remessas_rows, operacoes_mov_rows = [], []

    for remessa_idx, r in enumerate(remessas, start=1):
        remessas_rows.append({
            "arquivo": nome_arquivo,
            "remessa_id": remessa_idx,
            "cnpjIF": r.get("cnpjIF"),
            "dataHoraRemessa": r.get("dataHoraRemessa"),
            "envia3050": r.get("envia3050"),
        })

        for op_idx, op in enumerate(r.get("operacoes", []) or [], start=1):
            base = {
                "arquivo": nome_arquivo,
                "remessa_id": remessa_idx,
                "op_index": op_idx,
                "acao": op.get("acao"),
                "ipoc": op.get("ipoc"),
                "class3050": op.get("class3050"),
                "saldoDevedor": op.get("saldoDevedor"),
                "atraso": op.get("atraso"),
            }

            movimentos_encontrados = False

            for mov_idx, pag in enumerate(op.get("pagamentos", []) or [], start=1):
                linha = base.copy()
                linha.update({
                    "tipo_mov": "pagamento",
                    "mov_index": mov_idx,
                    "acao_mov": pag.get("acao"),
                    "data": pag.get("data"),
                    "valor": pag.get("valor"),
                })
                operacoes_mov_rows.append(linha)
                movimentos_encontrados = True

            for mov_idx, conc in enumerate(op.get("concessoes", []) or [], start=1):
                linha = base.copy()
                linha.update({
                    "tipo_mov": "concessao",
                    "mov_index": mov_idx,
                    "acao_mov": conc.get("acao"),
                    "data": conc.get("data"),
                    "valor": conc.get("valor"),
                })
                operacoes_mov_rows.append(linha)
                movimentos_encontrados = True

            if not movimentos_encontrados:
                linha = base.copy()
                linha.update({
                    "tipo_mov": None,
                    "mov_index": None,
                    "acao_mov": None,
                    "data": None,
                    "valor": None,
                })
                operacoes_mov_rows.append(linha)

    return remessas_rows, operacoes_mov_rows

# Exportação para Excel 
def _sheet_name_with_index(base_name: str, idx: int) -> str:
    suffix = f"_{idx}"
    max_base = 31 - len(suffix)
    base_trim = base_name[:max_base] if len(base_name) > max_base else base_name
    return base_trim + suffix

def _export_df_em_abas(df: pd.DataFrame, writer: pd.ExcelWriter,
                       base_sheet_name: str, max_rows: int = EXCEL_MAX_ROWS) -> None:
    if df.empty:
        df.head(0).to_excel(writer,
                            sheet_name=_sheet_name_with_index(base_sheet_name, 1),
                            index=False)
        return
    total = len(df)
    inicio = 0
    aba = 1
    while inicio < total:
        fim = min(inicio + max_rows, total)
        chunk = df.iloc[inicio:fim]
        sheet_name = _sheet_name_with_index(base_sheet_name, aba)
        chunk.to_excel(writer, sheet_name=sheet_name, index=False)
        inicio = fim
        aba += 1


def main() -> None:
    todos_remessas, todas_operacoes, erros = [], [], []

    for json_file in input_dir.glob("*.json"):
        # evita reprocessar os dumps sanitizados
        if json_file.name.endswith(".sanitized.json"):
            continue
        try:
            remessas = carregar_json_robusto(json_file)
            r_rows, o_rows = extrair_tabelas(remessas, json_file.stem)
            todos_remessas.extend(r_rows)
            todas_operacoes.extend(o_rows)
            print(f"Processado: {json_file.name}")
        except Exception as e:
            msg = str(e)
            print(f"[ERRO] {json_file.name}: {msg}")
            erros.append({"arquivo": json_file.name, "erro": msg})

    df_remessas = pd.DataFrame(todos_remessas)
    df_operacoes_mov = pd.DataFrame(todas_operacoes)
    df_erros = pd.DataFrame(erros)

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        _export_df_em_abas(df_remessas, writer, "Remessas", EXCEL_MAX_ROWS)
        _export_df_em_abas(df_operacoes_mov, writer, "OperacoesMovimentos", EXCEL_MAX_ROWS)
        if not df_erros.empty:
            df_erros.to_excel(writer, sheet_name="Erros", index=False)

    print(f"Arquivo Excel gerado: {output_file}")

if __name__ == "__main__":
    main()
