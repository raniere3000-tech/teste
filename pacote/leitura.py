"""Lê uma planilha, reconhece se é OS executada ou base de ligações e devolve registros enxutos."""
import json
import os
import re
import unicodedata

import pandas as pd

_AQUI = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(_AQUI, "regras.json"), encoding="utf-8") as _f:
    REGRAS = json.load(_f)


def norm(v):
    s = "" if v is None else str(v)
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().upper()


def chave_mat(v):
    s = "" if v is None else str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    s = re.sub(r"\D", "", s).lstrip("0")
    return s


def _le_csv(caminho):
    """CSV/TXT tolerante: escolhe o separador (; tab , |) que dá mais colunas no cabeçalho
    e aceita linhas com quantidade diferente de campos (título antes do cabeçalho, vírgula decimal etc.)."""
    import csv
    bruto = open(caminho, "rb").read()
    for enc in ("utf-8-sig", "latin-1"):
        try:
            txt = bruto.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    linhas = txt.splitlines()
    amostra = linhas[:30]
    def largura(sep):
        rows = list(csv.reader(amostra, delimiter=sep))
        return max((len(r) for r in rows), default=0)
    sep = max([";", "\t", ",", "|"], key=largura)
    rows = list(csv.reader(linhas, delimiter=sep))
    n = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (n - len(r)) for r in rows if any(c.strip() for c in r)]
    return pd.DataFrame(rows, dtype=str)


def _brutas(caminho):
    """Devolve [(nome_aba, DataFrame sem cabeçalho)]."""
    ext = caminho.lower().rsplit(".", 1)[-1]
    if ext in ("csv", "txt"):
        return [("csv", _le_csv(caminho))]
    motor = "xlrd" if ext == "xls" else "openpyxl"
    abas = pd.read_excel(caminho, sheet_name=None, header=None, dtype=str, engine=motor)
    return list(abas.items())


def _acha_cabecalho(df, obrigatorias):
    obr = [norm(c) for c in obrigatorias]
    for i in range(min(20, len(df))):
        linha = {norm(x) for x in df.iloc[i].tolist()}
        if all(o in linha for o in obr):
            return i
    return None


def _monta(df, i):
    nomes, vistos = [], {}
    for x in df.iloc[i].tolist():
        n = "" if x is None or (isinstance(x, float) and pd.isna(x)) else str(x).strip()
        k = norm(n)
        if k in vistos:
            vistos[k] += 1
            n = f"{n}__{vistos[k]}"
        else:
            vistos[k] = 0
        nomes.append(n)
    out = df.iloc[i + 1:].copy()
    out.columns = nomes
    return out.fillna("")


def _col(df, nome):
    alvo = norm(nome)
    for c in df.columns:
        if norm(c) == alvo:
            return c
    return None


def _data_iso(v):
    if v is None or str(v).strip() == "":
        return ""
    s = str(v).strip()
    try:
        if re.match(r"^\d{4}-\d{2}-\d{2}", s):
            d = pd.to_datetime(s[:19], errors="coerce")
        elif re.fullmatch(r"\d+(\.\d+)?", s):  # número de série do Excel
            d = pd.Timestamp("1899-12-30") + pd.to_timedelta(float(s), unit="D")
        else:
            d = pd.to_datetime(s, dayfirst=True, errors="coerce")
    except Exception:
        return ""
    return "" if pd.isna(d) else d.strftime("%Y-%m-%d")


def _os(df, cat=""):
    """cat: "" = planilha de OS comum, "tc" = Till compartilhado, "te" = Til existente."""
    R = REGRAS["os"]
    C = {k: _col(df, v) for k, v in R["colunas"].items()}
    g = lambda row, k: str(row[C[k]]).strip() if C[k] else ""
    alvo = norm(R["codigo_alvo"])
    execs = {norm(s) for s in R["status_executada"]}
    impl = norm(R["implantacao"])
    kw_tc = [norm(x) for x in R.get("til_compartilhado_codigo_contem", ["COMPARTILHADO"])]
    regs, fora, n_tc, n_te = [], 0, 0, 0
    for _, row in df.iterrows():
        cod = norm(g(row, "codigo"))
        te = cat == "te"
        tc = not te and (cat == "tc" or any(k in cod for k in kw_tc))
        if not (tc or te) and alvo not in cod:
            fora += 1
            continue
        n_tc += 1 if tc else 0
        n_te += 1 if te else 0
        st = g(row, "status")
        e = norm(st) in execs
        regs.append({
            "id": g(row, "id"), "r": g(row, "recurso"), "m": chave_mat(g(row, "matricula")),
            "d": _data_iso(g(row, "data")), "c": g(row, "cidade"), "b": g(row, "bairro"),
            "en": g(row, "endereco"), "cl": g(row, "cliente"), "s": st,
            "e": e, "i": e and impl in norm(g(row, "adicionais")),
            "tc": tc, "te": te, "cod": g(row, "codigo"), "ad": g(row, "adicionais"), "fim": g(row, "fim"),
        })
    faltando = [R["colunas"][k] for k, v in C.items() if v is None]
    return regs, {"fora_do_codigo": fora, "til_compartilhado": n_tc, "til_existente": n_te, "colunas_ausentes": faltando}


def _base(df):
    R = REGRAS["base"]
    C = {k: _col(df, v) for k, v in R["colunas"].items()}
    g = lambda row, k: str(row[C[k]]).strip() if C[k] else ""
    pad = norm(R["faturamento_padronizacao_contem"])
    nao = {norm(x) for x in R["engenharia_valores_nao"]}
    regs = []
    for _, row in df.iterrows():
        m = chave_mat(g(row, "matricula"))
        if not m:
            continue
        fr = g(row, "faturamento")
        cl = "SEM" if not norm(fr) else ("PAD" if pad in norm(fr) else "IND")
        regs.append({
            "m": m, "cl": g(row, "cliente"), "c": g(row, "cidade"), "b": g(row, "bairro"),
            "rua": g(row, "logradouro") or "SEM LOGRADOURO", "en": g(row, "endereco"),
            "f": cl, "fr": fr, "eng": norm(g(row, "engenharia")) not in nao, "sit": g(row, "situacao"),
            "sub": g(row, "subcategoria"), "eco": g(row, "economias"), "engv": g(row, "engenharia"),
        })
    faltando = [R["colunas"][k] for k, v in C.items() if v is None]
    return regs, {"colunas_ausentes": faltando}


def _valor(v):
    t = str(v).strip().replace("R$", "").replace(" ", "")
    if not t or t.lower() == "nan":
        return 0.0
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def _fat(df):
    R = REGRAS["fat"]
    C = {k: _col(df, v) for k, v in R["colunas"].items()}
    g = lambda row, k: str(row[C[k]]).strip() if C[k] and str(row[C[k]]).strip().lower() != "nan" else ""
    so_letras = lambda t: re.sub(r"[^A-Z0-9]", "", norm(t))
    alvos = R.get("rubrica_contem", "")
    alvos = [so_letras(a) for a in (alvos if isinstance(alvos, list) else [alvos]) if so_letras(a)]
    regs, fora = [], 0
    for _, row in df.iterrows():
        m = chave_mat(g(row, "matricula"))
        if not m:
            continue
        rub = g(row, "rubrica")
        if alvos and not any(a in so_letras(rub) for a in alvos):
            fora += 1
            continue
        regs.append({"m": m, "cl": g(row, "cliente"), "cat": g(row, "categoria"), "rua": g(row, "logradouro"),
                     "nr": g(row, "porta"), "b": g(row, "bairro"), "c": g(row, "localidade"), "en": g(row, "endereco"),
                     "gr": g(row, "grupo"), "rt": g(row, "rota"), "rub": rub, "val": _valor(row[C["valor"]]) if C["valor"] else 0.0,
                     "ref": g(row, "referencia"), "venc": _data_iso(row[C["vencimento"]]) if C["vencimento"] else "", "sit": g(row, "situacao")})
    faltando = [R["colunas"][k] for k, v in C.items() if v is None]
    return regs, {"colunas_ausentes": faltando, "fora_da_rubrica": fora}


def le_arquivo(caminho, nome):
    """Retorna dict: tipo ('os' | 'base' | 'nao_usado'), registros, linhas, info, motivo."""
    base_nome = norm(os.path.basename(nome))
    if base_nome.startswith(norm(REGRAS["prefixo_bases_geradas"])):
        return {"arquivo": nome, "tipo": "nao_usado", "motivo": "base gerada pelo próprio painel", "registros": [], "linhas": 0}
    try:
        abas = _brutas(caminho)
    except Exception as e:  # noqa: BLE001
        return {"arquivo": nome, "tipo": "nao_usado", "motivo": f"erro ao abrir: {e}", "registros": [], "linhas": 0}
    nome_sp = norm(re.sub(r"[_\-.]+", " ", os.path.basename(nome)))
    tc_arquivo = any(norm(t) in nome_sp or norm(t) in nome_sp.replace(" ", "") for t in REGRAS["os"].get("til_compartilhado_nome", ["TIL COMPARTILHADO"]))
    aba_tc = [norm(x) for x in REGRAS["os"].get("abas_til_compartilhado", ["TIL COMPARTILHADO"])]
    aba_te = [norm(x) for x in REGRAS["os"].get("abas_til_existente", ["TIL EXISTENTE"])]
    cat_aba = lambda aba: "tc" if any(x in norm(aba) for x in aba_tc) else "te" if any(x in norm(aba) for x in aba_te) else ""
    # pasta de trabalho com abas de Til (qualquer nome de arquivo): lê SÓ essas abas, todas juntas
    abas_til = [(a, b) for a, b in abas if cat_aba(a)]
    if abas_til:
        regs, infos, linhas = [], [], 0
        for aba, bruto in abas_til:
            i = _acha_cabecalho(bruto, REGRAS["os"]["colunas_obrigatorias"])
            if i is None:
                infos.append(f"aba {aba}: cabeçalho não reconhecido")
                continue
            df = _monta(bruto, i)
            r, inf = _os(df, cat_aba(aba))
            regs += r; linhas += len(df)
            infos.append(f"aba {aba}: {len(r)} OS ({'Till compartilhado' if cat_aba(aba) == 'tc' else 'Til existente'})")
        return {"arquivo": nome, "tipo": "os", "registros": regs, "linhas": linhas, "motivo": "",
                "info": {"aba": ", ".join(a for a, _ in abas_til), "til_compartilhado": sum(1 for x in regs if x["tc"]),
                         "til_existente": sum(1 for x in regs if x["te"]), "abas": infos, "colunas_ausentes": []}}
    # tenta pelas colunas; o nome do arquivo decide a ordem de tentativa
    ordem = ["fat", "os", "base"]
    if any(norm(p) in base_nome for p in REGRAS["base"]["reconhece_nome"]) and not any(
            norm(p) in base_nome for p in REGRAS["os"]["reconhece_nome"]):
        ordem = ["fat", "base", "os"]
    for aba, bruto in abas:
        for tipo in ordem:
            i = _acha_cabecalho(bruto, REGRAS[tipo]["colunas_obrigatorias"])
            if i is None:
                continue
            df = _monta(bruto, i)
            regs, info = _os(df, "tc" if tc_arquivo else "") if tipo == "os" else _fat(df) if tipo == "fat" else _base(df)
            info["aba"] = aba
            return {"arquivo": nome, "tipo": tipo, "registros": regs, "linhas": len(df), "info": info, "motivo": ""}
    obr = " / ".join(f"{REGRAS[t]['rotulo']}: {', '.join(REGRAS[t]['colunas_obrigatorias'])}" for t in ("os", "base", "fat"))
    return {"arquivo": nome, "tipo": "nao_usado", "registros": [], "linhas": 0,
            "motivo": f"cabeçalho não reconhecido (procuro {obr})"}


def le_json(caminho, nome):
    return json.dumps(le_arquivo(caminho, nome), ensure_ascii=False)
