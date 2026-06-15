"""
process_cp.py — Conferir Protocolo · PPF Advocacia

Associa cada tarefa "Conferir Protocolo" ao seu prazo principal na base do
Legal One, categoriza por urgência e envia e-mails automáticos para advogados.

Categorias:
  A — Prazo cumprido       → conferir nos autos, depois cumprir o CP
  B — Prazo cancelado      → cancelar o CP manualmente no Legal One
  C — Prazo pendente, sem prazo fatal informado → revisão manual
  D — Prazo pendente, fatal amanhã → e-mail D-1 ao advogado
  E — Prazo pendente, fatal hoje   → e-mail urgente ao advogado

Uso:
  Manhã  (8-9h):  python process_cp.py base.xlsx cp.xlsx --ciclo manha [--dry-run]
  Tarde (14h):    python process_cp.py base.xlsx cp.xlsx --ciclo tarde  [--dry-run]
  Preview sem enviar: adicionar --dry-run
  Listar categorias: adicionar --lista
"""

import io
import sys
import json
import yaml
import smtplib
import pandas as pd
from pathlib import Path
from datetime import date, datetime, timedelta
from email import encoders
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText


# ─── COLUNAS — BASE COMPLETA ──────────────────────────────────────────────────

B_ID       = "Id"
B_STATUS   = "Status"
B_TIPO     = "Tipo"
B_SUBTIPO  = "Subtipo"
B_PREV     = "Data/hora de conclusão prevista"
B_FATAL    = "Prazo Fatal"
B_PASTA    = "Vínculos com processo / Pasta"
B_CNJ      = "Vínculos com processo / Número de CNJ"
B_EXECUTOR = "Envolvidos / Nome"
B_CADASTRO = "Data/hora de cadastro"
B_AND_DATA = "Andamentos / Data/hora cadastro"
B_AND_DESC = "Andamentos / Descrição"

# ─── COLUNAS — EXPORT DE CONFERIR PROTOCOLO ──────────────────────────────────

C_ID      = "Id"
C_DESC    = "Descrição"
C_PASTA   = "Pasta"
C_CNJ     = "Vínculos com processo / Número de CNJ"
C_ORGAO   = "Vínculos com processo / Órgão"
C_VARA    = "Vínculos com processo / Nome da vara/turma"
C_SUBTIPO = "Subtipo"
C_CLIENTE = "Cliente Principal"
C_ADV     = "Vínculos com processo  / ... /  Nome/razão social"
C_STATUS  = "Status"

HISTORICO_DIR = Path("historico")


# ─── CARGA ────────────────────────────────────────────────────────────────────

def carregar_base(path: str, data_corte: str | None = None) -> pd.DataFrame:
    """
    Carrega a base completa do Legal One.
    - Aplica filtro de data de cadastro (data_corte, formato YYYY-MM-DD) se informado.
    - Agrega andamentos por Id antes de deduplicar.
    - Retorna uma linha por Id com coluna 'andamentos_texto'.
    """
    df = pd.read_excel(path, header=1)
    df[B_ID] = pd.to_numeric(df[B_ID], errors="coerce").astype("Int64")

    for col in [B_PREV, B_FATAL, B_CADASTRO]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], dayfirst=True, errors="coerce")

    # Filtro de data de corte (exclui registros antigos)
    if data_corte and B_CADASTRO in df.columns:
        corte = pd.to_datetime(data_corte)
        df = df[df[B_CADASTRO] >= corte]

    # Agrega andamentos por Id antes de deduplicar
    and_agg = None
    if B_AND_DESC in df.columns:
        and_rows = df[df[B_AND_DESC].notna()][
            [B_ID, B_AND_DATA, B_AND_DESC]
        ].copy()
        if not and_rows.empty:
            and_rows[B_AND_DATA] = pd.to_datetime(
                and_rows[B_AND_DATA], dayfirst=True, errors="coerce"
            )
            and_rows = and_rows.sort_values(
                [B_ID, B_AND_DATA], ascending=[True, False]
            ).drop_duplicates(subset=[B_ID, B_AND_DESC])

            def _concat_and(g):
                partes = []
                for _, r in g.iterrows():
                    data = r[B_AND_DATA]
                    data_str = data.strftime("%d/%m/%Y") if pd.notna(data) else "?"
                    partes.append(f"[{data_str}] {r[B_AND_DESC]}")
                return "\n".join(partes)

            and_agg = (
                and_rows.groupby(B_ID)
                .apply(_concat_and, include_groups=False)
                .rename("andamentos_texto")
                .reset_index()
            )

    # Deduplica mantendo primeira ocorrência por Id
    df = df.drop_duplicates(subset=B_ID).copy()

    # Junta andamentos agregados
    if and_agg is not None and not and_agg.empty:
        df = df.merge(and_agg, on=B_ID, how="left")
    else:
        df["andamentos_texto"] = None

    return df.reset_index(drop=True)


def carregar_cp(path: str) -> pd.DataFrame:
    """Carrega o export de Conferir Protocolo do dia."""
    df = pd.read_excel(path, header=1)
    df[C_ID] = pd.to_numeric(df[C_ID], errors="coerce").astype("Int64")
    return df.copy()


# ─── CRUZAMENTO CP → PRAZO ───────────────────────────────────────────────────

def _row_para_dict(row: pd.Series, prazo_id: int | None = None) -> dict:
    """
    Converte uma linha de prazo em dict normalizado.
    Usa prazo_id explícito quando a linha vem de base_idx (onde Id é o índice).
    """
    def _get(col):
        try:
            return row[col]
        except (KeyError, TypeError):
            return None

    pid = prazo_id
    if pid is None:
        try:
            pid = int(row[B_ID])
        except (KeyError, TypeError, ValueError):
            pid = int(row.name) if row.name is not None else None

    return {
        B_ID:               pid,
        B_SUBTIPO:          _get(B_SUBTIPO),
        B_STATUS:           _get(B_STATUS),
        B_PREV:             _get(B_PREV),
        B_FATAL:            _get(B_FATAL),
        B_EXECUTOR:         _get(B_EXECUTOR),
        "andamentos_texto": _get("andamentos_texto"),
    }


def encontrar_prazo(cp_id: int, pasta: str, base_idx: pd.DataFrame,
                    prazos: pd.DataFrame) -> dict | None:
    """
    Estratégia 1: prazo com ID imediatamente anterior ao CP (ID-1/2/3) na mesma pasta.
    Estratégia 2: prazo ativo mais próximo por ID na mesma pasta.
    Estratégia 3: qualquer prazo (inclusive cancelado) mais próximo na pasta.
    Retorna dict normalizado ou None.
    """
    for delta in [1, 2, 3]:
        cand_id = cp_id - delta
        if cand_id in base_idx.index:
            cand = base_idx.loc[[cand_id]].reset_index().iloc[0]
            if cand[B_TIPO] == "Prazo" and cand[B_PASTA] == pasta:
                return _row_para_dict(cand)

    prazos_pasta = prazos[prazos[B_PASTA] == pasta]
    ativos = prazos_pasta[prazos_pasta[B_STATUS].isin(["Pendente", "Iniciado"])]
    if not ativos.empty:
        ativos = ativos.copy()
        ativos["_dist"] = (pd.to_numeric(ativos[B_ID], errors="coerce") - cp_id).abs()
        return _row_para_dict(ativos.sort_values("_dist").iloc[0])

    if not prazos_pasta.empty:
        prazos_pasta = prazos_pasta.copy()
        prazos_pasta["_dist"] = (pd.to_numeric(prazos_pasta[B_ID], errors="coerce") - cp_id).abs()
        return _row_para_dict(prazos_pasta.sort_values("_dist").iloc[0])

    return None


def cruzar(cp_df: pd.DataFrame, base: pd.DataFrame) -> pd.DataFrame:
    """Cruza cada CP com seu prazo e retorna DataFrame enriquecido."""
    base_idx = base.set_index(B_ID)
    prazos   = base[base[B_TIPO] == "Prazo"].copy()

    rows = []
    for _, cp in cp_df.iterrows():
        cp_id = int(cp[C_ID])
        pasta = str(cp[C_PASTA])
        prazo = encontrar_prazo(cp_id, pasta, base_idx, prazos)

        row = {
            "cp_id":          cp_id,
            "cp_desc":        cp[C_DESC],
            "cp_status":      cp[C_STATUS],
            "pasta":          pasta,
            "cnj":            cp[C_CNJ],
            "orgao":          cp[C_ORGAO],
            "vara":           cp[C_VARA],
            "cliente":        cp[C_CLIENTE],
            "advogado":       cp[C_ADV],
            "prazo_id":       int(prazo[B_ID])              if prazo is not None else None,
            "prazo_subtipo":  prazo[B_SUBTIPO]              if prazo is not None else None,
            "prazo_status":   prazo[B_STATUS]               if prazo is not None else None,
            "prazo_prev":     prazo[B_PREV]                 if prazo is not None else pd.NaT,
            "prazo_fatal":    prazo[B_FATAL]                if prazo is not None else pd.NaT,
            "prazo_executor": prazo[B_EXECUTOR]             if prazo is not None else None,
            "andamentos":     prazo.get("andamentos_texto") if prazo is not None else None,
        }
        rows.append(row)

    return pd.DataFrame(rows)


# ─── CATEGORIZAÇÃO ────────────────────────────────────────────────────────────

def categorizar(df: pd.DataFrame, hoje: date) -> pd.DataFrame:
    amanha = hoje + timedelta(days=1)

    def _cat(row):
        st = row["prazo_status"]
        if pd.isna(st):
            return "D", "SEM PRAZO ASSOCIADO"
        if st == "Cumprido":
            return "A", "Prazo cumprido — conferir nos autos"
        if st == "Cancelado":
            return "B", "Prazo cancelado — cancelar o CP"
        if st in ("Pendente", "Iniciado"):
            fatal = row["prazo_fatal"]
            if pd.isna(fatal):
                return "C", "Prazo pendente — fatal não informado"
            fd = pd.Timestamp(fatal).date()
            if fd <= hoje:
                return "E", "Fatal HOJE"
            if fd == amanha:
                return "D", "Fatal AMANHÃ"
            return "C", f"Prazo pendente — fatal {pd.Timestamp(fatal).strftime('%d/%m/%Y')}"
        return "C", f"Status inesperado: {st}"

    df[["cat", "cat_desc"]] = df.apply(_cat, axis=1, result_type="expand")
    return df


# ─── MAPA DE E-MAILS ─────────────────────────────────────────────────────────

def carregar_email_map(config: dict) -> dict:
    """
    Retorna {nome: {email, coordenador}} a partir do config.yaml.
    Campos nulos ou PREENCHER são normalizados para None.
    """
    def _limpar(v):
        return v if v and v != "PREENCHER" else None

    mapa = {}
    for adv in config.get("advogados", []):
        nome = adv.get("nome", "").strip()
        if nome:
            mapa[nome] = {
                "email":       _limpar(adv.get("email")),
                "coordenador": _limpar(adv.get("coordenador")),
            }
    return mapa


def resolver_email(nome: str, email_map: dict) -> str | None:
    """Busca o e-mail do advogado. Aceita correspondência parcial se única."""
    entry = email_map.get(nome)
    if entry:
        return entry.get("email")
    # Busca parcial (case-insensitive)
    matches = {k: v for k, v in email_map.items() if nome.lower() in k.lower()}
    if len(matches) == 1:
        return list(matches.values())[0].get("email")
    return None


def resolver_coordenador(nome: str, email_map: dict) -> str | None:
    """Busca o e-mail do coordenador de área do advogado."""
    entry = email_map.get(nome)
    if entry:
        return entry.get("coordenador")
    matches = {k: v for k, v in email_map.items() if nome.lower() in k.lower()}
    if len(matches) == 1:
        return list(matches.values())[0].get("coordenador")
    return None


# ─── LOG DIÁRIO ───────────────────────────────────────────────────────────────

def caminho_log(hoje: date, config_path: Path) -> Path:
    d = config_path.parent / HISTORICO_DIR
    d.mkdir(parents=True, exist_ok=True)
    return d / f"{hoje.isoformat()}.json"


def carregar_log(hoje: date, config_path: Path) -> dict:
    p = caminho_log(hoje, config_path)
    if p.exists():
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    return {"data": hoje.isoformat(), "emails": {}}


def salvar_log(log: dict, hoje: date, config_path: Path):
    p = caminho_log(hoje, config_path)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)


# ─── TEMPLATES DE E-MAIL ─────────────────────────────────────────────────────

def _safe(val, default="—"):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    try:
        if pd.isna(val):
            return default
    except (TypeError, ValueError):
        pass
    return str(val).strip() or default


def _fmt_data(ts) -> str:
    if pd.isna(ts):
        return "não informado"
    return pd.Timestamp(ts).strftime("%d/%m/%Y")


def _tabela_campos(row: pd.Series) -> str:
    return f"""
    <table style="border-collapse:collapse;font-family:Arial,sans-serif;
                  font-size:13px;width:100%;margin:14px 0;">
      <tr style="background:#F5F5F5;">
        <td style="padding:7px 12px;color:#888;width:160px;white-space:nowrap;">ID Legal One</td>
        <td style="padding:7px 12px;font-weight:bold;color:#3C3A3A;">{_safe(row['prazo_id'])}</td>
      </tr>
      <tr>
        <td style="padding:7px 12px;color:#888;">Processo (CNJ)</td>
        <td style="padding:7px 12px;color:#3C3A3A;font-family:monospace;">{_safe(row['cnj'])}</td>
      </tr>
      <tr style="background:#F5F5F5;">
        <td style="padding:7px 12px;color:#888;">Pasta</td>
        <td style="padding:7px 12px;color:#3C3A3A;">{_safe(row['pasta'])}</td>
      </tr>
      <tr>
        <td style="padding:7px 12px;color:#888;">Cliente</td>
        <td style="padding:7px 12px;color:#3C3A3A;">{_safe(row['cliente'])}</td>
      </tr>
      <tr style="background:#F5F5F5;">
        <td style="padding:7px 12px;color:#888;">Tipo / Subtipo</td>
        <td style="padding:7px 12px;color:#3C3A3A;">Prazo / {_safe(row['prazo_subtipo'])}</td>
      </tr>
      <tr>
        <td style="padding:7px 12px;color:#888;">Data prevista</td>
        <td style="padding:7px 12px;color:#3C3A3A;">{_fmt_data(row['prazo_prev'])}</td>
      </tr>
      <tr style="background:#FFF3F3;">
        <td style="padding:7px 12px;color:#888;font-weight:bold;">Prazo fatal</td>
        <td style="padding:7px 12px;font-weight:bold;color:#C0392B;">{_fmt_data(row['prazo_fatal'])}</td>
      </tr>
    </table>"""


def _rodape() -> str:
    return """
    <p style="font-size:11px;color:#888;margin-top:24px;
              border-top:1px solid #E8E8E8;padding-top:10px;">
      Mensagem automática gerada pelo Radar de Conferência de Protocolos.<br>
      Controladoria Jurídica — PPF Advocacia |
      <a href="mailto:legalops@ppf.adv.br" style="color:#C5A57E;">legalops@ppf.adv.br</a>
    </p>"""


def _wrapper(conteudo: str) -> str:
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#DFE3E4;font-family:Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#DFE3E4;padding:24px 0;">
<tr><td align="center">
<table width="620" cellpadding="0" cellspacing="0"
       style="background:white;border-radius:8px;overflow:hidden;
              box-shadow:0 2px 10px rgba(60,58,58,.12);">
  <tr><td style="background:#C0392B;height:5px;font-size:0;">&nbsp;</td></tr>
  <tr>
    <td style="background:#3C3A3A;padding:20px 28px;">
      <p style="margin:0;color:#F28D6E;font-size:11px;text-transform:uppercase;
                letter-spacing:1.5px;font-weight:bold;">PPF Advocacia — Radar de Protocolos</p>
    </td>
  </tr>
  <tr><td style="padding:24px 28px 20px;">{conteudo}{_rodape()}</td></tr>
</table>
</td></tr></table>
</body></html>"""


def html_email_D(row: pd.Series, primeiro_nome: str) -> str:
    fatal_str = _fmt_data(row["prazo_fatal"])
    corpo = f"""
    <p style="font-size:14px;color:#3C3A3A;margin:0 0 16px;">
      Bom dia, <strong>{primeiro_nome}</strong>,
    </p>
    <p style="font-size:13px;color:#3C3A3A;line-height:1.6;margin:0 0 16px;">
      O prazo abaixo está <strong>vencido</strong> e ainda consta como
      <strong>pendente</strong> no Legal One.
      Seu prazo fatal é amanhã, <strong>{fatal_str}</strong>.
    </p>
    {_tabela_campos(row)}
    <p style="font-size:13px;color:#3C3A3A;line-height:1.6;margin:16px 0 8px;">
      Pedimos que nos dê <strong>ciência desta mensagem</strong>, confirmando:
    </p>
    <ul style="font-size:13px;color:#3C3A3A;line-height:1.9;margin:0;padding-left:20px;">
      <li>Se o protocolo <strong>já foi realizado</strong> →
          informe e marque a tarefa no Legal One.</li>
      <li>Se <strong>ainda será realizado</strong> →
          confirme que está ciente do prazo fatal de amanhã.</li>
      <li>Se há algum <strong>impedimento</strong> →
          entre em contato com a Controladoria imediatamente.</li>
    </ul>"""
    return _wrapper(corpo)


def html_email_E(row: pd.Series, primeiro_nome: str) -> str:
    fatal_str = _fmt_data(row["prazo_fatal"])
    corpo = f"""
    <p style="font-size:14px;color:#3C3A3A;margin:0 0 16px;">
      Bom dia, <strong>{primeiro_nome}</strong>,
    </p>
    <div style="background:#FDF0F0;border-left:4px solid #C0392B;border-radius:4px;
                padding:12px 16px;margin-bottom:16px;">
      <p style="margin:0;font-size:13px;font-weight:bold;color:#C0392B;">
        ⚠️ O prazo abaixo está vencido e seu prazo fatal é
        <strong>HOJE, {fatal_str}</strong>.
      </p>
    </div>
    {_tabela_campos(row)}
    <p style="font-size:13px;color:#3C3A3A;line-height:1.6;margin:16px 0 8px;">
      Pedimos <strong>ciência imediata desta mensagem</strong>, confirmando:
    </p>
    <ul style="font-size:13px;color:#3C3A3A;line-height:1.9;margin:0;padding-left:20px;">
      <li>Se o protocolo <strong>já foi realizado</strong> →
          informe e marque a tarefa no Legal One.</li>
      <li>Se <strong>ainda será realizado hoje</strong> →
          informe até que horas.</li>
      <li>Se há qualquer <strong>impedimento</strong> →
          entre em contato com a Controladoria agora.</li>
    </ul>"""
    return _wrapper(corpo)


def html_email_E_recobranca(row: pd.Series, primeiro_nome: str,
                             hora_anterior: str) -> str:
    fatal_str = _fmt_data(row["prazo_fatal"])
    corpo = f"""
    <p style="font-size:14px;color:#3C3A3A;margin:0 0 16px;">
      Boa tarde, <strong>{primeiro_nome}</strong>,
    </p>
    <div style="background:#FDF0F0;border-left:4px solid #C0392B;border-radius:4px;
                padding:12px 16px;margin-bottom:16px;">
      <p style="margin:0;font-size:13px;font-weight:bold;color:#C0392B;">
        ⚠️ Às {hora_anterior} de hoje enviamos notificação sobre o prazo abaixo,
        que <strong>ainda consta como pendente</strong> no Legal One
        e <strong>ainda não recebemos sua ciência</strong>.
        Prazo fatal: <strong>HOJE, {fatal_str}</strong>.
      </p>
    </div>
    {_tabela_campos(row)}
    <p style="font-size:13px;color:#3C3A3A;line-height:1.6;margin:16px 0 0;">
      Pedimos confirmação urgente do protocolo ou do horário previsto para realização.
    </p>"""
    return _wrapper(corpo)


# ─── RELATÓRIO HTML DIÁRIO ────────────────────────────────────────────────────

_CAT_COR = {
    "A": ("#27AE60", "#E8F5E9", "✅ A — Prazo cumprido"),
    "B": ("#888888", "#F5F5F5", "🚫 B — Prazo cancelado"),
    "C": ("#E67E22", "#FEF9E7", "⚠️ C — Fatal não informado"),
    "D": ("#C5A57E", "#FDF6F0", "📅 D — Fatal amanhã"),
    "E": ("#C0392B", "#FDF0F0", "🔴 E — Fatal hoje"),
}


def html_relatorio(df: pd.DataFrame, ciclo: str, hoje: date,
                   emails_ja_enviados: set) -> str:
    hoje_str = hoje.strftime("%d/%m/%Y")
    ciclo_label = "Manhã" if ciclo == "manha" else "Tarde"

    # ── Painel Tribunal × Categoria ──────────────────────────────────────────
    tribunais_ordem = (
        df.groupby("orgao").size()
         .sort_values(ascending=False)
         .index.tolist()
    )
    matriz_linhas = ""
    for orgao in tribunais_ordem:
        orgao_str = str(orgao) if orgao and str(orgao).lower() not in ("nan", "none", "") else None
        if not orgao_str:
            continue
        sub = df[df["orgao"] == orgao]
        células = ""
        for cat in "ABCDE":
            n = len(sub[sub["cat"] == cat])
            cor_c = _CAT_COR[cat][0]
            células += (
                f'<td style="padding:5px 10px;text-align:center;font-size:12px;'
                f'font-weight:bold;color:{cor_c};">{n}</td>'
                if n else
                '<td style="padding:5px 10px;text-align:center;font-size:12px;color:#CCC;">–</td>'
            )
        matriz_linhas += f"""
        <tr style="border-bottom:1px solid #EEE;">
          <td style="padding:6px 12px;font-size:12px;font-weight:bold;
                     color:#3C3A3A;">{_safe(orgao_str)}</td>
          {células}
          <td style="padding:6px 12px;text-align:center;font-size:12px;
                     color:#888;">{len(sub)}</td>
        </tr>"""

    cab_cats = "".join(
        f'<th style="padding:6px 10px;font-size:11px;text-align:center;'
        f'color:{_CAT_COR[c][0]};">{c}</th>'
        for c in "ABCDE"
    )
    painel_matriz = f"""
    <div style="margin-bottom:20px;">
      <p style="font-size:11px;text-transform:uppercase;letter-spacing:1px;
                color:#888;font-weight:bold;margin:0 0 8px;">Por Tribunal</p>
      <table width="100%" cellspacing="0" cellpadding="0"
             style="border-collapse:collapse;border:1px solid #EEE;border-radius:4px;
                    overflow:hidden;">
        <thead>
          <tr style="background:#F5F5F5;">
            <th style="padding:6px 12px;font-size:11px;text-align:left;
                       color:#888;">Tribunal</th>
            {cab_cats}
            <th style="padding:6px 10px;font-size:11px;text-align:center;
                       color:#888;">Total</th>
          </tr>
        </thead>
        <tbody>{matriz_linhas}</tbody>
      </table>
    </div>"""

    # ── Seções por categoria, com sub-header de tribunal ─────────────────────
    secoes = ""
    for cat in ["A", "B", "C", "D", "E"]:
        grupo = df[df["cat"] == cat]
        if grupo.empty:
            continue
        cor, bg, titulo = _CAT_COR[cat]

        # Ordenar por tribunal → cp_id
        grupo = grupo.sort_values(["orgao", "cp_id"])

        linhas = ""
        orgao_atual = object()   # sentinela único
        linha_num = 0
        for _, row in grupo.iterrows():
            linha_num += 1
            orgao_row = row["orgao"]
            orgao_key = str(orgao_row) if not pd.isna(orgao_row) else "—"

            if orgao_key != orgao_atual:
                orgao_atual = orgao_key
                n_trib = len(grupo[grupo["orgao"].astype(str) == orgao_key])
                linhas += f"""
                <tr>
                  <td colspan="7"
                      style="padding:6px 10px 4px;background:#F9F9F9;
                             border-top:2px solid {cor};border-bottom:1px solid #EEE;">
                    <span style="font-size:11px;font-weight:bold;color:{cor};
                                 text-transform:uppercase;letter-spacing:.8px;">
                      {_safe(orgao_key)}&nbsp;
                    </span>
                    <span style="font-size:10px;color:#888;">({n_trib})</span>
                  </td>
                </tr>"""

            ja_cobrado = str(row["cp_id"]) in emails_ja_enviados
            badge_cob = (
                '<span style="background:#888;color:white;padding:1px 7px;'
                'border-radius:3px;font-size:10px;margin-left:6px;">já cobrado</span>'
                if ja_cobrado else ""
            )
            fatal_str = _fmt_data(row["prazo_fatal"])
            prev_str  = _fmt_data(row["prazo_prev"])
            linhas += f"""
            <tr style="border-bottom:{'0' if cat == 'B' and row.get('andamentos') else '1px solid #EEE'};">
              <td style="padding:8px 10px;font-size:12px;color:#888;
                         text-align:center;width:32px;">{linha_num}</td>
              <td style="padding:8px 10px;font-size:12px;color:#3C3A3A;">
                <strong>ID CP {row['cp_id']}</strong>
                {badge_cob}<br>
                <span style="color:#888;font-size:11px;">Prazo ID {_safe(row['prazo_id'])}</span>
              </td>
              <td style="padding:8px 10px;font-size:11px;color:#3C3A3A;
                         font-family:monospace;">{_safe(row['cnj'])}</td>
              <td style="padding:8px 10px;font-size:12px;color:#3C3A3A;">
                {_safe(row['cliente'])}<br>
                <span style="color:#888;font-size:11px;">{_safe(row['vara'])}</span>
              </td>
              <td style="padding:8px 10px;font-size:12px;color:#3C3A3A;">
                {_safe(row['prazo_subtipo'])}</td>
              <td style="padding:8px 10px;font-size:12px;color:#3C3A3A;">
                {_safe(row['prazo_executor'])}</td>
              <td style="padding:8px 10px;font-size:12px;text-align:center;">
                <span style="font-size:11px;color:#888;">Prev: {prev_str}</span><br>
                <strong style="color:{cor};">Fatal: {fatal_str}</strong>
              </td>
            </tr>"""

            # Para categoria B: exibir andamentos como sub-linha de justificativa
            if cat == "B":
                and_txt = row.get("andamentos")
                if and_txt and str(and_txt).lower() not in ("nan", "none", ""):
                    and_html = str(and_txt).replace("\n", "<br>")
                else:
                    and_html = '<em style="color:#AAA;">Nenhum andamento registrado</em>'
                linhas += f"""
                <tr style="border-bottom:1px solid #EEE;background:#FAFAFA;">
                  <td></td>
                  <td colspan="6" style="padding:4px 10px 10px;font-size:11px;
                                         color:#555;border-left:3px solid #DDD;">
                    <span style="font-size:10px;font-weight:bold;color:#888;
                                 text-transform:uppercase;letter-spacing:.5px;">
                      Justificativa (andamentos do prazo):
                    </span><br>
                    {and_html}
                  </td>
                </tr>"""

        secoes += f"""
        <h3 style="color:{cor};margin:28px 0 8px;font-size:14px;
                   border-left:4px solid {cor};padding-left:10px;">
          {titulo} ({len(grupo)})
        </h3>
        <table width="100%" cellspacing="0" cellpadding="0"
               style="border-collapse:collapse;background:{bg};border-radius:4px;">
          <thead><tr style="background:#3C3A3A;color:white;">
            <th style="padding:7px 10px;font-size:11px;width:32px;">#</th>
            <th style="padding:7px 10px;font-size:11px;text-align:left;">ID</th>
            <th style="padding:7px 10px;font-size:11px;text-align:left;">CNJ</th>
            <th style="padding:7px 10px;font-size:11px;text-align:left;">Cliente / Vara</th>
            <th style="padding:7px 10px;font-size:11px;text-align:left;">Subtipo prazo</th>
            <th style="padding:7px 10px;font-size:11px;text-align:left;">Executor</th>
            <th style="padding:7px 10px;font-size:11px;text-align:center;">Datas</th>
          </tr></thead>
          <tbody>{linhas}</tbody>
        </table>"""

    contagens = "  ".join(
        f'<span style="background:{_CAT_COR[c][0]};color:white;padding:3px 10px;'
        f'border-radius:4px;font-size:12px;font-weight:bold;margin-right:4px;">'
        f'{c}: {len(df[df["cat"]==c])}</span>'
        for c in "ABCDE"
    )

    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;background:#DFE3E4;font-family:Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0"
       style="background:#DFE3E4;padding:24px 0;">
<tr><td align="center">
<table width="900" cellpadding="0" cellspacing="0"
       style="background:white;border-radius:8px;overflow:hidden;
              box-shadow:0 2px 10px rgba(60,58,58,.12);">
  <tr><td style="background:#C5A57E;height:5px;font-size:0;">&nbsp;</td></tr>
  <tr>
    <td style="background:#3C3A3A;padding:20px 28px;">
      <p style="margin:0;color:#C5A57E;font-size:11px;text-transform:uppercase;
                letter-spacing:1.5px;font-weight:bold;">
        PPF Advocacia — Radar de Conferência de Protocolos</p>
      <h1 style="margin:6px 0 0;color:white;font-size:20px;">
        Relatório {ciclo_label} · {hoje_str}</h1>
      <p style="margin:6px 0 0;color:#DFE3E4;font-size:13px;">
        {len(df)} tarefa(s) de Conferir Protocolo processadas</p>
    </td>
  </tr>
  <tr>
    <td style="padding:18px 28px 4px;">
      <div style="margin-bottom:12px;">{contagens}</div>
      {painel_matriz}
    </td>
  </tr>
  <tr><td style="padding:0 28px 32px;">{secoes}</td></tr>
  <tr>
    <td style="background:#DFE3E4;padding:12px 28px;border-top:1px solid #C5A57E;">
      <p style="margin:0;font-size:11px;color:#3C3A3A;">
        Gerado automaticamente · {datetime.now().strftime("%d/%m/%Y %H:%M")} ·
        Dúvidas: <a href="mailto:legalops@ppf.adv.br"
                    style="color:#C5A57E;">legalops@ppf.adv.br</a>
      </p>
    </td>
  </tr>
</table>
</td></tr></table>
</body></html>"""


# ─── ENVIO ────────────────────────────────────────────────────────────────────

def enviar_email(smtp_cfg: dict, destinatario: str, assunto: str,
                 html_body: str, cc: list | None = None) -> bool:
    msg = MIMEMultipart("alternative")
    msg["Subject"] = assunto
    msg["From"]    = smtp_cfg["remetente"]
    msg["To"]      = destinatario
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg.attach(MIMEText(html_body, "html", "utf-8"))
    todos = [destinatario] + (cc or [])
    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as s:
            s.starttls()
            s.login(smtp_cfg["remetente"], smtp_cfg["senha_app"])
            s.sendmail(smtp_cfg["remetente"], todos, msg.as_string())
        return True
    except Exception as e:
        print(f"    ✗ Erro SMTP: {e}")
        return False


# ─── SELEÇÃO INTERATIVA DE DESTINATÁRIOS ─────────────────────────────────────

def selecionar_para_envio(candidatos: pd.DataFrame, cat: str,
                          emails_ja_enviados: set) -> list[int]:
    """
    Exibe lista numerada dos candidatos ao envio.
    Retorna lista de índices (posições na lista) selecionados.
    ENTER = todos. Digitar números separados por vírgula = só esses.
    Digitar 'x' antes do número = excluir (ex: 'x3,x7').
    """
    print(f"\n{'─'*60}")
    print(f"  CATEGORIA {cat} — {len(candidatos)} tarefa(s)")
    print(f"{'─'*60}")
    for i, (_, row) in enumerate(candidatos.iterrows(), 1):
        ja = " [JÁ COBRADO]" if str(row["cp_id"]) in emails_ja_enviados else ""
        exec_nome = _safe(row["prazo_executor"])
        fatal_str = _fmt_data(row["prazo_fatal"])
        print(f"  {i:>3}. CP {row['cp_id']} | {_safe(row['cnj'])} | "
              f"{exec_nome} | Fatal {fatal_str}{ja}")
    print(f"{'─'*60}")
    print("  ENTER = enviar para todos  |  ex: 1,3,5 = só esses  |  "
          "ex: x2,x4 = todos exceto esses")
    resp = input("  Seleção: ").strip()

    indices = list(range(len(candidatos)))
    if not resp:
        return indices

    if resp.startswith("x") or "x" in resp:
        excluir = set()
        for parte in resp.split(","):
            p = parte.strip().lstrip("x")
            if p.isdigit():
                excluir.add(int(p) - 1)
        return [i for i in indices if i not in excluir]

    selecionados = []
    for parte in resp.split(","):
        p = parte.strip()
        if p.isdigit():
            idx = int(p) - 1
            if 0 <= idx < len(candidatos):
                selecionados.append(idx)
    return selecionados if selecionados else indices


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def main(base_path: str, cp_path: str, config_path: str = "config.yaml",
         ciclo: str = "manha", dry_run: bool = False, lista: bool = False):

    hoje = date.today()

    # Configuração
    cfg_file = Path(config_path)
    if not cfg_file.exists():
        print(f"✗ config.yaml não encontrado em '{config_path}'")
        sys.exit(1)
    with open(cfg_file, "r", encoding="utf-8") as f:
        config = yaml.safe_load(f)

    smtp_cfg   = config["email"]
    email_map  = carregar_email_map(config)
    cc_global  = smtp_cfg.get("cc", []) or []
    data_corte = (config.get("filtro_base") or {}).get("data_corte")

    print(f"\n{'='*60}")
    print(f"  CONFERIR PROTOCOLO · {ciclo.upper()} · {hoje.strftime('%d/%m/%Y')}")
    print(f"{'='*60}")
    if data_corte:
        print(f"  Filtro: registros a partir de {data_corte}")
    print(f"\nCarregando base... ", end="", flush=True)
    base = carregar_base(base_path, data_corte=data_corte)
    print(f"{len(base):,} linhas (deduplicadas, pós-filtro)")

    print(f"Carregando CPs...  ", end="", flush=True)
    cp_df = carregar_cp(cp_path)
    print(f"{len(cp_df)} tarefa(s)")

    print("Cruzando CP → Prazo... ", end="", flush=True)
    df = cruzar(cp_df, base)
    df = categorizar(df, hoje)
    print("ok\n")

    # Log do dia
    log = carregar_log(hoje, cfg_file)
    emails_ja_enviados = set(log.get("emails", {}).keys())

    # Relatório HTML
    slug_ciclo = ciclo
    html_rel = html_relatorio(df, ciclo, hoje, emails_ja_enviados)
    out_rel   = Path(f"relatorio_{slug_ciclo}_{hoje.isoformat()}.html")
    out_rel.write_text(html_rel, encoding="utf-8")
    print(f"Relatório gerado: {out_rel}")

    # Resumo
    for cat in "ABCDE":
        n = len(df[df["cat"] == cat])
        desc = {"A": "Cumprido", "B": "Cancelado", "C": "Sem fatal",
                "D": "Fatal amanhã", "E": "Fatal hoje"}[cat]
        if n:
            print(f"  {cat}: {n:>3}  ({desc})")

    if lista or dry_run:
        if dry_run:
            print("\n[DRY-RUN] Nenhum e-mail será enviado.\n")
        return

    # ── Disparo de e-mails (D e E) ──────────────────────────────────────────
    cats_disparo = {
        "manha": ["D", "E"],
        "tarde":  ["E"],        # tarde: só E (recobrança); D já foi cobrado manhã
    }
    hora_agora = datetime.now().strftime("%H:%M")

    for cat in cats_disparo.get(ciclo, []):
        candidatos = df[df["cat"] == cat].reset_index(drop=True)

        if cat == "E" and ciclo == "tarde":
            # Tarde: só os E que não responderam (não foram marcados como OK)
            # e que JÁ foram cobrados de manhã (para ser recobrança)
            candidatos = candidatos[
                candidatos["cp_id"].astype(str).isin(emails_ja_enviados)
            ].reset_index(drop=True)

        if candidatos.empty:
            print(f"\n  Categoria {cat}: nenhum candidato para disparo.")
            continue

        indices = selecionar_para_envio(candidatos, cat, emails_ja_enviados)
        selecionados = candidatos.iloc[indices]

        print(f"\n  Disparando {len(selecionados)} e-mail(s) — categoria {cat}:")
        for _, row in selecionados.iterrows():
            exec_nome  = _safe(row["prazo_executor"])
            email_dest = resolver_email(exec_nome, email_map)

            if not email_dest:
                print(f"    ⚠ CP {row['cp_id']} — e-mail não encontrado "
                      f"para '{exec_nome}' (preencher config.yaml)")
                continue

            primeiro_nome = exec_nome.split()[0]

            # Montar CC: global + coordenador da área (sem duplicatas)
            coord_email = resolver_coordenador(exec_nome, email_map)
            cc_disparo  = list(cc_global)
            if coord_email and coord_email not in cc_disparo:
                cc_disparo.append(coord_email)

            # Montar e-mail conforme categoria e ciclo
            if cat == "D":
                assunto = (f"[Radar CP] Prazo vencido – fatal amanhã | "
                           f"{_safe(row['prazo_subtipo'])} | {_safe(row['cliente'])}")
                html    = html_email_D(row, primeiro_nome)
            elif cat == "E" and ciclo == "manha":
                assunto = (f"[PRAZO FATAL HOJE] "
                           f"{_safe(row['prazo_subtipo'])} | {_safe(row['cliente'])}")
                html    = html_email_E(row, primeiro_nome)
            else:  # E tarde = recobrança
                hora_ant = log["emails"].get(str(row["cp_id"]), {}).get(
                    "hora", "manhã")
                assunto  = (f"[RECOBRANÇA – Fatal hoje] "
                            f"{_safe(row['prazo_subtipo'])} | {_safe(row['cliente'])}")
                html     = html_email_E_recobranca(row, primeiro_nome, hora_ant)

            ok = enviar_email(smtp_cfg, email_dest, assunto, html, cc_disparo or None)
            status = "✓ Enviado" if ok else "✗ Falha"
            print(f"    {status}  CP {row['cp_id']} → {email_dest}")

            # Registrar no log
            cp_id_str = str(row["cp_id"])
            if ok:
                if cp_id_str not in log["emails"]:
                    log["emails"][cp_id_str] = {}
                log["emails"][cp_id_str].update({
                    "hora":        hora_agora,
                    "ciclo":       ciclo,
                    "categoria":   cat,
                    "destinatario": email_dest,
                    "assunto":     assunto,
                })

    salvar_log(log, hoje, cfg_file)
    print(f"\nLog salvo: {caminho_log(hoje, cfg_file)}")
    print("\nConcluído.")


# ─── ENTRY POINT ────── ENTRY POINT ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    args  = [a for a in sys.argv[1:] if not a.startswith("--")]
    flags = {a.lstrip("--").split("=")[0]: a.split("=")[1] if "=" in a else True
             for a in sys.argv[1:] if a.startswith("--")}

    if len(args) < 2:
        print(__doc__)
        sys.exit(0)

    main(
        base_path   = args[0],
        cp_path     = args[1],
        config_path = args[2] if len(args) > 2 else "config.yaml",
        ciclo       = flags.get("ciclo", "manha"),
        dry_run     = "dry-run" in flags,
        lista       = "lista" in flags,
    )
