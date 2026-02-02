"""
Gerador de Orçamento Mensal - Imobiliária R.M (VERSÃO MELHORADA)
- Calcula aluguel mensal orçado conforme regras
- Mostra contrato (R$ 2000) parcelado em até 5x
- Gera:
  1) CSV (12 meses) -> ideal para Excel/sistema
  2) HTML interativo (cliente final) -> layout bonito, cards, botão copiar WhatsApp
  3) Mensagem WhatsApp (preview)

Regras:
- Apartamento: R$ 700 (1 quarto); 2 quartos +200; garagem +300; desconto 5% se NÃO tem crianças
- Casa: R$ 900 (1 quarto); 2 quartos +250; garagem +300
- Estudio: R$ 1200; vagas: 2 vagas +250; vagas extras +60 cada
- Contrato: R$ 2000 dividido em 1..5 parcelas
"""

from dataclasses import dataclass
import csv
from datetime import datetime

# -----------------------------
# Regras do desafio (R.M)
# -----------------------------
BASE_APTO_1Q = 700.00
BASE_CASA_1Q = 900.00
BASE_ESTUDIO = 1200.00

ACRESC_APTO_2Q = 200.00
ACRESC_CASA_2Q = 250.00

GARAGEM_APTO_CASA = 300.00  # vaga (apto/casa)

ESTUDIO_2_VAGAS = 250.00    # pacote 2 vagas
ESTUDIO_VAGA_EXTRA = 60.00  # por vaga extra (além das 2)

DESCONTO_APTO_SEM_CRIANCAS = 0.05

CONTRATO_TOTAL = 2000.00
CONTRATO_MAX_PARCELAS = 5

TIPOS_VALIDOS = {"apartamento", "casa", "estudio"}


# -----------------------------
# Helpers
# -----------------------------
def brl(v: float) -> str:
    """Formata float para pt-BR: 1234.5 -> '1.234,50'."""
    s = f"{v:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def input_bool(pergunta: str) -> bool:
    """Lê s/n do usuário."""
    while True:
        resp = input(pergunta + " (s/n): ").strip().lower()
        if resp in ("s", "sim"):
            return True
        if resp in ("n", "nao", "não"):
            return False
        print("Resposta inválida. Digite s ou n.")


# -----------------------------
# Cálculos
# -----------------------------
def calcular_aluguel(tipo: str, quartos: int, tem_criancas: bool, garagem: bool, vagas_estudio: int) -> float:
    tipo = tipo.lower().strip()

    if tipo not in TIPOS_VALIDOS:
        raise ValueError("Tipo inválido. Use: apartamento, casa ou estudio.")

    # Apartamento
    if tipo == "apartamento":
        aluguel = BASE_APTO_1Q

        if quartos == 2:
            aluguel += ACRESC_APTO_2Q
        elif quartos != 1:
            raise ValueError("Apartamento: quartos deve ser 1 ou 2.")

        if garagem:
            aluguel += GARAGEM_APTO_CASA

        if not tem_criancas:
            aluguel *= (1 - DESCONTO_APTO_SEM_CRIANCAS)

        return round(aluguel, 2)

    # Casa
    if tipo == "casa":
        aluguel = BASE_CASA_1Q

        if quartos == 2:
            aluguel += ACRESC_CASA_2Q
        elif quartos != 1:
            raise ValueError("Casa: quartos deve ser 1 ou 2.")

        if garagem:
            aluguel += GARAGEM_APTO_CASA

        return round(aluguel, 2)

    # Estudio
    aluguel = BASE_ESTUDIO

    if vagas_estudio < 0:
        raise ValueError("Estudio: vagas não pode ser negativo.")
    if vagas_estudio == 0:
        return round(aluguel, 2)
    if vagas_estudio == 1:
        raise ValueError("Estudio: vagas deve ser 0 ou >= 2 (pacote mínimo é 2 vagas).")

    aluguel += ESTUDIO_2_VAGAS
    vagas_extras = vagas_estudio - 2
    if vagas_extras > 0:
        aluguel += vagas_extras * ESTUDIO_VAGA_EXTRA

    return round(aluguel, 2)


def calcular_parcela_contrato(parcelas_contrato: int) -> float:
    if not (1 <= parcelas_contrato <= CONTRATO_MAX_PARCELAS):
        raise ValueError("Parcelas do contrato deve ser de 1 a 5.")
    return round(CONTRATO_TOTAL / parcelas_contrato, 2)


# -----------------------------
# WhatsApp
# -----------------------------
def montar_mensagem_whatsapp(
    tipo: str,
    quartos: int,
    tem_criancas: bool,
    garagem: bool,
    vagas_estudio: int,
    aluguel_mensal: float,
    contrato_total: float,
    parcelas_contrato: int,
    parcela_contrato: float,
) -> str:
    tipo_fmt = tipo.capitalize()

    if tipo.lower() in ("apartamento", "casa"):
        detalhes = f"{quartos} quarto(s)"
        if garagem:
            detalhes += " + garagem"
    else:
        detalhes = "sem vagas" if vagas_estudio == 0 else f"{vagas_estudio} vaga(s)"

    criancas_txt = "Sim" if tem_criancas else "Não"

    linhas = [
        "🏠 *ORÇAMENTO DE LOCAÇÃO – IMOBILIÁRIA R.M*",
        "",
        f"• *Imóvel:* {tipo_fmt}",
        f"• *Detalhes:* {detalhes}",
        f"• *Possui crianças:* {criancas_txt}",
        "",
        f"💰 *Aluguel mensal:* R$ {brl(aluguel_mensal)}",
        f"🧾 *Contrato:* R$ {brl(contrato_total)} em {parcelas_contrato}x de R$ {brl(parcela_contrato)}",
        "",
        "📌 *Observação:* Valores sujeitos à confirmação e disponibilidade do imóvel.",
    ]
    return "\n".join(linhas)


# -----------------------------
# CSV (limpo e útil)
# -----------------------------
def gerar_csv_12_meses(
    caminho: str,
    aluguel_mensal: float,
    parcela_contrato: float,
    parcelas_contrato: int,
) -> None:
    """
    Gera CSV apenas com a tabela 12 meses.
    - Valores numéricos (melhor para Excel somar)
    - E também colunas formatadas 'R$ ...' (para leitura humana)
    """
    with open(caminho, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";", quoting=csv.QUOTE_MINIMAL)

        writer.writerow([
            "mes",
            "aluguel_mensal_num",
            "contrato_parcela_num",
            "total_mes_num",
            "aluguel_mensal",
            "contrato_parcela",
            "total_mes",
        ])

        for mes in range(1, 13):
            contrato_no_mes = parcela_contrato if mes <= parcelas_contrato else 0.0
            total_mes = round(aluguel_mensal + contrato_no_mes, 2)

            writer.writerow([
                mes,
                aluguel_mensal,
                contrato_no_mes,
                total_mes,
                f"R$ {brl(aluguel_mensal)}",
                f"R$ {brl(contrato_no_mes)}",
                f"R$ {brl(total_mes)}",
            ])


# -----------------------------
# HTML (cliente final / layout interativo)
# -----------------------------
def gerar_html_orcamento_interativo(
    caminho_html: str,
    tipo: str,
    quartos: int,
    tem_criancas: bool,
    garagem: bool,
    vagas_estudio: int,
    aluguel_mensal: float,
    contrato_total: float,
    parcelas_contrato: int,
    parcela_contrato: float,
) -> None:
    tipo_fmt = tipo.capitalize()
    data_geracao = datetime.now().strftime("%d/%m/%Y %H:%M")

    if tipo.lower() in ("apartamento", "casa"):
        detalhes = f"{quartos} quarto(s) • Garagem: {'Sim' if garagem else 'Não'}"
    else:
        detalhes = f"Vagas: {vagas_estudio}" if vagas_estudio > 0 else "Vagas: nenhuma"

    criancas_txt = "Sim" if tem_criancas else "Não"

    # Tabela 12 meses
    rows = []
    for mes in range(1, 13):
        contrato_no_mes = parcela_contrato if mes <= parcelas_contrato else 0.0
        total_mes = round(aluguel_mensal + contrato_no_mes, 2)
        status = "com contrato" if contrato_no_mes > 0 else "somente aluguel"
        rows.append(f"""
        <tr>
          <td>{mes}</td>
          <td>R$ {brl(aluguel_mensal)}</td>
          <td>R$ {brl(contrato_no_mes)}</td>
          <td><b>R$ {brl(total_mes)}</b></td>
          <td><span class="tag">{status}</span></td>
        </tr>
        """)

    tabela = "\n".join(rows)

    msg_whats = montar_mensagem_whatsapp(
        tipo, quartos, tem_criancas, garagem, vagas_estudio,
        aluguel_mensal, contrato_total, parcelas_contrato, parcela_contrato
    )

    # Escapa para textarea HTML
    msg_whats_html = (
        msg_whats.replace("&", "&amp;")
                 .replace("<", "&lt;")
                 .replace(">", "&gt;")
    )

    html = f"""<!doctype html>
<html lang="pt-br">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>Orçamento de Locação – R.M</title>
  <style>
    body {{
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      background: #0b1220;
      color: #e8eefc;
      padding: 16px;
    }}
    .wrap {{ max-width: 980px; margin: 0 auto; }}
    .row {{ display:flex; gap:12px; flex-wrap:wrap; }}
    .card {{
      background: #111a2e;
      border: 1px solid rgba(255,255,255,.08);
      border-radius: 16px;
      padding: 16px;
      flex: 1 1 320px;
    }}
    h1 {{ margin:0 0 8px; font-size: 18px; }}
    .muted {{ color: #aab6d6; font-size: 13px; }}
    .pill {{
      display:inline-block;
      margin-top: 10px;
      padding: 6px 10px;
      border: 1px solid rgba(255,255,255,.10);
      border-radius: 999px;
      font-size: 13px;
      color: #c8d2ee;
    }}
    .grid {{
      display:grid;
      gap: 10px;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      margin-top: 12px;
    }}
    .box {{
      background: rgba(0,0,0,.18);
      border: 1px solid rgba(255,255,255,.08);
      border-radius: 14px;
      padding: 12px;
    }}
    .box .label {{ color:#aab6d6; font-size: 12px; }}
    .box .num {{ font-size: 18px; font-weight: 800; margin-top: 3px; }}
    .actions {{ display:flex; gap:10px; flex-wrap:wrap; margin-top: 10px; }}
    button {{
      cursor:pointer;
      border-radius: 12px;
      border: 1px solid rgba(255,255,255,.10);
      background: rgba(0,0,0,.25);
      color: #e8eefc;
      padding: 10px 12px;
      font-weight: 700;
    }}
    button:hover {{ background: rgba(255,255,255,.06); }}
    textarea {{
      width: 100%;
      min-height: 170px;
      margin-top: 10px;
      background: rgba(0,0,0,.25);
      color: #e8eefc;
      border: 1px solid rgba(255,255,255,.10);
      border-radius: 14px;
      padding: 12px;
      resize: vertical;
      font-size: 13px;
      line-height: 1.35;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      margin-top: 12px;
      border: 1px solid rgba(255,255,255,.08);
      border-radius: 14px;
      overflow: hidden;
    }}
    th, td {{
      padding: 10px;
      border-bottom: 1px solid rgba(255,255,255,.08);
      text-align: left;
      font-size: 13px;
    }}
    th {{
      color: #aab6d6;
      background: rgba(0,0,0,.18);
      font-weight: 700;
    }}
    tr:hover td {{ background: rgba(255,255,255,.04); }}
    .tag {{
      display:inline-block;
      padding: 5px 9px;
      border-radius: 999px;
      border: 1px solid rgba(255,255,255,.10);
      color: #ffd166;
      font-size: 12px;
    }}
    .footer {{ margin-top: 10px; color:#aab6d6; font-size: 12px; }}
  </style>
</head>
<body>
  <div class="wrap">
    <div class="row">
      <div class="card">
        <h1>🏠 Orçamento de Locação – Imobiliária R.M</h1>
        <div class="muted">Gerado em {data_geracao}</div>

        <div class="pill">
          Imóvel: <b>{tipo_fmt}</b> • {detalhes} • Crianças: <b>{criancas_txt}</b>
        </div>

        <div class="grid">
          <div class="box">
            <div class="label">Aluguel mensal</div>
            <div class="num">R$ {brl(aluguel_mensal)}</div>
          </div>
          <div class="box">
            <div class="label">Contrato (total)</div>
            <div class="num">R$ {brl(contrato_total)}</div>
          </div>
          <div class="box">
            <div class="label">Parcelas do contrato</div>
            <div class="num">{parcelas_contrato}x</div>
          </div>
          <div class="box">
            <div class="label">Parcela do contrato</div>
            <div class="num">R$ {brl(parcela_contrato)}</div>
          </div>
        </div>

        <div class="footer">📌 Valores sujeitos à confirmação e disponibilidade do imóvel.</div>
      </div>

      <div class="card">
        <h1>📲 Mensagem pronta para WhatsApp</h1>
        <div class="actions">
          <button onclick="copyMsg()">Copiar mensagem</button>
          <button onclick="document.getElementById('parcelas').scrollIntoView({{behavior:'smooth'}})">Ver parcelas</button>
        </div>
        <textarea id="wmsg" readonly>{msg_whats_html}</textarea>
        <div class="footer">Clique em “Copiar mensagem” e cole no WhatsApp.</div>
      </div>
    </div>

    <div class="card" id="parcelas" style="margin-top:12px;">
      <h1>📅 Parcelas (12 meses)</h1>
      <div class="muted">Nos primeiros {parcelas_contrato} mês(es), o total inclui a parcela do contrato.</div>
      <table>
        <thead>
          <tr>
            <th>Mês</th>
            <th>Aluguel</th>
            <th>Contrato</th>
            <th>Total do mês</th>
            <th>Status</th>
          </tr>
        </thead>
        <tbody>
          {tabela}
        </tbody>
      </table>
    </div>
  </div>

  <script>
    function copyMsg() {{
      const el = document.getElementById('wmsg');
      el.select();
      el.setSelectionRange(0, 999999);
      document.execCommand('copy');
      alert('Mensagem copiada! Agora é só colar no WhatsApp 🙂');
    }}
  </script>
</body>
</html>"""

    with open(caminho_html, "w", encoding="utf-8") as f:
        f.write(html)


# -----------------------------
# App (CLI)
# -----------------------------
@dataclass
class Orcamento:
    tipo: str
    quartos: int
    tem_criancas: bool
    garagem: bool
    vagas_estudio: int
    parcelas_contrato: int
    aluguel_mensal: float
    contrato_total: float
    parcela_contrato: float


def main():
    print("=== Gerador de Orçamento Mensal - Imobiliária R.M ===\n")

    # Tipo
    while True:
        tipo = input("Tipo do imóvel (apartamento/casa/estudio): ").strip().lower()
        if tipo in TIPOS_VALIDOS:
            break
        print("Tipo inválido. Tente novamente.\n")

    # Quartos / Vagas
    quartos = 1
    vagas_estudio = 0
    garagem = False

    if tipo in ("apartamento", "casa"):
        while True:
            try:
                quartos = int(input("Quantidade de quartos (1 ou 2): ").strip())
                if quartos in (1, 2):
                    break
                print("Informe 1 ou 2.\n")
            except ValueError:
                print("Digite um número válido.\n")
    else:
        while True:
            try:
                vagas_estudio = int(input("Qtd de vagas estacionamento (0 ou >=2): ").strip())
                if vagas_estudio == 0 or vagas_estudio >= 2:
                    break
                print("No estudio: informe 0 ou 2 ou mais (pacote mínimo é 2 vagas).\n")
            except ValueError:
                print("Digite um número válido.\n")

    # Crianças
    tem_criancas = input_bool("Possui crianças?")

    # Garagem (apto/casa)
    if tipo in ("apartamento", "casa"):
        garagem = input_bool("Deseja incluir vaga de garagem? (+ R$ 300,00)")

    # Parcelas do contrato
    while True:
        try:
            parcelas_contrato = int(input("Parcelas do contrato (1 a 5): ").strip())
            if 1 <= parcelas_contrato <= 5:
                break
            print("Informe um número de 1 a 5.\n")
        except ValueError:
            print("Digite um número válido.\n")

    # Cálculos
    try:
        aluguel = calcular_aluguel(tipo, quartos, tem_criancas, garagem, vagas_estudio)
        parcela_contrato = calcular_parcela_contrato(parcelas_contrato)
    except ValueError as e:
        print(f"\nErro: {e}")
        return

    orc = Orcamento(
        tipo=tipo,
        quartos=quartos,
        tem_criancas=tem_criancas,
        garagem=garagem,
        vagas_estudio=vagas_estudio,
        parcelas_contrato=parcelas_contrato,
        aluguel_mensal=aluguel,
        contrato_total=CONTRATO_TOTAL,
        parcela_contrato=parcela_contrato,
    )

    # Saída no terminal
    print("\n=== Resultado do Orçamento ===")
    print(f"Tipo: {orc.tipo}")
    if orc.tipo in ("apartamento", "casa"):
        print(f"Quartos: {orc.quartos}")
        print(f"Garagem: {'Sim' if orc.garagem else 'Não'}")
    else:
        print(f"Vagas (estudio): {orc.vagas_estudio}")
    print(f"Crianças: {'Sim' if orc.tem_criancas else 'Não'}")

    print(f"\nAluguel mensal orçado: R$ {brl(orc.aluguel_mensal)}")
    print(f"Contrato: R$ {brl(orc.contrato_total)} em {orc.parcelas_contrato}x de R$ {brl(orc.parcela_contrato)}")

    # Mensagem WhatsApp (preview)
    msg = montar_mensagem_whatsapp(
        orc.tipo, orc.quartos, orc.tem_criancas, orc.garagem, orc.vagas_estudio,
        orc.aluguel_mensal, orc.contrato_total, orc.parcelas_contrato, orc.parcela_contrato
    )
    print("\n=== Mensagem WhatsApp (copiar/colar) ===")
    print(msg)

    # Arquivos
    gerar = input_bool("\nDeseja gerar os arquivos (CSV + HTML interativo)?")
    if gerar:
        base = input("Nome base (ex: orcamento_cliente): ").strip() or "orcamento_cliente"

        nome_csv = f"{base}.csv"
        nome_html = f"{base}.html"

        gerar_csv_12_meses(nome_csv, orc.aluguel_mensal, orc.parcela_contrato, orc.parcelas_contrato)
        gerar_html_orcamento_interativo(
            nome_html,
            tipo=orc.tipo,
            quartos=orc.quartos,
            tem_criancas=orc.tem_criancas,
            garagem=orc.garagem,
            vagas_estudio=orc.vagas_estudio,
            aluguel_mensal=orc.aluguel_mensal,
            contrato_total=orc.contrato_total,
            parcelas_contrato=orc.parcelas_contrato,
            parcela_contrato=orc.parcela_contrato,
        )
        import os
        os.startfile(nome_html)


        print(f"\n✅ CSV gerado: {nome_csv}")
        print(f"✅ HTML (cliente final) gerado: {nome_html}")
        print("👉 Envie o .html para o cliente (ele abre no celular/PC e fica bem mais claro).")

    print("\nFim.")


if __name__ == "__main__":
    main()
