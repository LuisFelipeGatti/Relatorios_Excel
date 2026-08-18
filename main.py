import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.backends.backend_pdf as pdf_backend
from pathlib import Path
import glob


PASTA_DADOS  = Path("dados")
PASTA_OUTPUT = Path("output")
PASTA_OUTPUT.mkdir(exist_ok=True)

arquivos = glob.glob(str(PASTA_DADOS / "*.xlsx"))

if not arquivos:
    print("⚠️  Nenhum arquivo .xlsx encontrado na pasta 'dados/'")
    exit()

all_dfs = []

for caminho in arquivos:
    print(f"📄 Lendo: {caminho}")
    xl = pd.ExcelFile(caminho)

    for sheet in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet, header=0)
        df.columns = ["Status", "Pasta", "Pasta_Cliente", "UF", "Acao", "Autor", "Processo"]
        df["Dia"]     = sheet
        df["Arquivo"] = Path(caminho).stem
        all_dfs.append(df)

combined = pd.concat(all_dfs, ignore_index=True)
combined["Status"] = combined["Status"].fillna("SEM STATUS").str.strip()
combined["UF"]     = combined["UF"].fillna("N/A").astype(str).str.strip()
combined = combined.dropna(subset=["Pasta"])

print(f"\n✅ Total de processos carregados: {len(combined)}\n")


# 1. Status: agrupa os com menos de 5 ocorrências em "OUTROS"
#    (evita poluição visual quando há muitos status diferentes)
status_counts_raw = combined["Status"].value_counts()
status_counts = status_counts_raw[status_counts_raw >= 5].copy()
outros = status_counts_raw[status_counts_raw < 5].sum()
if outros > 0:
    status_counts["OUTROS"] = outros
status_counts = status_counts.sort_values()  # crescente → leitura mais fácil no barh

uf_counts = combined["UF"].value_counts().head(15)

dia_counts = combined["Dia"].value_counts().sort_index()

top_status     = status_counts_raw.head(8).index.tolist()
status_por_dia = pd.crosstab(combined["Dia"], combined["Status"])
status_por_dia_top = status_por_dia[
    [c for c in top_status if c in status_por_dia.columns]
]
cores = ["#2196F3", "#4CAF50", "#FF9800", "#E91E63",
         "#9C27B0", "#00BCD4", "#FF5722", "#607D8B"]

with pdf_backend.PdfPages(PASTA_OUTPUT / "relatorio_abril.pdf") as pdf:

    # ── Gráfico 1: Status — barra HORIZONTAL, sem sobreposição de texto ──
    fig, ax = plt.subplots(figsize=(10, 7))
    bars = ax.barh(status_counts.index, status_counts.values,
                   color="#2196F3", edgecolor="white")
    for bar, val in zip(bars, status_counts.values):
        ax.text(bar.get_width() + 1, bar.get_y() + bar.get_height() / 2,
                str(val), va="center", fontsize=9, fontweight="bold")
    ax.set_title("Processos por Status — Abril", fontsize=14, fontweight="bold", pad=15)
    ax.set_xlabel("Quantidade")
    ax.set_xlim(0, status_counts.max() * 1.15)
    ax.tick_params(axis="y", labelsize=10)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    pdf.savefig(fig)
    plt.close()
    print("✔ Gráfico 1: Status dos processos")

    # ── Gráfico 2: Processos por UF ──
    fig, ax = plt.subplots(figsize=(10, 6))
    bars = ax.barh(uf_counts.index[::-1], uf_counts.values[::-1],
                   color="#4CAF50", edgecolor="white")
    for bar, val in zip(bars, uf_counts.values[::-1]):
        ax.text(bar.get_width() + 0.3, bar.get_y() + bar.get_height() / 2,
                str(val), va="center", fontsize=9)
    ax.set_title("Processos por Estado (UF) — Top 15", fontsize=14, fontweight="bold", pad=15)
    ax.set_xlabel("Quantidade")
    ax.set_xlim(0, uf_counts.max() * 1.15)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    pdf.savefig(fig)
    plt.close()
    print("✔ Gráfico 2: Processos por UF")

    # ── Gráfico 3: Volume por dia ──
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.plot(dia_counts.index, dia_counts.values,
            marker="o", color="#FF9800", linewidth=2, markersize=8)
    ax.fill_between(dia_counts.index, dia_counts.values, alpha=0.15, color="#FF9800")
    for x, y in zip(dia_counts.index, dia_counts.values):
        ax.text(x, y + 0.5, str(y), ha="center", fontsize=9, fontweight="bold")
    ax.set_title("Volume de Processos por Dia — Abril", fontsize=14, fontweight="bold", pad=15)
    ax.set_xlabel("Dia")
    ax.set_ylabel("Quantidade")
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    pdf.savefig(fig)
    plt.close()
    print("✔ Gráfico 3: Processos por dia")

    # ── Gráfico 4: Composição de status por dia (top 8 status) ──
    fig, ax = plt.subplots(figsize=(14, 6))
    status_por_dia_top.plot(kind="bar", stacked=True, ax=ax,
                            color=cores[:len(status_por_dia_top.columns)],
                            edgecolor="white")
    ax.set_title("Composição de Status por Dia — Abril (Top 8 Status)",
                 fontsize=14, fontweight="bold", pad=15)
    ax.set_xlabel("Dia")
    ax.set_ylabel("Quantidade")
    ax.tick_params(axis="x", rotation=0)
    ax.legend(title="Status", bbox_to_anchor=(1.01, 1), loc="upper left", fontsize=8)
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    pdf.savefig(fig)
    plt.close()
    print("✔ Gráfico 4: Composição por dia")


resumo_path = PASTA_OUTPUT / "resumo_abril.xlsx"
with pd.ExcelWriter(resumo_path, engine="xlsxwriter") as writer:
    combined.to_excel(writer, sheet_name="Todos os Processos", index=False)
    status_counts_raw.reset_index().to_excel(writer, sheet_name="Por Status", index=False)
    uf_counts.reset_index().to_excel(writer, sheet_name="Por UF", index=False)
    dia_counts.reset_index().to_excel(writer, sheet_name="Por Dia", index=False)

print(f"\n📊 Relatório PDF salvo em: output/relatorio_abril.pdf")
print(f"📋 Resumo Excel salvo em:  output/resumo_abril.xlsx")



