import base64
import io
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, Input, Output, State, dcc, html, dash_table, no_update
import dash_bootstrap_components as dbc
from fpdf import FPDF
from unidecode import unidecode

PRIMARY_COLOR = "#1d3557"
BACKGROUND_COLOR = "#f7f9fc"
TEXT_COLOR = "#222"

app = Dash(
    __name__,
    external_stylesheets=[
        dbc.themes.FLATLY,
        "https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.css",
    ],
    suppress_callback_exceptions=True,
)
app.title = "Midrah Helpdesk Analytics"
server = app.server


def normalize_text(value: Optional[str]) -> str:
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    return unidecode(str(value).strip().lower())


COLUMN_ALIASES: Dict[str, List[str]] = {
    "ticket_id": ["ticket", "id", "numero", "nº", "#"],
    "data_abertura": [
        "data abertura",
        "abertura",
        "aberto em",
        "created",
        "data_criacao",
        "created at",
    ],
    "data_conclusao": [
        "data conclusao",
        "data fechamento",
        "fechado em",
        "encerrado em",
        "data encerramento",
        "data final",
        "concluido em",
    ],
    "responsavel": [
        "responsavel",
        "responsável",
        "responsavel atendimento",
        "responsavel pelo atendimento",
        "analista",
        "owner",
        "executivo",
    ],
    "solicitante": ["solicitante", "cliente", "requisitante", "solicitador"],
    "status": ["status", "situacao", "situação", "stage"],
    "motivo": ["motivo", "categoria", "motivo principal", "tipo"],
    "causa_raiz": [
        "causa raiz",
        "raiz",
        "tipo causa raiz",
        "causa",
        "root cause",
    ],
    "ferramenta": [
        "ferramenta",
        "sistema",
        "ferramenta/sistema",
        "plataforma",
        "aplicacao",
    ],
    "tempo_atendimento": [
        "tempo atendimento",
        "tma",
        "tempo medio atendimento",
        "tempo de atendimento (h)",
        "tempo_de_atendimento",
        "duracao atendimento",
    ],
    "tempo_espera": [
        "tempo aguardando",
        "tempo espera",
        "tempo aguardando (h)",
        "tempo_aguardando",
        "tempo em espera",
    ],
    "equipe": ["equipe", "team", "squad"],
    "time_senior": ["time senior", "time sênior", "time sr", "time senioridade"],
    "resumo_conclusao": [
        "resumo conclusao",
        "resumo atendimento",
        "descricao conclusao",
        "conclusao",
        "detalhes conclusao",
    ],
}

EXEC_COLUMN_ALIASES: Dict[str, List[str]] = {
    "responsavel": ["responsavel", "executivo", "colaborador", "analista"],
    "equipe": ["equipe", "team", "squad"],
    "time_senior": ["time senior", "time sênior", "time sr"],
}


WEEKDAY_LABELS = {
    0: "Segunda",
    1: "Terça",
    2: "Quarta",
    3: "Quinta",
    4: "Sexta",
    5: "Sábado",
    6: "Domingo",
}


STATUS_MAP = {
    "concluido": "Concluído",
    "concluído": "Concluído",
    "encerrado": "Concluído",
    "finalizado": "Concluído",
    "resolvido": "Concluído",
    "em andamento": "Em andamento",
    "andamento": "Em andamento",
    "aberto": "Em andamento",
    "em tratamento": "Em andamento",
    "pendente": "Em andamento",
    "cancelado": "Cancelado",
    "cancelada": "Cancelado",
    "cancel": "Cancelado",
}


CARD_CONFIG = [
    {
        "id": "card-total",
        "title": "Tickets no período",
        "icon": "bi-collection",
        "color": "#1d3557",
    },
    {
        "id": "card-tma",
        "title": "Tempo médio de atendimento",
        "icon": "bi-stopwatch",
        "color": "#457b9d",
    },
    {
        "id": "card-tempo-aguardando",
        "title": "Tempo médio aguardando",
        "icon": "bi-hourglass-split",
        "color": "#1d3557",
    },
    {
        "id": "card-concluidos",
        "title": "Tickets concluídos",
        "icon": "bi-check-circle",
        "color": "#2a9d8f",
    },
]


# --------- Helpers ---------

def standardize_columns(df: pd.DataFrame, aliases: Dict[str, List[str]]) -> pd.DataFrame:
    renamed = {}
    df_columns = {normalize_text(col): col for col in df.columns}
    for canonical, options in aliases.items():
        for opt in options + [canonical]:
            normalized_opt = normalize_text(opt)
            if normalized_opt in df_columns:
                renamed[df_columns[normalized_opt]] = canonical
                break
    df = df.rename(columns=renamed)
    return df


def load_excel(contents: str) -> Tuple[pd.DataFrame, Optional[pd.DataFrame]]:
    content_type, content_string = contents.split(",")
    decoded = base64.b64decode(content_string)
    excel_io = io.BytesIO(decoded)
    xls = pd.ExcelFile(excel_io)
    ticket_df = None
    exec_df = None
    for sheet_name in xls.sheet_names:
        if normalize_text(sheet_name) == "executivos":
            exec_df = xls.parse(sheet_name)
        elif ticket_df is None:
            ticket_df = xls.parse(sheet_name)
    if ticket_df is None:
        raise ValueError("Não foi possível localizar a planilha de tickets.")
    ticket_df = standardize_columns(ticket_df, COLUMN_ALIASES)
    if exec_df is not None:
        exec_df = standardize_columns(exec_df, EXEC_COLUMN_ALIASES)
    return ticket_df, exec_df


def parse_durations(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if "tempo_atendimento" not in df.columns or df["tempo_atendimento"].isna().all():
        if "data_abertura" in df.columns and "data_conclusao" in df.columns:
            delta = df["data_conclusao"] - df["data_abertura"]
            df["tempo_atendimento"] = delta.dt.total_seconds() / 3600
    else:
        df["tempo_atendimento"] = pd.to_numeric(df["tempo_atendimento"], errors="coerce")

    if "tempo_espera" in df.columns:
        df["tempo_espera"] = pd.to_numeric(df["tempo_espera"], errors="coerce")
    else:
        df["tempo_espera"] = np.nan

    return df


def enrich_with_executives(tickets: pd.DataFrame, executives: Optional[pd.DataFrame]) -> pd.DataFrame:
    df = tickets.copy()
    df["responsavel_norm"] = df.get("responsavel", "").apply(normalize_text)

    if executives is not None and not executives.empty:
        exec_df = executives.copy()
        if "responsavel" not in exec_df.columns:
            raise ValueError("A aba Executivos deve conter ao menos o nome do responsável.")
        exec_df["responsavel_norm"] = exec_df["responsavel"].apply(normalize_text)
        cols_to_use = [col for col in ["responsavel_norm", "equipe", "time_senior"] if col in exec_df.columns]
        exec_df = exec_df[cols_to_use]
        df = df.merge(exec_df, on="responsavel_norm", how="left", suffixes=("", "_exec"))
        if "equipe" in df.columns and "equipe_exec" in df.columns:
            df["equipe"] = df["equipe"].fillna(df["equipe_exec"])
        elif "equipe_exec" in df.columns:
            df.rename(columns={"equipe_exec": "equipe"}, inplace=True)
        if "time_senior" in df.columns and "time_senior_exec" in df.columns:
            df["time_senior"] = df["time_senior"].fillna(df["time_senior_exec"])
        elif "time_senior_exec" in df.columns:
            df.rename(columns={"time_senior_exec": "time_senior"}, inplace=True)
    return df


def categorize_status(status: Optional[str]) -> str:
    if not status or (isinstance(status, float) and np.isnan(status)):
        return "Não informado"
    normalized = normalize_text(status)
    for key, value in STATUS_MAP.items():
        if key in normalized:
            return value
    return str(status).strip().title()


def prepare_dataset(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    if "ticket_id" not in df.columns:
        df.insert(0, "ticket_id", np.arange(1, len(df) + 1))
    if "data_abertura" in df.columns:
        df["data_abertura"] = pd.to_datetime(df["data_abertura"], errors="coerce")
    if "data_conclusao" in df.columns:
        df["data_conclusao"] = pd.to_datetime(df["data_conclusao"], errors="coerce")

    df = parse_durations(df)

    df["status_categoria"] = df.get("status").apply(categorize_status) if "status" in df.columns else "Não informado"
    df["equipe"] = df.get("equipe", "Não informado").fillna("Não informado")
    df["time_senior"] = df.get("time_senior", "Não informado").fillna("Não informado")
    df["responsavel"] = df.get("responsavel", "Não informado").fillna("Não informado")
    df["solicitante"] = df.get("solicitante", "Não informado").fillna("Não informado")
    df["motivo"] = df.get("motivo", "Não informado").fillna("Não informado")
    df["causa_raiz"] = df.get("causa_raiz", "Não informado").fillna("Não informado")
    df["ferramenta"] = df.get("ferramenta", "Não informado").fillna("Não informado")
    df["resumo_conclusao"] = df.get("resumo_conclusao", "").fillna("")

    if "data_abertura" in df.columns:
        df["dia_semana"] = df["data_abertura"].dt.dayofweek.map(WEEKDAY_LABELS)
        df["hora_abertura"] = df["data_abertura"].dt.hour
    else:
        df["dia_semana"] = "Não informado"
        df["hora_abertura"] = np.nan

    return df


def dataframe_to_json(df: pd.DataFrame) -> Dict:
    return df.to_dict("records")


def dataframe_from_json(data: List[Dict]) -> pd.DataFrame:
    return pd.DataFrame(data)


def apply_filters(
    df: pd.DataFrame,
    start_date: Optional[str],
    end_date: Optional[str],
    equipes: Optional[List[str]],
    responsaveis: Optional[List[str]],
    status: Optional[List[str]],
    causas: Optional[List[str]],
) -> pd.DataFrame:
    filtered = df.copy()
    if start_date and "data_abertura" in filtered.columns:
        filtered = filtered[filtered["data_abertura"] >= pd.to_datetime(start_date)]
    if end_date and "data_abertura" in filtered.columns:
        filtered = filtered[filtered["data_abertura"] <= pd.to_datetime(end_date)]

    if equipes:
        filtered = filtered[filtered["equipe"].isin(equipes)]
    if responsaveis:
        filtered = filtered[filtered["responsavel"].isin(responsaveis)]
    if status:
        filtered = filtered[filtered["status_categoria"].isin(status)]
    if causas:
        filtered = filtered[filtered["causa_raiz"].isin(causas)]
    return filtered


def format_duration(hours: float) -> str:
    if hours is None or np.isnan(hours):
        return "0h"
    total_minutes = int(round(hours * 60))
    h, m = divmod(total_minutes, 60)
    return f"{h}h {m:02d}m"


def format_list_for_text(items: List[Tuple[str, int]]) -> str:
    return "; ".join([f"{name}: {value}" for name, value in items]) if items else "Sem dados"


def compute_previous_period(
    df: pd.DataFrame,
    start_date: Optional[str],
    end_date: Optional[str],
    equipes: Optional[List[str]],
    responsaveis: Optional[List[str]],
    status: Optional[List[str]],
    causas: Optional[List[str]],
) -> Tuple[int, int]:
    if not start_date or not end_date:
        return len(df), np.nan
    start = pd.to_datetime(start_date)
    end = pd.to_datetime(end_date)
    period_days = (end - start).days + 1
    if period_days <= 0:
        return len(df), np.nan
    previous_end = start - pd.Timedelta(days=1)
    previous_start = previous_end - pd.Timedelta(days=period_days - 1)
    current_df = apply_filters(df, start_date, end_date, equipes, responsaveis, status, causas)
    previous_df = apply_filters(
        df,
        previous_start.strftime("%Y-%m-%d"),
        previous_end.strftime("%Y-%m-%d"),
        equipes,
        responsaveis,
        status,
        causas,
    )
    return len(previous_df), len(current_df)


def build_hierarchy_table(df: pd.DataFrame) -> List[Dict[str, str]]:
    records: List[Dict[str, str]] = []
    grouped = df.groupby(["time_senior", "equipe", "solicitante"], dropna=False).size().reset_index(name="tickets")
    for time_senior in grouped["time_senior"].unique():
        time_df = grouped[grouped["time_senior"] == time_senior]
        records.append({"Nivel": "Time Sênior", "Hierarquia": time_senior, "Tickets": int(time_df["tickets"].sum())})
        for equipe in time_df["equipe"].unique():
            equipe_df = time_df[time_df["equipe"] == equipe]
            records.append(
                {
                    "Nivel": "Equipe",
                    "Hierarquia": f"   ↳ {equipe}",
                    "Tickets": int(equipe_df["tickets"].sum()),
                }
            )
            for _, row in equipe_df.iterrows():
                records.append(
                    {
                        "Nivel": "Solicitante",
                        "Hierarquia": f"      • {row['solicitante']}",
                        "Tickets": int(row["tickets"]),
                    }
                )
    return records


def summarize_conclusoes(df: pd.DataFrame) -> List[str]:
    conclusoes = (
        df["resumo_conclusao"].dropna().astype(str).str.strip().replace("", np.nan).dropna()
    )
    if conclusoes.empty:
        return ["Sem registros de conclusões."]
    counts = conclusoes.value_counts().head(10)
    return [f"{texto} ({quantidade})" for texto, quantidade in counts.items()]


def compute_insights(filtered: pd.DataFrame, concluidos_df: pd.DataFrame) -> Tuple[List[str], pd.Series, pd.Series]:
    insights: List[str] = []
    top_exec = pd.Series(dtype=float)
    top_equipe = pd.Series(dtype=float)
    if not concluidos_df.empty:
        top_exec = concluidos_df.groupby("responsavel")["tempo_atendimento"].mean().sort_values().head(3)
        top_equipe = concluidos_df.groupby("equipe")["tempo_atendimento"].mean().sort_values().head(3)
        if not top_exec.empty:
            insights.append(
                f"{top_exec.index[0]} possui o menor TMA ({format_duration(top_exec.iloc[0])})."
            )
    if not filtered.empty:
        motivo_counts = filtered["motivo"].value_counts()
        causa_counts = filtered["causa_raiz"].value_counts()
        ferramenta_counts = filtered["ferramenta"].value_counts()
        if not motivo_counts.empty:
            insights.append(
                f"Motivo mais recorrente: {motivo_counts.index[0]} ({motivo_counts.iloc[0]} tickets)."
            )
        if not causa_counts.empty:
            insights.append(
                f"Causa raiz mais recorrente: {causa_counts.index[0]} ({causa_counts.iloc[0]} tickets)."
            )
        if not ferramenta_counts.empty:
            insights.append(
                f"Ferramenta com mais tickets: {ferramenta_counts.index[0]} ({ferramenta_counts.iloc[0]})."
            )
    return insights, top_exec, top_equipe


def to_pdf_text(text: str) -> str:
    return text.encode("latin-1", "replace").decode("latin-1")


def generate_pdf_report(
    filtered_df: pd.DataFrame,
    resumo: Dict[str, str],
    insights: List[str],
) -> bytes:
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(29, 53, 87)
    pdf.cell(0, 10, to_pdf_text("Relatório Helpdesk Midrah"), ln=1)

    pdf.set_font("Helvetica", size=12)
    pdf.set_text_color(0, 0, 0)
    for key, value in resumo.items():
        pdf.multi_cell(0, 8, to_pdf_text(f"{key}: {value}"))

    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, to_pdf_text("Principais Insights"), ln=1)
    pdf.set_font("Helvetica", size=11)
    if insights:
        for insight in insights:
            pdf.multi_cell(0, 7, to_pdf_text(f"- {insight}"))
    else:
        pdf.multi_cell(0, 7, to_pdf_text("- Sem insights disponíveis."))

    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, to_pdf_text("Top motivos"), ln=1)
    pdf.set_font("Helvetica", size=11)
    top_motivos = filtered_df["motivo"].value_counts().head(10)
    for motivo, qtd in top_motivos.items():
        pdf.multi_cell(0, 7, to_pdf_text(f"- {motivo}: {qtd}"))

    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, to_pdf_text("Top causas raiz"), ln=1)
    pdf.set_font("Helvetica", size=11)
    top_causas = filtered_df["causa_raiz"].value_counts().head(10)
    for causa, qtd in top_causas.items():
        pdf.multi_cell(0, 7, to_pdf_text(f"- {causa}: {qtd}"))

    return pdf.output(dest="S").encode("latin-1")


def generate_excel_report(filtered_df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        filtered_df.to_excel(writer, sheet_name="Tickets_filtrados", index=False)
        resumo_status = filtered_df["status_categoria"].value_counts().rename_axis("Status").reset_index(name="Quantidade")
        resumo_status.to_excel(writer, sheet_name="Resumo", index=False)
        motivo_causa = (
            filtered_df.pivot_table(index="motivo", columns="causa_raiz", values="ticket_id", aggfunc="count", fill_value=0)
        )
        motivo_causa.to_excel(writer, sheet_name="Motivo_Causa")
    output.seek(0)
    return output.read()


# --------- Layout ---------

def build_card(card_id: str, title: str, icon: str, color: str) -> dbc.Card:
    return dbc.Card(
        [
            dbc.CardBody(
                [
                    html.Div([
                        html.I(className=f"bi {icon} card-icon", style={"color": color}),
                        html.Div(
                            [
                                html.H6(title, className="card-title text-muted"),
                                html.H4("-", id=card_id, className="card-value"),
                            ]
                        ),
                    ], className="d-flex align-items-center gap-3"),
                ]
            )
        ],
        className="metric-card",
    )


def build_layout() -> html.Div:
    upload_section = dbc.Container(
        [
            html.Div(
                [
                    html.H2("Dashboard Helpdesk Midrah", className="text-center mb-4"),
                    html.P(
                        "Faça o upload da planilha de tickets com a aba Executivos para começar a análise.",
                        className="lead text-center",
                    ),
                    dcc.Upload(
                        id="upload-data",
                        children=html.Div([
                            html.I(className="bi bi-cloud-arrow-up-fill me-2"),
                            "Anexar arquivo Excel",
                        ]),
                        className="upload-box",
                        multiple=False,
                    ),
                ],
                className="upload-container",
            ),
            dcc.Store(id="tickets-store"),
        ],
        fluid=True,
        className="py-5",
    )

    filters_section = dbc.Container(
        [
            dbc.Row(
                [
                    dbc.Col(
                        dcc.DatePickerRange(
                            id="date-range",
                            display_format="DD/MM/YYYY",
                            className="date-picker",
                        ),
                        md=3,
                    ),
                    dbc.Col(
                        dcc.Dropdown(id="filter-equipe", placeholder="Selecionar equipe", multi=True),
                        md=2,
                    ),
                    dbc.Col(
                        dcc.Dropdown(id="filter-responsavel", placeholder="Selecionar responsável", multi=True),
                        md=3,
                    ),
                    dbc.Col(
                        dcc.Dropdown(
                            id="filter-status",
                            placeholder="Selecionar status",
                            multi=True,
                        ),
                        md=2,
                    ),
                    dbc.Col(
                        dcc.Dropdown(
                            id="filter-causa",
                            placeholder="Selecionar causa raiz",
                            multi=True,
                        ),
                        md=2,
                    ),
                ],
                className="gy-2",
            ),
        ],
        fluid=True,
        id="filters-container",
        className="d-none",
    )

    cards_section = dbc.Container(
        dbc.Row(
            [
                dbc.Col(build_card(**config), md=3, sm=6, xs=12) for config in CARD_CONFIG
            ],
            className="gy-4",
        ),
        fluid=True,
        className="py-4 d-none",
        id="metrics-container",
    )

    graphs_section = dbc.Container(
        [
            dbc.Row(
                [
                    dbc.Col(dcc.Graph(id="fig-responsavel", config={"displayModeBar": False}), md=6),
                    dbc.Col(dcc.Graph(id="fig-status", config={"displayModeBar": False}), md=6),
                ],
                className="gy-4",
            ),
            dbc.Row(
                [
                    dbc.Col(dcc.Graph(id="fig-motivo", config={"displayModeBar": False}), md=6),
                    dbc.Col(dcc.Graph(id="fig-ferramenta", config={"displayModeBar": False}), md=6),
                ],
                className="gy-4",
            ),
            dbc.Row(
                [
                    dbc.Col(dcc.Graph(id="fig-heatmap", config={"displayModeBar": False}), md=6),
                    dbc.Col(dcc.Graph(id="fig-tma-equipe", config={"displayModeBar": False}), md=6),
                ],
                className="gy-4",
            ),
        ],
        fluid=True,
        className="py-4 d-none",
        id="graphs-container",
    )

    tables_section = dbc.Container(
        [
            dbc.Row(
                [
                    dbc.Col(
                        dash_table.DataTable(
                            id="table-hierarquia",
                            columns=[
                                {"name": "Nível", "id": "Nivel"},
                                {"name": "Hierarquia", "id": "Hierarquia"},
                                {"name": "Tickets", "id": "Tickets"},
                            ],
                            data=[],
                            style_table={"overflowX": "auto"},
                            style_cell={"textAlign": "left", "whiteSpace": "normal"},
                            style_header={"backgroundColor": PRIMARY_COLOR, "color": "white"},
                        ),
                        md=6,
                    ),
                    dbc.Col(
                        dash_table.DataTable(
                            id="table-motivo-causa",
                            data=[],
                            style_table={"overflowX": "auto"},
                            style_cell={"textAlign": "left", "whiteSpace": "normal"},
                            style_header={"backgroundColor": PRIMARY_COLOR, "color": "white"},
                        ),
                        md=6,
                    ),
                ],
                className="gy-4",
            ),
        ],
        fluid=True,
        className="py-4 d-none",
        id="tables-container",
    )

    insights_section = dbc.Container(
        [
            dbc.Row(
                [
                    dbc.Col(
                        html.Div(
                            [
                                html.H5("Maior causa raiz", className="section-title"),
                                html.P("-", id="text-maior-causa", className="lead"),
                                html.H5("Top motivos", className="section-title mt-4"),
                                html.Ul(id="list-top-motivos", className="insight-list"),
                                html.H5("Top causas raiz", className="section-title mt-4"),
                                html.Ul(id="list-top-causas", className="insight-list"),
                                html.H5("Executivos e equipes mais eficientes", className="section-title mt-4"),
                                html.Ul(id="list-eficiencia", className="insight-list"),
                                html.H5("Tendência de volume", className="section-title mt-4"),
                                html.P("-", id="text-tendencia"),
                            ]
                        ),
                        md=4,
                    ),
                    dbc.Col(
                        html.Div(
                            [
                                html.H5("Resumo das conclusões", className="section-title"),
                                html.Ul(id="list-conclusoes", className="insight-list"),
                                html.H5("Resumo para WhatsApp", className="section-title mt-4"),
                                dcc.Textarea(id="whatsapp-text", className="whatsapp-box", readOnly=True),
                                html.Div(
                                    [
                                        html.Button("Copiar", id="btn-copy", className="btn btn-outline-primary me-2"),
                                        dcc.Clipboard(target_id="whatsapp-text", title="Copiar para a área de transferência", style={"display": "inline-block"}),
                                    ]
                                ),
                                html.Div(
                                    [
                                        html.Button("Exportar PDF", id="btn-export-pdf", className="btn btn-primary me-2"),
                                        dcc.Download(id="download-pdf"),
                                        html.Button("Exportar Excel", id="btn-export-excel", className="btn btn-secondary me-2"),
                                        dcc.Download(id="download-excel"),
                                    ],
                                    className="mt-3",
                                ),
                            ]
                        ),
                        md=4,
                    ),
                    dbc.Col(
                        html.Div(
                            [
                                html.H5("Principais insights", className="section-title"),
                                html.Ul(id="list-insights", className="insight-list"),
                            ]
                        ),
                        md=4,
                    ),
                ],
                className="gy-4",
            ),
        ],
        fluid=True,
        className="py-4 d-none",
        id="insights-container",
    )

    layout = html.Div(
        [
            upload_section,
            filters_section,
            cards_section,
            graphs_section,
            tables_section,
            insights_section,
        ],
        className="page-layout",
    )
    return layout


app.layout = build_layout()


# --------- Callbacks ---------


@app.callback(
    Output("tickets-store", "data"),
    Output("filters-container", "className"),
    Output("metrics-container", "className"),
    Output("graphs-container", "className"),
    Output("tables-container", "className"),
    Output("insights-container", "className"),
    Input("upload-data", "contents"),
    prevent_initial_call=True,
)
def handle_upload(contents):
    if contents is None:
        return [no_update] * 6
    try:
        tickets_raw, exec_df = load_excel(contents)
        tickets_enriched = enrich_with_executives(tickets_raw, exec_df)
        prepared = prepare_dataset(tickets_enriched)
        return (
            dataframe_to_json(prepared),
            "py-3",
            "py-4",
            "py-4",
            "py-4",
            "py-4",
        )
    except Exception as exc:  # pragma: no cover - user feedback path
        print(exc)
        return [no_update] * 6


@app.callback(
    Output("date-range", "min_date_allowed"),
    Output("date-range", "max_date_allowed"),
    Output("date-range", "start_date"),
    Output("date-range", "end_date"),
    Output("filter-equipe", "options"),
    Output("filter-responsavel", "options"),
    Output("filter-status", "options"),
    Output("filter-causa", "options"),
    Input("tickets-store", "data"),
)
def populate_filters(data):
    if not data:
        return [no_update] * 8
    df = dataframe_from_json(data)
    min_date = df["data_abertura"].min()
    max_date = df["data_abertura"].max()
    min_date_str = min_date.strftime("%Y-%m-%d") if pd.notna(min_date) else None
    max_date_str = max_date.strftime("%Y-%m-%d") if pd.notna(max_date) else None
    teams = sorted(df["equipe"].dropna().unique())
    responsaveis = sorted(df["responsavel"].dropna().unique())
    status = sorted(df["status_categoria"].dropna().unique())
    causas = sorted(df["causa_raiz"].dropna().unique())
    return (
        min_date_str,
        max_date_str,
        min_date_str,
        max_date_str,
        [{"label": team, "value": team} for team in teams],
        [{"label": resp, "value": resp} for resp in responsaveis],
        [{"label": stat, "value": stat} for stat in status],
        [{"label": causa, "value": causa} for causa in causas],
    )


@app.callback(
    Output("card-total", "children"),
    Output("card-tma", "children"),
    Output("card-tempo-aguardando", "children"),
    Output("card-concluidos", "children"),
    Output("fig-responsavel", "figure"),
    Output("fig-status", "figure"),
    Output("fig-motivo", "figure"),
    Output("table-hierarquia", "data"),
    Output("table-motivo-causa", "data"),
    Output("table-motivo-causa", "columns"),
    Output("fig-ferramenta", "figure"),
    Output("text-maior-causa", "children"),
    Output("list-conclusoes", "children"),
    Output("list-top-motivos", "children"),
    Output("list-top-causas", "children"),
    Output("list-eficiencia", "children"),
    Output("fig-heatmap", "figure"),
    Output("fig-tma-equipe", "figure"),
    Output("list-insights", "children"),
    Output("text-tendencia", "children"),
    Output("whatsapp-text", "value"),
    Input("tickets-store", "data"),
    Input("date-range", "start_date"),
    Input("date-range", "end_date"),
    Input("filter-equipe", "value"),
    Input("filter-responsavel", "value"),
    Input("filter-status", "value"),
    Input("filter-causa", "value"),
)
def update_dashboard(data, start_date, end_date, equipes, responsaveis, status, causas):
    if not data:
        empty_fig = go.Figure()
        empty_fig.update_layout(template="plotly_white", annotations=[{"text": "Aguardando dados", "xref": "paper", "yref": "paper", "showarrow": False}])
        return (
            "-",
            "-",
            "-",
            "-",
            empty_fig,
            empty_fig,
            empty_fig,
            [],
            [],
            [],
            empty_fig,
            "-",
            [],
            [],
            [],
            [],
            empty_fig,
            empty_fig,
            [],
            "-",
            "",
        )

    if isinstance(equipes, str):
        equipes = [equipes]
    if isinstance(responsaveis, str):
        responsaveis = [responsaveis]
    if isinstance(status, str):
        status = [status]
    if isinstance(causas, str):
        causas = [causas]

    df = dataframe_from_json(data)
    filtered = apply_filters(df, start_date, end_date, equipes, responsaveis, status, causas)

    total_tickets = len(filtered)
    concluidos_df = filtered[filtered["status_categoria"] == "Concluído"]
    tma = concluidos_df["tempo_atendimento"].mean() if not concluidos_df.empty else np.nan
    tempo_espera = concluidos_df["tempo_espera"].mean() if not concluidos_df.empty else np.nan
    total_concluidos = len(concluidos_df)

    card_total = html.Span(f"{total_tickets:,}".replace(",", "."))
    card_tma = html.Span(format_duration(tma))
    card_espera = html.Span(format_duration(tempo_espera))
    card_concluidos = html.Span(f"{total_concluidos:,}".replace(",", "."))

    # Gráficos
    if not filtered.empty:
        fig_responsavel = px.bar(
            filtered.groupby("responsavel").size().reset_index(name="tickets"),
            x="tickets",
            y="responsavel",
            orientation="h",
            color="tickets",
            color_continuous_scale="Blues",
            labels={"tickets": "Tickets", "responsavel": "Responsável"},
        )
        fig_responsavel.update_layout(template="plotly_white", height=400, coloraxis_showscale=False)

        fig_status = px.pie(
            filtered,
            names="status_categoria",
            hole=0.4,
            color_discrete_sequence=px.colors.sequential.Blues,
        )
        fig_status.update_layout(template="plotly_white", legend_title="Status")

        fig_motivo = px.bar(
            filtered.groupby("motivo").size().reset_index(name="tickets").sort_values("tickets", ascending=False),
            x="motivo",
            y="tickets",
            labels={"motivo": "Motivo", "tickets": "Tickets"},
            color="tickets",
            color_continuous_scale="Blues",
        )
        fig_motivo.update_layout(template="plotly_white", xaxis_title="Motivo", yaxis_title="Tickets", coloraxis_showscale=False)

        fig_ferramenta = px.bar(
            filtered.groupby("ferramenta").size().reset_index(name="tickets").sort_values("tickets", ascending=False),
            x="ferramenta",
            y="tickets",
            labels={"ferramenta": "Ferramenta/Sistema", "tickets": "Tickets"},
            color="tickets",
            color_continuous_scale="Blues",
        )
        fig_ferramenta.update_layout(template="plotly_white", xaxis_title="Ferramenta/Sistema", yaxis_title="Tickets", coloraxis_showscale=False)
    else:
        empty_fig = go.Figure()
        empty_fig.update_layout(template="plotly_white", annotations=[{"text": "Sem dados", "xref": "paper", "yref": "paper", "showarrow": False}])
        fig_responsavel = fig_status = fig_motivo = fig_ferramenta = empty_fig

    if not filtered.empty:
        pivot = (
            filtered.pivot_table(index="motivo", columns="causa_raiz", values="ticket_id", aggfunc="count", fill_value=0)
        )
        pivot = pivot.sort_index(axis=0).sort_index(axis=1)
        table_motivo_causa_data = pivot.reset_index().to_dict("records")
        table_motivo_causa_columns = [
            {"name": col, "id": col} for col in pivot.reset_index().columns
        ]
    else:
        table_motivo_causa_data = []
        table_motivo_causa_columns = []

    hierarquia_data = build_hierarchy_table(filtered) if not filtered.empty else []

    maior_causa = filtered["causa_raiz"].value_counts().idxmax() if not filtered.empty else "-"

    conclusoes = summarize_conclusoes(filtered)
    conclusoes_list = [html.Li(item) for item in conclusoes]

    top_motivos = filtered["motivo"].value_counts().head(3)
    list_top_motivos = [html.Li(f"{motivo}: {qtd}") for motivo, qtd in top_motivos.items()]

    top_causas = filtered["causa_raiz"].value_counts().head(3)
    list_top_causas = [html.Li(f"{causa}: {qtd}") for causa, qtd in top_causas.items()]

    insights, top_exec, top_equipe = compute_insights(filtered, concluidos_df)

    eficiencia_itens: List[html.Li] = []
    if not concluidos_df.empty and (not top_exec.empty or not top_equipe.empty):
        if not top_exec.empty:
            eficiencia_itens.append(html.Li("Executivos com menor TMA:"))
            eficiencia_itens.extend(
                html.Li(f"{resp}: {format_duration(valor)}") for resp, valor in top_exec.items()
            )
        if not top_equipe.empty:
            eficiencia_itens.append(html.Li("Equipes com menor TMA:"))
            eficiencia_itens.extend(
                html.Li(f"{team}: {format_duration(valor)}") for team, valor in top_equipe.items()
            )
    else:
        eficiencia_itens.append(html.Li("Sem dados de tickets concluídos."))

    if not filtered.empty and filtered["dia_semana"].notna().any():
        heatmap_data = filtered.copy()
        heatmap_data["hora_abertura"] = heatmap_data["hora_abertura"].fillna(0)
        heatmap_pivot = heatmap_data.pivot_table(
            index="dia_semana",
            columns="hora_abertura",
            values="ticket_id",
            aggfunc="count",
            fill_value=0,
        )
        heatmap_pivot = heatmap_pivot.reindex([WEEKDAY_LABELS[i] for i in range(7) if WEEKDAY_LABELS[i] in heatmap_pivot.index], fill_value=0)
        fig_heatmap = px.imshow(
            heatmap_pivot,
            color_continuous_scale="Blues",
            aspect="auto",
            labels={"color": "Tickets"},
        )
        fig_heatmap.update_layout(template="plotly_white", xaxis_title="Hora", yaxis_title="Dia da semana")
    else:
        fig_heatmap = go.Figure()
        fig_heatmap.update_layout(template="plotly_white", annotations=[{"text": "Sem dados suficientes", "xref": "paper", "yref": "paper", "showarrow": False}])

    if not concluidos_df.empty:
        tma_por_equipe = (
            concluidos_df.groupby(["time_senior", "equipe"])["tempo_atendimento"].mean().reset_index()
        )
        fig_tma = px.bar(
            tma_por_equipe,
            x="tempo_atendimento",
            y="equipe",
            color="time_senior",
            orientation="h",
            labels={"tempo_atendimento": "TMA (horas)", "equipe": "Equipe", "time_senior": "Time Sênior"},
            color_discrete_sequence=px.colors.sequential.Blues,
        )
        fig_tma.update_layout(template="plotly_white")
    else:
        fig_tma = go.Figure()
        fig_tma.update_layout(template="plotly_white", annotations=[{"text": "Sem dados de TMA", "xref": "paper", "yref": "paper", "showarrow": False}])

    insights_list = [html.Li(insight) for insight in insights] if insights else [html.Li("Sem insights disponíveis.")]

    previous_total, current_total = compute_previous_period(
        df,
        start_date,
        end_date,
        equipes,
        responsaveis,
        status,
        causas,
    )
    if np.isnan(current_total):
        tendencia_text = "Insira um período válido para calcular a tendência."
    else:
        if previous_total == 0:
            tendencia_text = "Sem histórico para comparação."
        else:
            variation = (current_total - previous_total) / previous_total * 100
            direction = "aumentou" if variation > 0 else "reduziu" if variation < 0 else "se manteve"
            tendencia_text = f"Volume {direction} {abs(variation):.1f}% em relação ao período anterior."

    # WhatsApp summary
    start_label = pd.to_datetime(start_date).strftime("%d/%m/%Y") if start_date else ""
    end_label = pd.to_datetime(end_date).strftime("%d/%m/%Y") if end_date else ""
    status_counts = filtered["status_categoria"].value_counts()
    motivo_counts = filtered["motivo"].value_counts()
    causa_counts = filtered["causa_raiz"].value_counts()
    senior_counts = filtered["time_senior"].value_counts()
    equipe_counts = filtered["equipe"].value_counts()
    ferramenta_counts = filtered["ferramenta"].value_counts()

    whatsapp_text = (
        f"Report semanal - Tickets Helpdesk {start_label} a {end_label}\n\n"
        f"Total de tickets abertos: {total_tickets}\n"
        f"Tempo médio de atendimento (TMA): {format_duration(tma)}\n"
        f"Tempo médio aguardando: {format_duration(tempo_espera)}\n"
        f"Tickets concluídos: {total_concluidos}\n\n"
        f"Destaques por categoria:\n\n"
        f"Tickets por status\n"
        f"Encerrados: {status_counts.get('Concluído', 0)}\n"
        f"Em atendimento: {status_counts.get('Em andamento', 0)}\n"
        f"Cancelados: {status_counts.get('Cancelado', 0)}\n\n"
        f"Tickets por time sênior: {format_list_for_text(list(senior_counts.items()))}\n"
        f"Tickets por equipe: {format_list_for_text(list(equipe_counts.items()))}\n"
        f"Tickets por motivo: {format_list_for_text(list(motivo_counts.items()))}\n"
        f"Tickets por causa raiz: {format_list_for_text(list(causa_counts.items()))}\n"
        f"Tickets por ferramenta/sistema: {format_list_for_text(list(ferramenta_counts.items()))}\n\n"
        f"Principais insights:\n"
    )
    for insight_text in insights[:3]:
        whatsapp_text += f"{insight_text}\n"
    whatsapp_text += "\nPontos positivos:\n"
    if not top_exec.empty:
        whatsapp_text += f"{top_exec.index[0]} com TMA de {format_duration(top_exec.iloc[0])}\n"
    if not top_equipe.empty:
        whatsapp_text += f"Equipe {top_equipe.index[0]} com TMA de {format_duration(top_equipe.iloc[0])}\n"

    # Hierarchy table data conversion to ensure ints
    hierarquia_data = [
        {**record, "Tickets": int(record.get("Tickets", 0))} for record in hierarquia_data
    ]

    return (
        card_total,
        card_tma,
        card_espera,
        card_concluidos,
        fig_responsavel,
        fig_status,
        fig_motivo,
        hierarquia_data,
        table_motivo_causa_data,
        table_motivo_causa_columns,
        fig_ferramenta,
        maior_causa,
        conclusoes_list,
        list_top_motivos,
        list_top_causas,
        eficiencia_itens,
        fig_heatmap,
        fig_tma,
        insights_list,
        tendencia_text,
        whatsapp_text,
    )


@app.callback(
    Output("download-pdf", "data"),
    Input("btn-export-pdf", "n_clicks"),
    State("tickets-store", "data"),
    State("date-range", "start_date"),
    State("date-range", "end_date"),
    State("filter-equipe", "value"),
    State("filter-responsavel", "value"),
    State("filter-status", "value"),
    State("filter-causa", "value"),
    prevent_initial_call=True,
)
def export_pdf(n_clicks, data, start_date, end_date, equipes, responsaveis, status, causas):
    if not n_clicks or not data:
        return no_update
    if isinstance(equipes, str):
        equipes = [equipes]
    if isinstance(responsaveis, str):
        responsaveis = [responsaveis]
    if isinstance(status, str):
        status = [status]
    if isinstance(causas, str):
        causas = [causas]
    df = dataframe_from_json(data)
    filtered = apply_filters(df, start_date, end_date, equipes, responsaveis, status, causas)
    resumo = {
        "Total de tickets": str(len(filtered)),
        "Tickets concluídos": str(len(filtered[filtered["status_categoria"] == "Concluído"])),
        "Período": f"{start_date} a {end_date}",
    }
    concluidos_df = filtered[filtered["status_categoria"] == "Concluído"]
    insights, _, _ = compute_insights(filtered, concluidos_df)
    pdf_bytes = generate_pdf_report(filtered, resumo, insights)
    return dcc.send_bytes(pdf_bytes, "relatorio_helpdesk_midrah.pdf")


@app.callback(
    Output("download-excel", "data"),
    Input("btn-export-excel", "n_clicks"),
    State("tickets-store", "data"),
    State("date-range", "start_date"),
    State("date-range", "end_date"),
    State("filter-equipe", "value"),
    State("filter-responsavel", "value"),
    State("filter-status", "value"),
    State("filter-causa", "value"),
    prevent_initial_call=True,
)
def export_excel(n_clicks, data, start_date, end_date, equipes, responsaveis, status, causas):
    if not n_clicks or not data:
        return no_update
    if isinstance(equipes, str):
        equipes = [equipes]
    if isinstance(responsaveis, str):
        responsaveis = [responsaveis]
    if isinstance(status, str):
        status = [status]
    if isinstance(causas, str):
        causas = [causas]
    df = dataframe_from_json(data)
    filtered = apply_filters(df, start_date, end_date, equipes, responsaveis, status, causas)
    excel_bytes = generate_excel_report(filtered)
    return dcc.send_bytes(excel_bytes, "relatorio_helpdesk_midrah.xlsx")


if __name__ == "__main__":
    app.run_server(debug=True)
