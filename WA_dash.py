from pathlib import Path
from typing import Optional

import pandas as pd
import streamlit as st
import plotly.graph_objects as go
from WA_code import (
    load_aggregated_visits_from_todos,
    load_vb_total_visits,
    load_metrics_table_from_todos,
    load_metrics_table_from_vb,
    load_site_performance_frames_from_todos,
    load_vb_performance_frame,
    sum_unique_visitors_from_todos,
    sum_vb_unique_visitors,
)

BASE_DIR = Path(__file__).parent
TODOS_FILE = BASE_DIR / 'AW_TODOS.xlsx'
VB_FILE = BASE_DIR / 'AW_VB.xlsx'
VB_SOURCE = 'AW_VB'
VB_DISPLAY_NAME = 'vistaalbosque.com'


def apply_dashboard_styles() -> None:
    st.markdown(
        """
        <style>
        :root {
            --iris-navy: #102a43;
            --iris-blue: #1f5f99;
            --iris-sky: #2f89c5;
            --iris-cyan: #59b5d9;
            --iris-orange: #f28c28;
            --iris-sand: #f5efe6;
            --iris-ink: #243b53;
            --iris-muted: #627d98;
        }
        .stApp {
            background:
                radial-gradient(circle at top left, rgba(31, 95, 153, 0.14), transparent 30%),
                radial-gradient(circle at top right, rgba(242, 140, 40, 0.12), transparent 24%),
                linear-gradient(180deg, #f6f8fb 0%, #edf3f8 50%, #f8fafc 100%);
        }
        .block-container {
            padding-top: 2rem;
            padding-bottom: 3rem;
            max-width: 1440px;
        }
        h1, h2, h3 {
            color: var(--iris-navy);
            letter-spacing: -0.02em;
        }
        div[data-testid="stVerticalBlock"] > div:has(> div.chart-shell) {
            width: 100%;
        }
        .dashboard-hero {
            background: linear-gradient(135deg, var(--iris-navy) 0%, var(--iris-blue) 50%, var(--iris-sky) 100%);
            border: 1px solid rgba(255,255,255,0.10);
            border-radius: 24px;
            padding: 28px 30px 24px 30px;
            box-shadow: 0 20px 50px rgba(16, 42, 67, 0.20);
            margin-bottom: 22px;
        }
        .dashboard-hero h1 {
            color: #f8fbff;
            font-size: 2.35rem;
            margin: 0 0 8px 0;
        }
        .dashboard-hero p {
            color: rgba(248, 251, 255, 0.82);
            margin: 0;
            font-size: 1rem;
            line-height: 1.6;
            max-width: 760px;
        }
        .filters-shell {
            background: rgba(255,255,255,0.78);
            border: 1px solid rgba(31,95,153,0.10);
            backdrop-filter: blur(10px);
            border-radius: 22px;
            padding: 18px 20px 4px 20px;
            box-shadow: 0 16px 40px rgba(16, 42, 67, 0.08);
            margin-bottom: 10px;
        }
        .chart-shell {
            background: rgba(255,255,255,0.88);
            border: 1px solid rgba(31,95,153,0.09);
            border-radius: 22px;
            padding: 16px 16px 8px 16px;
            box-shadow: 0 16px 40px rgba(16, 42, 67, 0.08);
            margin-bottom: 18px;
        }
        .chart-shell.featured {
            background:
                linear-gradient(180deg, rgba(255,255,255,0.96) 0%, rgba(247,250,252,0.94) 100%);
            border: 1px solid rgba(31,95,153,0.16);
            border-radius: 28px;
            padding: 22px 22px 12px 22px;
            box-shadow:
                0 22px 60px rgba(16, 42, 67, 0.12),
                inset 0 1px 0 rgba(255,255,255,0.7);
            position: relative;
            overflow: clip;
        }
        .chart-shell.featured::before {
            content: "";
            position: absolute;
            inset: 0 0 auto 0;
            height: 6px;
            background: linear-gradient(90deg, #4C78A8 0%, #2A6F97 45%, #F58518 100%);
            background: linear-gradient(90deg, var(--iris-blue) 0%, var(--iris-cyan) 46%, var(--iris-orange) 100%);
        }
        .chart-shell h3 {
            margin: 0 0 2px 0;
            font-size: 1.02rem;
            color: var(--iris-navy);
        }
        .chart-shell.featured h3 {
            font-size: 1.18rem;
            margin-top: 4px;
        }
        .chart-shell p {
            margin: 0 0 12px 0;
            color: var(--iris-muted);
            font-size: 0.93rem;
            line-height: 1.45;
        }
        .chart-shell.featured p {
            font-size: 0.96rem;
            max-width: 760px;
            margin-bottom: 16px;
        }
        div[data-testid="stPlotlyChart"], div[data-testid="stDataFrame"] {
            border-radius: 16px;
            overflow: hidden;
        }
        .chart-shell.featured div[data-testid="stPlotlyChart"] {
            border-radius: 22px;
            background: linear-gradient(180deg, #ffffff 0%, #f6f9fc 100%);
            border: 1px solid rgba(31,95,153,0.08);
            padding: 6px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def open_chart_shell(title: str, subtitle: str, featured: bool = False) -> None:
    shell_class = "chart-shell featured" if featured else "chart-shell"
    st.markdown(
        f"""
        <div class="{shell_class}">
            <h3>{title}</h3>
            <p>{subtitle}</p>
        """,
        unsafe_allow_html=True,
    )


def close_chart_shell() -> None:
    st.markdown("</div>", unsafe_allow_html=True)


def metric_source_to_visit_column(source: str) -> str:
    return f'{source} - Visits' if source != VB_SOURCE else 'AW_VB Total - Visits'


def metric_source_to_unique_series(source: str) -> str:
    return f'{source} - Unique Visitors' if source != VB_SOURCE else 'AW_VB Total - Unique Visitors'


def display_source_name(source: str) -> str:
    return source.replace(VB_SOURCE, VB_DISPLAY_NAME)


def display_series_name(series_name: str) -> str:
    return str(series_name).replace('AW_VB Total', VB_DISPLAY_NAME)


@st.cache_data(show_spinner=False)
def load_dashboard_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    todos_visits_df = load_aggregated_visits_from_todos(TODOS_FILE)
    vb_total_df = load_vb_total_visits(VB_FILE)
    combined_df = pd.merge(
        todos_visits_df,
        vb_total_df,
        on='Date',
        how='outer',
        validate='one_to_one',
    ).sort_values('Date')
    combined_df = combined_df.set_index('Date').fillna(0)

    todos_unique_sums = sum_unique_visitors_from_todos(TODOS_FILE)
    vb_unique_sums = sum_vb_unique_visitors(VB_FILE)
    unique_sums = pd.concat([todos_unique_sums, vb_unique_sums], ignore_index=True)
    unique_sums = unique_sums.sort_values('sum', ascending=False).reset_index(drop=True)

    return combined_df, unique_sums


@st.cache_data(show_spinner=False)
def load_metrics_data() -> pd.DataFrame:
    metrics_todos = load_metrics_table_from_todos(TODOS_FILE)
    metrics_vb = load_metrics_table_from_vb(VB_FILE)
    metrics_combined = pd.concat([metrics_todos, metrics_vb], ignore_index=True)
    return metrics_combined.sort_values('Source').reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_source_frames() -> dict[str, pd.DataFrame]:
    source_frames = load_site_performance_frames_from_todos(TODOS_FILE)
    source_frames[VB_SOURCE] = load_vb_performance_frame(VB_FILE)
    return source_frames


def build_unique_visitors_chart(unique_sums: pd.DataFrame) -> go.Figure:
    display_labels = [display_series_name(series_name) for series_name in unique_sums['series']]
    text_positions = [
        'inside' if 'topgolf' in str(series_name).lower() else 'outside'
        for series_name in unique_sums['series']
    ]
    fig = go.Figure(
        data=go.Bar(
            x=display_labels,
            y=unique_sums['sum'],
            text=[f'{value:,.0f}' for value in unique_sums['sum']],
            textposition=text_positions,
            marker=dict(
                color=['#1f5f99' if 'AW_VB' not in name else '#f28c28' for name in unique_sums['series']]
            ),
            hovertemplate='%{x}<br>Unique Visitors: %{y:,.0f}<extra></extra>',
        )
    )
    fig.update_layout(
        height=420,
        margin=dict(t=24, r=24, b=24, l=24),
        xaxis_title='Serie',
        yaxis_title='Unique Visitors',
        showlegend=False,
        hovermode='x unified',
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(246,249,252,0.85)',
    )
    return fig


def build_traffic_share_chart(filtered_source_frames: dict[str, pd.DataFrame]) -> go.Figure:
    traffic_rows = []
    for source, df in filtered_source_frames.items():
        visits_sum = df['Visits'].sum() if 'Visits' in df.columns else 0.0
        if visits_sum > 0:
            traffic_rows.append({'Source': display_source_name(source), 'Visits': visits_sum})

    traffic_df = pd.DataFrame(traffic_rows).sort_values('Visits', ascending=False)
    fig = go.Figure(
        data=go.Pie(
            labels=traffic_df['Source'],
            values=traffic_df['Visits'],
            hole=0.35,
            textinfo='label+percent',
            marker=dict(colors=['#1f5f99', '#2f89c5', '#59b5d9', '#9bcbe7', '#f28c28', '#f6b35d']),
            hovertemplate='%{label}<br>Visits: %{value:,.0f}<br>Share: %{percent}<extra></extra>',
        )
    )
    fig.update_layout(
        height=360,
        margin=dict(t=24, r=24, b=24, l=24),
        showlegend=False,
        paper_bgcolor='rgba(0,0,0,0)',
    )
    return fig


def build_traffic_quality_scatter(filtered_source_frames: dict[str, pd.DataFrame]) -> go.Figure:
    scatter_rows = []
    for source, df in filtered_source_frames.items():
        if df.empty:
            continue
        scatter_rows.append({
            'Source': display_source_name(source),
            'Average Bounce Rate (%)': df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0.0,
            'Pages / Visit': df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0.0,
            'Unique Visitors': df['Unique Visitors'].sum() if 'Unique Visitors' in df.columns else 0.0,
        })

    scatter_df = pd.DataFrame(scatter_rows)
    fig = go.Figure()
    palette = ['#1f5f99', '#2f89c5', '#59b5d9', '#9bcbe7', '#f28c28', '#f6b35d']
    for _, row in scatter_df.iterrows():
        color = palette[len(fig.data) % len(palette)]
        fig.add_trace(
            go.Scatter(
                x=[row['Average Bounce Rate (%)']],
                y=[row['Pages / Visit']],
                mode='markers+text',
                name=row['Source'],
                text=[row['Source']],
                textposition='top center',
                marker=dict(
                    size=max(16, row['Unique Visitors'] ** 0.35),
                    sizemode='diameter',
                    color=color,
                    line=dict(width=1.5, color='white'),
                    opacity=0.9,
                ),
                hovertemplate=(
                    f"{row['Source']}<br>"
                    "Average Bounce Rate: %{x:.2f}%<br>"
                    "Pages / Visit: %{y:.2f}<br>"
                    f"Unique Visitors: {row['Unique Visitors']:,.0f}<extra></extra>"
                ),
            )
        )

    fig.update_layout(
        height=420,
        margin=dict(t=24, r=24, b=24, l=24),
        xaxis_title='Average Bounce Rate (%)',
        yaxis_title='Pages / Visit',
        legend_title='Sitio',
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(246,249,252,0.85)',
    )
    return fig


def build_visits_unique_combo_chart(filtered_source_frames: dict[str, pd.DataFrame]) -> go.Figure:
    combo_rows = []
    for source, df in filtered_source_frames.items():
        if df.empty:
            continue
        combo_rows.append({
            'Source': display_source_name(source),
            'Visits': df['Visits'].sum() if 'Visits' in df.columns else 0.0,
            'Unique Visitors': df['Unique Visitors'].sum() if 'Unique Visitors' in df.columns else 0.0,
        })

    combo_df = pd.DataFrame(combo_rows).sort_values('Visits', ascending=False)
    fig = go.Figure()
    fig.add_trace(
        go.Bar(
            x=combo_df['Source'],
            y=combo_df['Visits'],
            name='Visits',
            marker_color='#1f5f99',
            hovertemplate='%{x}<br>Visits: %{y:,.0f}<extra></extra>',
        )
    )
    fig.add_trace(
        go.Scatter(
            x=combo_df['Source'],
            y=combo_df['Unique Visitors'],
            name='Unique Visitors',
            mode='lines+markers',
            line=dict(color='#f28c28', width=3),
            marker=dict(size=8),
            yaxis='y2',
            hovertemplate='%{x}<br>Unique Visitors: %{y:,.0f}<extra></extra>',
        )
    )
    fig.update_layout(
        height=420,
        margin=dict(t=24, r=24, b=24, l=24),
        xaxis_title='Sitio',
        yaxis=dict(title='Visits'),
        yaxis2=dict(
            title='Unique Visitors',
            overlaying='y',
            side='right',
            showgrid=False,
        ),
        legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
        barmode='group',
        paper_bgcolor='rgba(0,0,0,0)',
        plot_bgcolor='rgba(246,249,252,0.85)',
    )
    return fig


def build_kpi_heatmap(filtered_source_frames: dict[str, pd.DataFrame]) -> go.Figure:
    heatmap_rows = []
    for source, df in filtered_source_frames.items():
        if df.empty:
            continue
        visits_sum = df['Visits'].sum() if 'Visits' in df.columns else 0.0
        unique_sum = df['Unique Visitors'].sum() if 'Unique Visitors' in df.columns else 0.0
        desktop_pct = df['Desktop Share'].mean() * 100 if 'Desktop Share' in df.columns else 0.0
        heatmap_rows.append({
            'Source': display_source_name(source),
            'Pages / Visit': df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0.0,
            'Bounce Rate (%)': df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0.0,
            'Avg. Duration (s)': df['Avg. Visit Duration (seconds)'].mean() if 'Avg. Visit Duration (seconds)' in df.columns else 0.0,
            'Visits / Unique': safe_ratio(visits_sum, unique_sum),
            'Desktop %': desktop_pct,
            'Mobile %': 100 - desktop_pct,
        })

    heatmap_df = pd.DataFrame(heatmap_rows)
    metric_columns = [
        'Pages / Visit',
        'Bounce Rate (%)',
        'Avg. Duration (s)',
        'Visits / Unique',
        'Desktop %',
        'Mobile %',
    ]
    text_values = []
    for _, row in heatmap_df.iterrows():
        text_values.append([
            f"{row['Pages / Visit']:.2f}",
            f"{row['Bounce Rate (%)']:.2f}%",
            f"{row['Avg. Duration (s)']:.2f}s",
            f"{row['Visits / Unique']:.2f}",
            f"{row['Desktop %']:.2f}%",
            f"{row['Mobile %']:.2f}%",
        ])

    fig = go.Figure(
        data=go.Heatmap(
            z=heatmap_df[metric_columns].to_numpy(),
            x=metric_columns,
            y=heatmap_df['Source'],
            text=text_values,
            texttemplate='%{text}',
            colorscale=[
                [0.0, '#f4f8fb'],
                [0.2, '#d8e8f4'],
                [0.4, '#9bcbe7'],
                [0.65, '#59b5d9'],
                [0.82, '#2f89c5'],
                [1.0, '#1f5f99'],
            ],
            hovertemplate='Sitio: %{y}<br>Métrica: %{x}<br>Valor: %{text}<extra></extra>',
            colorbar=dict(title='Valor'),
        )
    )
    fig.update_layout(
        height=max(360, 70 * max(len(heatmap_df), 1)),
        margin=dict(t=24, r=24, b=24, l=24),
        xaxis_title='KPIs',
        yaxis_title='Sitios',
    )
    return fig


def build_executive_kpi_cards(source_frames: dict[str, pd.DataFrame]) -> list[dict[str, str]]:
    summary_rows = []
    for source, df in source_frames.items():
        if df.empty:
            continue
        visits_sum = df['Visits'].sum() if 'Visits' in df.columns else 0.0
        unique_sum = df['Unique Visitors'].sum() if 'Unique Visitors' in df.columns else 0.0
        avg_duration = df['Avg. Visit Duration (seconds)'].mean() if 'Avg. Visit Duration (seconds)' in df.columns else 0.0
        pages_per_visit = df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0.0
        bounce_rate_pct = df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0.0
        desktop_pct = df['Desktop Share'].mean() * 100 if 'Desktop Share' in df.columns else 0.0
        mobile_pct = 100 - desktop_pct
        engagement_index = (pages_per_visit * 20) + (avg_duration / 10) - bounce_rate_pct
        poor_quality_score = bounce_rate_pct - (avg_duration / 10)

        end_date = df['Date'].max()
        trend_current_start = end_date - pd.Timedelta(days=6)
        trend_previous_end = trend_current_start - pd.Timedelta(days=1)
        trend_previous_start = trend_previous_end - pd.Timedelta(days=6)
        visits_growth = safe_pct_change(
            sum_metric_in_window(df, 'Visits', trend_current_start, end_date),
            sum_metric_in_window(df, 'Visits', trend_previous_start, trend_previous_end),
        )
        unique_growth = safe_pct_change(
            sum_metric_in_window(df, 'Unique Visitors', trend_current_start, end_date),
            sum_metric_in_window(df, 'Unique Visitors', trend_previous_start, trend_previous_end),
        )

        summary_rows.append({
            'source': source,
            'unique_sum': unique_sum,
            'engagement_index': engagement_index,
            'mobile_pct': mobile_pct,
            'poor_quality_score': poor_quality_score,
            'visits_growth': visits_growth,
            'unique_growth': unique_growth,
        })

    if not summary_rows:
        return []

    reach_site = max(summary_rows, key=lambda row: row['unique_sum'])
    engagement_site = max(summary_rows, key=lambda row: row['engagement_index'])
    mobile_site = max(summary_rows, key=lambda row: row['mobile_pct'])
    poor_quality_site = max(summary_rows, key=lambda row: row['poor_quality_score'])

    growth_candidates = []
    for row in summary_rows:
        if row['visits_growth'] is not None:
            growth_candidates.append((row['source'], 'Visits', row['visits_growth']))
        if row['unique_growth'] is not None:
            growth_candidates.append((row['source'], 'Unique Visitors', row['unique_growth']))
    top_growth = max(growth_candidates, key=lambda item: item[2]) if growth_candidates else None

    cards = [
        {
            'title': 'Sitio con mayor alcance',
            'headline': f"{display_source_name(reach_site['source'])} | {reach_site['unique_sum']:,.0f} Unique Visitors",
            'description': 'Es el sitio con el mayor volumen acumulado de usuarios únicos.',
        },
        {
            'title': 'Sitio con mejor engagement',
            'headline': f"{display_source_name(engagement_site['source'])} | EI {engagement_site['engagement_index']:.2f}",
            'description': 'Combina mayor duración, más páginas por visita y menor bounce rate.',
        },
        {
            'title': 'Mayor dependencia móvil',
            'headline': f"{display_source_name(mobile_site['source'])} | {mobile_site['mobile_pct']:.2f}% Mobile",
            'description': 'Es la fuente con la participación móvil promedio más alta.',
        },
        {
            'title': 'Peor calidad de tráfico',
            'headline': f"{display_source_name(poor_quality_site['source'])} | Bounce alto / duración baja",
            'description': 'Se identifica por rebote elevado junto con una duración promedio más baja.',
        },
    ]

    if top_growth is not None:
        growth_source, growth_metric, growth_value = top_growth
        cards.append({
            'title': 'Top site por crecimiento',
            'headline': f'{display_source_name(growth_source)} | {growth_metric} {format_delta(growth_value)}',
            'description': 'Es la fuente con el mayor crecimiento reciente frente a la semana previa.',
        })

    return cards


def render_executive_summary(source_frames: dict[str, pd.DataFrame]) -> None:
    cards = build_executive_kpi_cards(source_frames)
    if not cards:
        return

    columns = st.columns(len(cards))
    for column, card in zip(columns, cards):
        with column:
            st.markdown(
                f"""
                <div style="border:1px solid #d8e2ec;border-radius:18px;padding:18px 18px 16px 18px;background:linear-gradient(180deg,#ffffff 0%,#f4f8fb 100%);box-shadow:0 10px 30px rgba(14,30,37,0.08);min-height:170px;">
                    <div style="font-size:0.83rem;font-weight:700;letter-spacing:0.04em;text-transform:uppercase;color:#1f5f99;margin-bottom:10px;">{card['title']}</div>
                    <div style="font-size:1.05rem;font-weight:700;line-height:1.35;color:#102a43;margin-bottom:10px;">{card['headline']}</div>
                    <div style="font-size:0.93rem;line-height:1.5;color:#627d98;">{card['description']}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def safe_ratio(numerator: float, denominator: float) -> float:
    if pd.isna(denominator) or denominator == 0:
        return 0.0
    return float(numerator) / float(denominator)


def safe_pct_change(current: float, previous: float) -> Optional[float]:
    if pd.isna(previous) or previous == 0:
        return None
    return ((float(current) - float(previous)) / float(previous)) * 100


def format_delta(value: Optional[float]) -> str:
    if value is None:
        return 'N/A'
    sign = '+' if value > 0 else ''
    return f'{sign}{value:.1f}%'


def pick_trend_window(start_date: pd.Timestamp, end_date: pd.Timestamp) -> tuple[int, str]:
    if (end_date - start_date).days > 93:
        return 30, 'Mensual'
    return 7, 'Semanal'


def sum_metric_in_window(
    df: pd.DataFrame,
    metric: str,
    window_start: pd.Timestamp,
    window_end: pd.Timestamp,
) -> float:
    mask = (df['Date'] >= window_start) & (df['Date'] <= window_end)
    return df.loc[mask, metric].sum() if metric in df.columns else 0.0


def compute_source_kpis(
    filtered_source_frames: dict[str, pd.DataFrame],
    selected_sources: list[str],
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
) -> list[dict[str, object]]:
    total_visits_all = sum(frame['Visits'].sum() for frame in filtered_source_frames.values())
    total_unique_all = sum(frame['Unique Visitors'].sum() for frame in filtered_source_frames.values())
    trend_window_days, trend_label = pick_trend_window(start_date, end_date)

    kpi_cards: list[dict[str, object]] = []
    for source in selected_sources:
        df = filtered_source_frames.get(source)
        if df is None or df.empty:
            continue

        avg_duration = df['Avg. Visit Duration (seconds)'].mean() if 'Avg. Visit Duration (seconds)' in df.columns else 0.0
        pages_per_visit = df['Pages / Visit'].mean() if 'Pages / Visit' in df.columns else 0.0
        bounce_rate_pct = df['Bounce Rate'].mean() * 100 if 'Bounce Rate' in df.columns else 0.0
        visits_sum = df['Visits'].sum() if 'Visits' in df.columns else 0.0
        unique_sum = df['Unique Visitors'].sum() if 'Unique Visitors' in df.columns else 0.0
        page_views_sum = df['Total Page Views'].sum() if 'Total Page Views' in df.columns else 0.0

        engagement_index = (pages_per_visit * 20) + (avg_duration / 10) - bounce_rate_pct
        visits_per_unique = safe_ratio(visits_sum, unique_sum)
        page_views_per_unique = safe_ratio(page_views_sum, unique_sum)
        traffic_share = safe_ratio(visits_sum, total_visits_all) * 100
        unique_share = safe_ratio(unique_sum, total_unique_all) * 100

        trend_current_start = end_date - pd.Timedelta(days=trend_window_days - 1)
        trend_previous_end = trend_current_start - pd.Timedelta(days=1)
        trend_previous_start = trend_previous_end - pd.Timedelta(days=trend_window_days - 1)

        current_trend_visits = sum_metric_in_window(df, 'Visits', trend_current_start, end_date)
        previous_trend_visits = sum_metric_in_window(df, 'Visits', trend_previous_start, trend_previous_end)
        current_trend_unique = sum_metric_in_window(df, 'Unique Visitors', trend_current_start, end_date)
        previous_trend_unique = sum_metric_in_window(df, 'Unique Visitors', trend_previous_start, trend_previous_end)
        current_trend_page_views = sum_metric_in_window(df, 'Total Page Views', trend_current_start, end_date)
        previous_trend_page_views = sum_metric_in_window(df, 'Total Page Views', trend_previous_start, trend_previous_end)

        trend_visits = safe_pct_change(current_trend_visits, previous_trend_visits)
        trend_unique = safe_pct_change(current_trend_unique, previous_trend_unique)
        trend_page_views = safe_pct_change(current_trend_page_views, previous_trend_page_views)

        kpi_cards.append({
            'source': source,
            'engagement_index': engagement_index,
            'visits_per_unique': visits_per_unique,
            'page_views_per_unique': page_views_per_unique,
            'trend_label': trend_label,
            'trend_visits': trend_visits,
            'trend_unique': trend_unique,
            'trend_page_views': trend_page_views,
            'traffic_share': traffic_share,
            'unique_share': unique_share,
        })

    return kpi_cards


def render_kpi_cards(kpi_cards: list[dict[str, object]]) -> None:
    if not kpi_cards:
        st.info('No hay KPIs disponibles para los filtros seleccionados.')
        return

    st.markdown('---')
    st.subheader('KPIs por Sitio')

    for start_idx in range(0, len(kpi_cards), 3):
        row_cards = kpi_cards[start_idx:start_idx + 3]
        columns = st.columns(len(row_cards))
        for column, card in zip(columns, row_cards):
            with column:
                st.markdown(
                    f"""
                    <div style="border:1px solid #d9d9d9;border-radius:14px;padding:16px 18px;margin-bottom:16px;background:#ffffff;">
                        <h4 style="margin:0 0 10px 0;">{display_source_name(card['source'])}</h4>
                        <p style="margin:4px 0;"><strong>Engagement Index:</strong> {card['engagement_index']:.2f}</p>
                        <p style="margin:4px 0;"><strong>Visits / Unique Visitor:</strong> {card['visits_per_unique']:.2f}</p>
                        <p style="margin:4px 0;"><strong>Page Views / Unique Visitor:</strong> {card['page_views_per_unique']:.2f}</p>
                        <p style="margin:8px 0 4px 0;"><strong>Tendencia {card['trend_label']}:</strong></p>
                        <p style="margin:2px 0;">Visits: {format_delta(card['trend_visits'])}</p>
                        <p style="margin:2px 0;">Unique Visitors: {format_delta(card['trend_unique'])}</p>
                        <p style="margin:2px 0;">Page Views: {format_delta(card['trend_page_views'])}</p>
                        <p style="margin:8px 0 2px 0;"><strong>Share of Traffic:</strong> {card['traffic_share']:.2f}%</p>
                        <p style="margin:2px 0;"><strong>Share of Unique Visitors:</strong> {card['unique_share']:.2f}%</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )


def render_filters(
    combined_df: pd.DataFrame,
    metrics_combined: pd.DataFrame,
) -> tuple[pd.Timestamp, pd.Timestamp, list[str]]:
    available_sources = metrics_combined['Source'].tolist()
    display_options = {display_source_name(source): source for source in available_sources}
    min_date = combined_df.index.min().date()
    max_date = combined_df.index.max().date()

    st.markdown('<div class="filters-shell">', unsafe_allow_html=True)
    filter_col1, filter_col2 = st.columns([1, 1.4])
    with filter_col1:
        selected_dates = st.date_input(
            'Rango de fechas',
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
        )
    with filter_col2:
        selected_sources = st.multiselect(
            'Sitios / fuentes',
            options=list(display_options.keys()),
            default=list(display_options.keys()),
        )

    if isinstance(selected_dates, tuple) and len(selected_dates) == 2:
        start_date, end_date = selected_dates
    else:
        start_date = end_date = selected_dates

    if not selected_sources:
        selected_sources = list(display_options.keys())

    st.markdown('</div>', unsafe_allow_html=True)
    return pd.Timestamp(start_date), pd.Timestamp(end_date), [display_options[source] for source in selected_sources]


def render_dashboard() -> None:
    combined_df, unique_sums = load_dashboard_data()
    metrics_combined = load_metrics_data()
    source_frames = load_source_frames()

    render_executive_summary(source_frames)
    st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)

    start_date, end_date, selected_sources = render_filters(combined_df, metrics_combined)

    selected_visit_columns = [
        column_name
        for source in selected_sources
        for column_name in [metric_source_to_visit_column(source)]
        if column_name in combined_df.columns
    ]
    filtered_combined_df = combined_df.loc[start_date:end_date, selected_visit_columns]

    selected_unique_series = [metric_source_to_unique_series(source) for source in selected_sources]
    filtered_unique_sums = unique_sums[unique_sums['series'].isin(selected_unique_series)].copy()
    filtered_source_frames = {
        source: frame.loc[(frame['Date'] >= start_date) & (frame['Date'] <= end_date)].copy()
        for source, frame in source_frames.items()
        if source in selected_sources
    }

    open_chart_shell(
        'Visitas por Fecha',
        'Vista principal del comportamiento del tráfico a lo largo del tiempo para detectar picos, caídas y cambios de ritmo entre sitios.',
        featured=True,
    )
    if filtered_combined_df.empty or not selected_visit_columns:
        st.info('No hay series disponibles para los filtros seleccionados.')
    else:
        st.line_chart(filtered_combined_df)
    close_chart_shell()

    st.subheader('Unique Visitors y Métricas')

    left, right = st.columns([1.2, 1])
    with left:
        open_chart_shell('Unique Visitors por Sitio', 'Comparación acumulada de usuarios únicos entre las fuentes seleccionadas.')
        if filtered_unique_sums.empty:
            st.info('No hay datos de Unique Visitors para mostrar.')
        else:
            st.plotly_chart(build_unique_visitors_chart(filtered_unique_sums), use_container_width=True)
        close_chart_shell()

    with right:
        open_chart_shell('Share of Traffic', 'Distribución porcentual de visitas entre los sitios activos en el filtro.')
        if filtered_source_frames:
            st.plotly_chart(
                build_traffic_share_chart(filtered_source_frames),
                use_container_width=True,
            )
        else:
            st.info('No hay datos de tráfico para mostrar.')
        close_chart_shell()

    table_left, table_center, table_right = st.columns([0.18, 0.64, 0.18])
    with table_center:
        open_chart_shell('Heatmap de KPIs por Sitio', 'Lectura rápida de desempeño comparado entre profundidad, rebote, duración y mix de dispositivo.')
        if filtered_source_frames:
            st.plotly_chart(
                build_kpi_heatmap(filtered_source_frames),
                use_container_width=True,
            )
        else:
            st.info('No hay KPIs disponibles para mostrar.')
        close_chart_shell()

    if filtered_source_frames:
        bottom_left, bottom_right = st.columns(2)
        with bottom_left:
            open_chart_shell('Scatter de Calidad de Tráfico', 'Cruza bounce rate, páginas por visita y usuarios únicos para ubicar calidad y escala.')
            st.plotly_chart(
                build_traffic_quality_scatter(filtered_source_frames),
                use_container_width=True,
            )
            close_chart_shell()
        with bottom_right:
            open_chart_shell('Visits vs Unique Visitors', 'Ayuda a distinguir si el crecimiento está impulsado por mayor alcance o más recurrencia.')
            st.plotly_chart(
                build_visits_unique_combo_chart(filtered_source_frames),
                use_container_width=True,
            )
            close_chart_shell()

    render_kpi_cards(
        compute_source_kpis(filtered_source_frames, selected_sources, start_date, end_date)
    )

st.set_page_config(
    page_title='AW ALBATROS Dashboard',
    layout='wide',
)

apply_dashboard_styles()
st.markdown(
    """
    <div class="dashboard-hero">
        <h1>AW ALBATROS Dashboard</h1>
        <p>Visión comparativa de tráfico, engagement, mix de dispositivos y crecimiento para las propiedades digitales seleccionadas.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

try:
    render_dashboard()
except Exception as exc:
    st.warning(f'No se pudo generar la gráfica combinada: {exc}')
