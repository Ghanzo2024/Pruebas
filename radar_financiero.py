# ============================================================
# RADAR FINANCIERO AUTOMATICO
# GitHub Actions / PythonAnywhere
# Autor: Rodrigo Torres
# ============================================================
# Hace:
# 1) Scanner técnico de acciones volátiles
# 2) Scanner técnico de acciones grandes/líquidas
# 3) Scanner de noticias por Google News RSS
# 4) Cruce técnico + noticias
# 5) Exporta un Excel final en /reports
# 6) Opcional: envía el Excel por email si configuras variables SMTP
# ============================================================

import os
import smtplib
import warnings
from email.message import EmailMessage
from datetime import datetime, timedelta
from urllib.parse import quote

import numpy as np
import pandas as pd
import yfinance as yf
import feedparser
from textblob import TextBlob

warnings.filterwarnings("ignore")

# ============================================================
# CONFIGURACION GENERAL
# ============================================================

REPORT_DIR = "reports"
os.makedirs(REPORT_DIR, exist_ok=True)

RUN_DATE = datetime.utcnow().strftime("%Y-%m-%d_%H-%M")
OUTPUT_FILE = os.path.join(REPORT_DIR, f"radar_financiero_{RUN_DATE}.xlsx")

# ============================================================
# LISTAS DE EMPRESAS
# ============================================================

large_companies = {
    "NVDA": "NVIDIA",
    "MSFT": "Microsoft",
    "AAPL": "Apple",
    "GOOGL": "Alphabet",
    "GOOG": "Alphabet",
    "META": "Meta Platforms",
    "AMZN": "Amazon",
    "NFLX": "Netflix",
    "AVGO": "Broadcom",
    "AMD": "Advanced Micro Devices",
    "ORCL": "Oracle",
    "CRM": "Salesforce",
    "ADBE": "Adobe",
    "CSCO": "Cisco",
    "IBM": "IBM",
    "QCOM": "Qualcomm",
    "TXN": "Texas Instruments",
    "MU": "Micron Technology",
    "ASML": "ASML Holding",
    "TSM": "Taiwan Semiconductor",
    "AMAT": "Applied Materials",
    "LRCX": "Lam Research",
    "KLAC": "KLA Corporation",
    "INTC": "Intel",
    "JPM": "JPMorgan Chase",
    "BAC": "Bank of America",
    "WFC": "Wells Fargo",
    "GS": "Goldman Sachs",
    "MS": "Morgan Stanley",
    "C": "Citigroup",
    "V": "Visa",
    "MA": "Mastercard",
    "AXP": "American Express",
    "BLK": "BlackRock",
    "COST": "Costco",
    "WMT": "Walmart",
    "HD": "Home Depot",
    "MCD": "McDonald's",
    "NKE": "Nike",
    "SBUX": "Starbucks",
    "KO": "Coca-Cola",
    "PEP": "PepsiCo",
    "PG": "Procter & Gamble",
    "UNH": "UnitedHealth",
    "LLY": "Eli Lilly",
    "JNJ": "Johnson & Johnson",
    "MRK": "Merck",
    "ABBV": "AbbVie",
    "PFE": "Pfizer",
    "TMO": "Thermo Fisher Scientific",
    "ABT": "Abbott Laboratories",
    "CAT": "Caterpillar",
    "DE": "Deere",
    "GE": "GE Aerospace",
    "XOM": "Exxon Mobil",
    "CVX": "Chevron",
    "COP": "ConocoPhillips",
    "SPY": "SPDR S&P 500 ETF",
    "QQQ": "Invesco QQQ ETF",
    "DIA": "SPDR Dow Jones Industrial Average ETF",
    "XLK": "Technology Select Sector SPDR Fund",
    "SMH": "VanEck Semiconductor ETF",
}

volatile_companies = {
    "BBAI": "BigBear.ai",
    "SOUN": "SoundHound AI",
    "AI": "C3.ai",
    "PLTR": "Palantir Technologies",
    "PATH": "UiPath",
    "UPST": "Upstart Holdings",
    "TEM": "Tempus AI",
    "SMCI": "Super Micro Computer",
    "ARM": "Arm Holdings",
    "MRVL": "Marvell Technology",
    "QBTS": "D-Wave Quantum",
    "IONQ": "IonQ",
    "RGTI": "Rigetti Computing",
    "QUBT": "Quantum Computing Inc",
    "COIN": "Coinbase Global",
    "MSTR": "Strategy",
    "MARA": "MARA Holdings",
    "RIOT": "Riot Platforms",
    "CLSK": "CleanSpark",
    "HUT": "Hut 8",
    "BITF": "Bitfarms",
    "TSLA": "Tesla",
    "RIVN": "Rivian Automotive",
    "LCID": "Lucid Group",
    "PLUG": "Plug Power",
    "BE": "Bloom Energy",
    "ENPH": "Enphase Energy",
    "RUN": "Sunrun",
    "OKLO": "Oklo",
    "SMR": "NuScale Power",
    "CCJ": "Cameco",
    "AMD": "Advanced Micro Devices",
    "INTC": "Intel",
    "MU": "Micron Technology",
    "RKLB": "Rocket Lab",
    "LUNR": "Intuitive Machines",
    "ACHR": "Archer Aviation",
    "JOBY": "Joby Aviation",
    "ASTS": "AST SpaceMobile",
    "KTOS": "Kratos Defense",
    "AVAV": "AeroVironment",
    "SOFI": "SoFi Technologies",
    "HOOD": "Robinhood Markets",
    "AFRM": "Affirm Holdings",
    "PYPL": "PayPal",
    "RBLX": "Roblox",
    "EDIT": "Editas Medicine",
    "CRSP": "CRISPR Therapeutics",
    "NTLA": "Intellia Therapeutics",
    "BEAM": "Beam Therapeutics",
    "DNA": "Ginkgo Bioworks",
}

# ============================================================
# PALABRAS CLAVE NOTICIAS
# ============================================================

positive_keywords = [
    "contract", "partnership", "growth", "beats", "beat", "upgrade",
    "launch", "record", "profit", "revenue growth", "approval",
    "expansion", "deal", "investment", "strong demand", "raises guidance",
    "new customer", "buy rating", "outperform", "price target raised",
    "earnings beat", "revenue beat", "dividend increase", "share buyback",
    "commercial agreement", "government contract", "defense contract",
    "ai deal", "quantum breakthrough", "bitcoin rally", "crypto rally",
    "fda approval", "clinical trial success", "positive trial",
    "analyst upgrade", "strategic partnership"
]

negative_keywords = [
    "loss", "misses", "miss", "downgrade", "lawsuit", "investigation",
    "delay", "bankruptcy", "offering", "dilution", "debt", "cuts guidance",
    "layoffs", "recall", "fraud", "sec probe", "crash", "failure",
    "price target cut", "underperform", "sell rating", "earnings miss",
    "revenue miss", "margin pressure", "stock offering", "secondary offering",
    "short report", "bearish", "slumps", "plunges", "drops", "falls",
    "clinical trial failure", "fda rejection"
]

high_impact_keywords = [
    "earnings", "guidance", "contract", "offering", "dilution",
    "lawsuit", "investigation", "merger", "acquisition",
    "revenue", "profit", "loss", "upgrade", "downgrade",
    "price target", "buyback", "dividend", "sec", "antitrust",
    "government", "defense", "fda", "clinical trial",
    "bitcoin", "crypto", "ai", "quantum", "bankruptcy"
]

# ============================================================
# PARAMETROS TECNICOS
# ============================================================

PARAMS_VOLATILE = {
    "rsi_window": 14,
    "atr_window": 14,
    "vol_window": 20,
    "ema_fast": 20,
    "ema_mid": 50,
    "ema_long": 200,
    "pullback_pct": 1.08,
    "rsi_min": 30,
    "rsi_max": 75,
    "vol_rel_min": 0.70,
    "vol_rel_strong": 1.50,
    "lookback_days": 42,
    "sl_buffer_pct": 0.04,
    "max_risk_pct": 15,
    "min_rr_required": 2.0,
}

PARAMS_LARGE = {
    "rsi_window": 14,
    "atr_window": 14,
    "vol_window": 20,
    "ema_fast": 20,
    "ema_mid": 50,
    "ema_long": 200,
    "pullback_pct": 1.03,
    "rsi_min": 35,
    "rsi_max": 65,
    "vol_rel_min": 0.80,
    "vol_rel_strong": 1.20,
    "lookback_days": 42,
    "sl_buffer_pct": 0.02,
    "max_risk_pct": 10,
    "min_rr_required": 1.5,
}

# ============================================================
# FUNCIONES TECNICAS
# ============================================================

def download_price_data(ticker: str, period: str = "9mo", interval: str = "1d") -> pd.DataFrame:
    df = yf.download(
        ticker,
        period=period,
        interval=interval,
        auto_adjust=True,
        progress=False,
        threads=False,
    )

    if df.empty:
        return pd.DataFrame()

    if isinstance(df.columns, pd.MultiIndex):
        df.columns = df.columns.get_level_values(0)

    required = ["Open", "High", "Low", "Close", "Volume"]
    if not all(col in df.columns for col in required):
        return pd.DataFrame()

    df = df[required].astype(float)
    df.dropna(inplace=True)
    return df


def add_indicators(df: pd.DataFrame, params: dict) -> pd.DataFrame:
    df = df.copy()

    delta = df["Close"].diff()
    gain = np.where(delta > 0, delta, 0)
    loss = np.where(delta < 0, -delta, 0)

    gain_avg = pd.Series(gain, index=df.index).rolling(window=params["rsi_window"]).mean()
    loss_avg = pd.Series(loss, index=df.index).rolling(window=params["rsi_window"]).mean()
    rs = gain_avg / loss_avg.replace(0, np.nan)
    df["RSI"] = 100 - (100 / (1 + rs))

    df["EMA20"] = df["Close"].ewm(span=params["ema_fast"], adjust=False).mean()
    df["EMA50"] = df["Close"].ewm(span=params["ema_mid"], adjust=False).mean()
    df["EMA200"] = df["Close"].ewm(span=params["ema_long"], adjust=False).mean()

    df["H-L"] = df["High"] - df["Low"]
    df["H-PC"] = (df["High"] - df["Close"].shift(1)).abs()
    df["L-PC"] = (df["Low"] - df["Close"].shift(1)).abs()
    df["TR"] = df[["H-L", "H-PC", "L-PC"]].max(axis=1)
    df["ATR"] = df["TR"].rolling(window=params["atr_window"]).mean()
    df["ATR_pct"] = (df["ATR"] / df["Close"]) * 100

    df["Vol_Mean_20"] = df["Volume"].rolling(window=params["vol_window"]).mean()
    df["Vol_Relativo"] = df["Volume"] / df["Vol_Mean_20"]

    df.replace([np.inf, -np.inf], np.nan, inplace=True)
    df.dropna(inplace=True)
    return df


def analyze_ticker(ticker: str, params: dict) -> dict | None:
    try:
        df = download_price_data(ticker)
        if df.empty or len(df) < 80:
            return None

        df = add_indicators(df, params)
        if df.empty or len(df) < params["lookback_days"] + 2:
            return None

        last = df.iloc[-1]
        prev = df.iloc[-2]

        price = float(last["Close"])
        ema20 = float(last["EMA20"])
        ema50 = float(last["EMA50"])
        ema200 = float(last["EMA200"])
        rsi_val = float(last["RSI"])
        atr_pct = float(last["ATR_pct"])
        vol_rel = float(last["Vol_Relativo"])

        df_2m = df.tail(params["lookback_days"]).copy()
        support_2m = float(df_2m["Low"].min())
        sl = support_2m * (1 - params["sl_buffer_pct"])
        tp1 = float(df_2m["High"].max())

        risk = price - sl
        risk_pct = (risk / price) * 100 if price > 0 else np.nan
        reward_tp1 = tp1 - price
        reward_pct_tp1 = (reward_tp1 / price) * 100 if price > 0 else np.nan
        rr_tp1 = reward_tp1 / risk if risk > 0 else np.nan

        cond_trend = price > ema200 or ema20 > ema50
        cond_pullback_zone = price <= ema20 * params["pullback_pct"]
        cond_not_broken = price >= ema20 * 0.90
        cond_rebound = float(last["Close"]) > float(prev["Close"])
        cond_rsi_zone = params["rsi_min"] < rsi_val < params["rsi_max"]
        cond_rsi_up = float(last["RSI"]) > float(prev["RSI"])
        cond_volume_ok = vol_rel >= params["vol_rel_min"]
        cond_volume_strong = vol_rel >= params["vol_rel_strong"]
        cond_close_above_ema20 = price > ema20
        cond_ema20_up = float(last["EMA20"]) > float(prev["EMA20"])

        candle_range = float(last["High"] - last["Low"])
        if candle_range > 0:
            lower_wick = float(min(last["Open"], last["Close"]) - last["Low"])
            upper_wick = float(last["High"] - max(last["Open"], last["Close"]))
            cond_lower_wick = lower_wick > upper_wick
        else:
            cond_lower_wick = False

        cond_risk_ok = risk_pct <= params["max_risk_pct"] if not np.isnan(risk_pct) else False
        cond_tp_above_entry = tp1 > price
        cond_rr_ok = rr_tp1 >= params["min_rr_required"] if not np.isnan(rr_tp1) else False

        conditions = {
            "Tendencia aceptable": cond_trend,
            "Pullback cerca EMA20": cond_pullback_zone,
            "No rota bajo EMA20": cond_not_broken,
            "Rebote confirmado": cond_rebound,
            "RSI saludable": cond_rsi_zone,
            "RSI subiendo": cond_rsi_up,
            "Volumen aceptable": cond_volume_ok,
            "Cierre sobre EMA20": cond_close_above_ema20,
            "EMA20 subiendo": cond_ema20_up,
            "Mecha inferior/rechazo": cond_lower_wick,
            "Riesgo aceptable": cond_risk_ok,
            "TP sobre entrada": cond_tp_above_entry,
            "R/R minimo": cond_rr_ok,
        }

        score = int(sum(conditions.values()))

        entrada_valida = (
            score >= 10
            and cond_trend
            and cond_rebound
            and cond_rsi_zone
            and cond_rsi_up
            and cond_volume_ok
            and cond_risk_ok
            and cond_tp_above_entry
            and cond_rr_ok
        )

        setup_observacion = score >= 8 and not entrada_valida

        if entrada_valida:
            estado = "COMPRA CONFIRMADA"
        elif setup_observacion:
            estado = "OBSERVAR"
        else:
            estado = "NO ENTRAR"

        return {
            "Ticker": ticker,
            "Precio": round(price, 2),
            "RSI": round(rsi_val, 2),
            "ATR%": round(atr_pct, 2),
            "VolRel": round(vol_rel, 2),
            "VolFuerte": cond_volume_strong,
            "Score": score,
            "Estado": estado,
            "Entrada": round(price, 2) if entrada_valida else "",
            "SL": round(sl, 2) if entrada_valida else "",
            "TP1": round(tp1, 2) if entrada_valida else "",
            "Riesgo%": round(risk_pct, 2) if not np.isnan(risk_pct) else "",
            "Ganancia TP1%": round(reward_pct_tp1, 2) if not np.isnan(reward_pct_tp1) else "",
            "R/R": round(rr_tp1, 2) if not np.isnan(rr_tp1) else "",
            "Tendencia": cond_trend,
            "Pullback": cond_pullback_zone,
            "Rebote": cond_rebound,
            "RSI OK": cond_rsi_zone,
            "RSI sube": cond_rsi_up,
            "Volumen OK": cond_volume_ok,
            "Riesgo OK": cond_risk_ok,
            "TP OK": cond_tp_above_entry,
            "RR OK": cond_rr_ok,
        }

    except Exception as e:
        print(f"Error tecnico en {ticker}: {e}")
        return None


def scan_technical(tickers: list[str], params: dict, label: str) -> pd.DataFrame:
    resultados = []

    print(f"\n==============================")
    print(f"SCANNER TECNICO: {label}")
    print(f"==============================")

    for ticker in tickers:
        print(f"Analizando tecnico: {ticker}")
        result = analyze_ticker(ticker, params)
        if result is not None:
            resultados.append(result)

    df = pd.DataFrame(resultados)

    if df.empty:
        print(f"No hubo resultados tecnicos para {label}")
        return df

    df["R/R_num"] = pd.to_numeric(df["R/R"], errors="coerce").fillna(-999)
    df["Riesgo_num"] = pd.to_numeric(df["Riesgo%"], errors="coerce").fillna(999)

    df = df.sort_values(
        by=["Score", "R/R_num", "Riesgo_num"],
        ascending=[False, False, True],
    )

    df.drop(columns=["R/R_num", "Riesgo_num"], inplace=True)
    return df


# ============================================================
# FUNCIONES NOTICIAS
# ============================================================

def get_google_news(company_name: str, ticker: str, days: int = 30) -> pd.DataFrame:
    query = f'"{company_name}" OR "{ticker}" stock'
    encoded_query = quote(query)
    url = f"https://news.google.com/rss/search?q={encoded_query}&hl=en-US&gl=US&ceid=US:en"

    feed = feedparser.parse(url)
    news = []
    cutoff = datetime.utcnow() - timedelta(days=days)

    for entry in feed.entries:
        published = None

        if hasattr(entry, "published_parsed") and entry.published_parsed:
            published = datetime(*entry.published_parsed[:6])

        if published is None or published < cutoff:
            continue

        title = entry.get("title", "")
        link = entry.get("link", "")
        source = entry.get("source", {}).get("title", "Unknown")

        news.append({
            "Ticker": ticker,
            "Empresa": company_name,
            "Fecha": published,
            "Titulo": title,
            "Fuente": source,
            "Link": link,
        })

    return pd.DataFrame(news)


def classify_news(title: str) -> tuple[str, str, int]:
    text = title.lower()
    sentiment_polarity = TextBlob(title).sentiment.polarity

    keyword_score = 0

    for word in positive_keywords:
        if word.lower() in text:
            keyword_score += 1

    for word in negative_keywords:
        if word.lower() in text:
            keyword_score -= 1

    impact = "Bajo"
    impact_score = 1

    for word in high_impact_keywords:
        if word.lower() in text:
            impact = "Alto"
            impact_score = 3
            break

    if impact != "Alto" and abs(keyword_score) >= 1:
        impact = "Medio"
        impact_score = 2

    final_raw = keyword_score + sentiment_polarity

    if final_raw > 0.25:
        sentiment = "Positiva"
        score = impact_score
    elif final_raw < -0.25:
        sentiment = "Negativa"
        score = -impact_score
    else:
        sentiment = "Neutra"
        score = 0

    return sentiment, impact, score


def analyze_company_news(ticker: str, company_name: str) -> tuple[dict | None, pd.DataFrame | None]:
    try:
        df_news = get_google_news(company_name, ticker, days=30)

        if df_news.empty:
            return None, None

        classified = df_news["Titulo"].apply(classify_news)
        df_news["Sentimiento"] = classified.apply(lambda x: x[0])
        df_news["Impacto"] = classified.apply(lambda x: x[1])
        df_news["NewsScore"] = classified.apply(lambda x: x[2])

        now = datetime.utcnow()

        score_1d = df_news[df_news["Fecha"] >= now - timedelta(days=1)]["NewsScore"].sum()
        score_7d = df_news[df_news["Fecha"] >= now - timedelta(days=7)]["NewsScore"].sum()
        score_30d = df_news[df_news["Fecha"] >= now - timedelta(days=30)]["NewsScore"].sum()

        total_news_30d = len(df_news)
        positive_count = int((df_news["Sentimiento"] == "Positiva").sum())
        negative_count = int((df_news["Sentimiento"] == "Negativa").sum())
        neutral_count = int((df_news["Sentimiento"] == "Neutra").sum())
        high_impact_count = int((df_news["Impacto"] == "Alto").sum())

        if score_7d >= 8:
            lectura = "Muy positiva / posible catalizador fuerte"
        elif score_7d >= 3:
            lectura = "Positiva"
        elif score_7d <= -8:
            lectura = "Muy negativa / riesgo fuerte"
        elif score_7d <= -3:
            lectura = "Negativa"
        else:
            lectura = "Neutra / mixta"

        resumen = {
            "Ticker": ticker,
            "Empresa": company_name,
            "NewsScore_24h": score_1d,
            "NewsScore_7d": score_7d,
            "NewsScore_30d": score_30d,
            "Noticias_30d": total_news_30d,
            "Positivas": positive_count,
            "Negativas": negative_count,
            "Neutras": neutral_count,
            "Alto_Impacto": high_impact_count,
            "Lectura": lectura,
        }

        return resumen, df_news

    except Exception as e:
        print(f"Error noticias en {ticker}: {e}")
        return None, None


def scan_news(companies: dict[str, str], label: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    resumenes = []
    todas_noticias = []

    print(f"\n==============================")
    print(f"SCANNER NOTICIAS: {label}")
    print(f"==============================")

    for ticker, company_name in companies.items():
        print(f"Analizando noticias: {ticker} - {company_name}")
        resumen, df_news = analyze_company_news(ticker, company_name)

        if resumen is not None and df_news is not None:
            resumenes.append(resumen)
            todas_noticias.append(df_news)

    df_resumen = pd.DataFrame(resumenes)

    if todas_noticias:
        df_all_news = pd.concat(todas_noticias, ignore_index=True)
    else:
        df_all_news = pd.DataFrame()

    if not df_resumen.empty:
        df_resumen = df_resumen.sort_values(
            by=["NewsScore_7d", "NewsScore_30d", "Alto_Impacto"],
            ascending=[False, False, False],
        )

    return df_resumen, df_all_news


# ============================================================
# CRUCES
# ============================================================

def cross_technical_news(df_tech: pd.DataFrame, df_news: pd.DataFrame, label: str) -> pd.DataFrame:
    if df_tech.empty or df_news.empty:
        return pd.DataFrame()

    top_tecnico = df_tech.copy()
    top_noticias = df_news.copy()

    top_tecnico["Ticker"] = top_tecnico["Ticker"].astype(str).str.upper().str.strip()
    top_noticias["Ticker"] = top_noticias["Ticker"].astype(str).str.upper().str.strip()

    top_tecnico["R/R_num"] = pd.to_numeric(top_tecnico["R/R"], errors="coerce").fillna(-999)
    top_tecnico["Riesgo_num"] = pd.to_numeric(top_tecnico["Riesgo%"], errors="coerce").fillna(999)

    top_tecnico = top_tecnico.sort_values(
        by=["Score", "R/R_num", "Riesgo_num"],
        ascending=[False, False, True],
    ).head(30)

    top_noticias = top_noticias.sort_values(
        by=["NewsScore_7d", "NewsScore_30d", "Alto_Impacto"],
        ascending=[False, False, False],
    ).head(30)

    df_cruce = pd.merge(
        top_tecnico.drop(columns=["R/R_num", "Riesgo_num"], errors="ignore"),
        top_noticias,
        on="Ticker",
        how="inner",
        suffixes=("_Tecnico", "_Noticias"),
    )

    if df_cruce.empty:
        return df_cruce

    df_cruce["Score_Total"] = (
        df_cruce["Score"] * 2
        + df_cruce["NewsScore_7d"] * 2
        + df_cruce["NewsScore_30d"] * 0.5
        + df_cruce["Alto_Impacto"] * 1
        + df_cruce["VolRel"]
    )

    df_cruce["Rank_Tecnico"] = df_cruce["Score"].rank(ascending=False)
    df_cruce["Rank_Noticias"] = df_cruce["NewsScore_7d"].rank(ascending=False)
    df_cruce["Universo"] = label

    df_cruce = df_cruce.sort_values(by="Score_Total", ascending=False)
    return df_cruce


def add_rsi_zone(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "RSI" not in df.columns:
        return df

    df = df.copy()
    df["RSI"] = pd.to_numeric(df["RSI"], errors="coerce")

    def clasificar_rsi(rsi):
        if pd.isna(rsi):
            return "N/A"
        elif rsi < 30:
            return "SOBREVENTA FUERTE"
        elif rsi < 40:
            return "SOBREVENTA"
        elif rsi <= 60:
            return "NEUTRO"
        elif rsi <= 70:
            return "SOBRECOMPRA"
        else:
            return "SOBRECOMPRA EXTREMA"

    df["Zona_RSI"] = df["RSI"].apply(clasificar_rsi)
    return df.sort_values(by="RSI", ascending=True)


# ============================================================
# EXCEL
# ============================================================

def autosize_excel(writer):
    for sheet_name in writer.sheets:
        ws = writer.sheets[sheet_name]
        for column_cells in ws.columns:
            length = 0
            col_letter = column_cells[0].column_letter
            for cell in column_cells:
                try:
                    value = str(cell.value) if cell.value is not None else ""
                    length = max(length, len(value))
                except Exception:
                    pass
            ws.column_dimensions[col_letter].width = min(length + 2, 60)


def write_sheet(writer, df: pd.DataFrame, sheet_name: str):
    if df is None or df.empty:
        pd.DataFrame({"Mensaje": ["Sin datos"]}).to_excel(writer, sheet_name=sheet_name[:31], index=False)
    else:
        df.to_excel(writer, sheet_name=sheet_name[:31], index=False)


def export_excel(
    df_tech_volatile,
    df_tech_large,
    df_news_volatile,
    df_all_news_volatile,
    df_news_large,
    df_all_news_large,
    df_cross_volatile,
    df_cross_large,
):
    df_cross_all = pd.concat(
        [df_cross_volatile, df_cross_large],
        ignore_index=True
    ) if not df_cross_volatile.empty or not df_cross_large.empty else pd.DataFrame()

    if not df_cross_all.empty:
        df_cross_all = df_cross_all.sort_values("Score_Total", ascending=False)

    df_rsi_volatile = add_rsi_zone(df_cross_volatile)
    df_rsi_large = add_rsi_zone(df_cross_large)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        write_sheet(writer, df_cross_all, "CRUCE_FINAL")
        write_sheet(writer, df_cross_volatile, "Cruce_Volatiles")
        write_sheet(writer, df_cross_large, "Cruce_Grandes")
        write_sheet(writer, df_rsi_volatile, "RSI_Cruce_Volatiles")
        write_sheet(writer, df_rsi_large, "RSI_Cruce_Grandes")

        write_sheet(writer, df_tech_volatile, "Tecnico_Volatiles")
        write_sheet(writer, df_tech_large, "Tecnico_Grandes")

        write_sheet(writer, df_news_volatile, "Noticias_Resumen_Volatiles")
        write_sheet(writer, df_news_large, "Noticias_Resumen_Grandes")

        write_sheet(writer, df_all_news_volatile, "Todas_Noticias_Volatiles")
        write_sheet(writer, df_all_news_large, "Todas_Noticias_Grandes")

        if not df_tech_volatile.empty:
            write_sheet(writer, df_tech_volatile[df_tech_volatile["Estado"] == "COMPRA CONFIRMADA"], "Compras_Confirmadas_Vol")
            write_sheet(writer, df_tech_volatile[df_tech_volatile["Estado"] == "OBSERVAR"], "Observacion_Vol")
            write_sheet(writer, df_tech_volatile.head(15), "Top15_Tecnico_Vol")

        if not df_tech_large.empty:
            write_sheet(writer, df_tech_large[df_tech_large["Estado"] == "COMPRA CONFIRMADA"], "Compras_Confirmadas_Grand")
            write_sheet(writer, df_tech_large[df_tech_large["Estado"] == "OBSERVAR"], "Observacion_Grand")
            write_sheet(writer, df_tech_large.head(15), "Top15_Tecnico_Grand")

        if not df_news_volatile.empty:
            write_sheet(writer, df_news_volatile.head(15), "Top_Noticias_Vol")
            write_sheet(writer, df_news_volatile.sort_values("NewsScore_7d", ascending=True).head(15), "Top_Negativas_Vol")

        if not df_news_large.empty:
            write_sheet(writer, df_news_large.head(15), "Top_Noticias_Grand")
            write_sheet(writer, df_news_large.sort_values("NewsScore_7d", ascending=True).head(15), "Top_Negativas_Grand")

        autosize_excel(writer)

    print(f"\nExcel creado: {OUTPUT_FILE}")
    return OUTPUT_FILE


# ============================================================
# EMAIL OPCIONAL
# ============================================================

def send_email_if_configured(file_path: str):
    smtp_host = os.getenv("SMTP_HOST")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_user = os.getenv("SMTP_USER")
    smtp_password = os.getenv("SMTP_PASSWORD")
    email_to = os.getenv("EMAIL_TO")

    if not all([smtp_host, smtp_user, smtp_password, email_to]):
        print("Email no configurado. Se omite envio por correo.")
        return

    msg = EmailMessage()
    msg["Subject"] = f"Radar financiero automatico - {RUN_DATE}"
    msg["From"] = smtp_user
    msg["To"] = email_to
    msg.set_content(
        "Adjunto el reporte automatico del radar financiero.\n\n"
        "Incluye tecnico, noticias, cruce final y ranking por RSI."
    )

    with open(file_path, "rb") as f:
        file_data = f.read()

    msg.add_attachment(
        file_data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=os.path.basename(file_path),
    )

    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.starttls()
        server.login(smtp_user, smtp_password)
        server.send_message(msg)

    print(f"Email enviado a: {email_to}")


# ============================================================
# MAIN
# ============================================================

def main():
    volatile_tickers = list(volatile_companies.keys())
    large_tickers = list(large_companies.keys())

    df_tech_volatile = scan_technical(volatile_tickers, PARAMS_VOLATILE, "VOLATILES")
    df_tech_large = scan_technical(large_tickers, PARAMS_LARGE, "GRANDES Y LIQUIDAS")

    df_news_volatile, df_all_news_volatile = scan_news(volatile_companies, "VOLATILES")
    df_news_large, df_all_news_large = scan_news(large_companies, "GRANDES Y LIQUIDAS")

    df_cross_volatile = cross_technical_news(df_tech_volatile, df_news_volatile, "VOLATILES")
    df_cross_large = cross_technical_news(df_tech_large, df_news_large, "GRANDES")

    output = export_excel(
        df_tech_volatile=df_tech_volatile,
        df_tech_large=df_tech_large,
        df_news_volatile=df_news_volatile,
        df_all_news_volatile=df_all_news_volatile,
        df_news_large=df_news_large,
        df_all_news_large=df_all_news_large,
        df_cross_volatile=df_cross_volatile,
        df_cross_large=df_cross_large,
    )

    send_email_if_configured(output)

    print("\nProceso terminado correctamente.")


if __name__ == "__main__":
    main()
