import pandas as pd

def _parse_fecha_cerrada(col):
    s = col.astype(str).str.strip()

    # ISO: 2026-01-05
    iso_mask = s.str.contains("-", regex=False)
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")

    out.loc[iso_mask] = pd.to_datetime(
        s.loc[iso_mask],
        format="%Y-%m-%d",
        errors="coerce"
    )

    # LATAM: 05/01/2026
    out.loc[~iso_mask] = pd.to_datetime(
        s.loc[~iso_mask],
        format="%d/%m/%Y",
        errors="coerce"
    )

    return out


def cargar_datos(ruta_csv):
    df = pd.read_csv(ruta_csv, encoding="latin1")
    df.columns = df.columns.str.strip()

    # Columnas de "Tarjeta de tiempo"
    df = df[[
        "No. de Usuario",
        "Nombre",
        "Apellido",
        "Fecha",
        "Hora de checadas",
        "Hora de Checada"
    ]].copy()

    # Fecha
    df["Fecha"] = _parse_fecha_cerrada(df["Fecha"])
    df = df.dropna(subset=["Fecha"])
    df["Fecha"] = df["Fecha"].dt.date  # solo fecha

    # Checadas numéricas
    df["Hora de checadas"] = pd.to_numeric(df["Hora de checadas"], errors="coerce").fillna(0).astype(int)

    return df


def resumen_diario(df, checadas_requeridas=4):
    # El reporte ya viene por día
    diario = df.rename(columns={
        "Hora de checadas": "checadas",
        "Hora de Checada": "detalle_horas"
    }).copy()

    diario["dia_valido"] = diario["checadas"] >= int(checadas_requeridas)
    diario = diario.sort_values(["No. de Usuario", "Fecha"])
    return diario


def premio_semanal(diario, dias_validos_requeridos=5):
    semanal = (
        diario
        .groupby(["No. de Usuario", "Nombre", "Apellido"])["dia_valido"]
        .sum()
        .reset_index(name="dias_validos")
    )
    semanal["premio"] = semanal["dias_validos"] >= int(dias_validos_requeridos)
    return semanal
