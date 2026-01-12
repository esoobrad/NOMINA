def evaluar(df):
    df["viable_premio"] = df["total_checadas"] == 4
    df["motivo"] = df["viable_premio"].apply(
        lambda x: "" if x else "Falta checada"
    )
    return df
