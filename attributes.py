import pandas as pd
def _read_attributes(filepath: str, sheet_name: str = "OTL Objecttypen Eigenschappen") -> pd.DataFrame:
    """Read the attribute sheet of a single Excel file."""
    xls = pd.ExcelFile(filepath)
    assert sheet_name in xls.sheet_names, f"{sheet_name} not found in {filepath}"
    return pd.read_excel(xls, sheet_name=sheet_name)


def _attributes_per_typering(otl_data: pd.DataFrame, asset: str, mapping: dict) -> pd.DataFrame:
    """Filter attributes for a single asset, using the mapping of that asset."""
    columns = list(mapping.keys())
    df = (
        otl_data.loc[:, columns]
        .rename(columns=mapping)
        .loc[lambda d: d.Demarcatie == "Aannemer"]
        .loc[lambda d: d.Objecttype == asset]
        .loc[lambda d: d.OTLProperty_prefLabel != "Heeft document"]
        .drop(columns=["Demarcatie"])
    )
    return df


def create_attributes_per_typering(filepaths: dict, mappings: dict, sheet_name: str, objecttypen_otl=None) -> pd.DataFrame:
    """
    Combines attributes per typering from multiple Excel files.

    Parameters
    ----------
    filepaths : dict
        Dictionary with keys like 'grijs', 'groen', 'bomen', etc.
    mappings : dict
        Nested dictionary with per key in filepaths a mapping per asset
        (e.g. {'bomen': {'Boom': mapping_attrs_niveau_3}, 'groen': {'Groenobject': mapping_attrs_niveau_2, ...}, ...}).
    sheet_name : str, optional
        Excel sheet to read, by default "OTL Objecttypen Eigenschappen".
    objecttypen_otl : list, optional
        If provided, filters the resulting DataFrame to only include those Objecttypes.
    """
    dfs = []
    for key, fp in filepaths.items():
        if key not in mappings:  # only process if a mapping is defined
            continue
        otl_data = _read_attributes(filepath=fp, sheet_name=sheet_name)
        for asset, mapping in mappings[key].items():
            dfs.append(_attributes_per_typering(otl_data=otl_data, asset=asset, mapping=mapping))

    combined = pd.concat(dfs, ignore_index=True)
    if objecttypen_otl is not None:
        combined = combined.loc[lambda d: d.Objecttype.isin(objecttypen_otl)]

    cols = [
        "Objecttype",
        "Type",
        "Type gedetailleerd",
        "Type extra gedetailleerd",
    ]

    combined = combined.assign(
        sleutel=lambda d: d[cols].agg(lambda s: ",".join(s.astype(str)), axis=1)
    )
    # remove literal 'nan' and collapse extra commas, trim edges
    combined["sleutel"] = (
        combined["sleutel"]
        .str.replace("nan", "", regex=False)
    )
    tabel = pd.crosstab(combined.OTLProperty_prefLabel, combined.sleutel,
                        dropna=False)

    return tabel
