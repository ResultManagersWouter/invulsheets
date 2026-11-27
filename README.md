# GISIB Werkboek Generator — README (NL)

Deze code genereert een Excel-werkboek vanuit OTL/asset-invulsheets (**Bomen**, **Beplantingen**, **Verhardingen**; **Water** kan later worden toegevoegd).
Het werkboek bevat o.a. bladen voor toelichting, invul, attribuuttabel, attributen-hiërarchie, domeinwaarden en variabelen.

Binnen één bronbestand kunnen meerdere assets staan, en die staan niet allemaal op hetzelfde niveau van de OTL-typering. Daarom is de mapping per asset vastgelegd (zie `mappings.py`). Het niveau is het getal in `OTLClass_subtype_N_prefLabel` waarop het asset als Objecttype staat:

| Bestand | Asset | Niveau |
|---|---|---|
| Verhardingen (`grijs`) | Verhardingsobject | 2 |
| Beplantingen (`groen`) | Groenobject, Terreindeel | 2 |
| Beplantingen (`groen`) | Sproeikop, Waterleiding, Beregeningsleiding, Druppelleiding, Elektrakabel, Bedieningspaneel, Beregeningskast, Pomp | 3 |
| Beplantingen (`groen`) | Vochtmeter | 4 |
| Bomen (`bomen`) | Boom | 3 |

Het niveau bepaalt welke kolom `Objecttype` wordt; de niveaus daaronder worden `Type`, `Type gedetailleerd` en `Type extra gedetailleerd`, voor zover het bestand die niveaus heeft (tot en met niveau 5). Assets zonder typering onder zich (de beregeningsonderdelen en Vochtmeter) krijgen een mapping met alleen het Objecttype (`mapping_attrs_niveau_3_alleen_objecttype`, `mapping_attrs_niveau_4_alleen_objecttype`). Elke waarde in `assets.py` is een Objecttype in de invulsheet.

## 📁 Benodigde invoer
Je hebt de volgende Excel-bestanden (invulsheets/bronnen) nodig:
- **Bomen** (OTL-export met GISIB-mapping)
- **Beplantingen** (idem)
- **Verhardingen** (idem)
- *(optioneel, later)* **Water**

Elk bestand bevat minimaal de bladen:
- `Objecttypen` (taxonomie per objecttype)
- `OTL Objecttypen Eigenschappen` (attribuutselectie per typering)
- `OTL Enumeratietype` (enumeraties/domeinwaarden)

> Let op: bladnamen zijn hoofdletter- en spatiegevoelig. Gebruik exact dezelfde namen.

## 🧱 Module-overzicht
- `assets.py` — definieert `Assets` (bijv. `BOOM`, `GROENOBJECT`, `VERHARDINGSOBJECT`, `TERREINDEEL`, `SPROEIKOP`, `VOCHTMETER`, `POMP`).
- `attributes.py` — maakt attribuuttabellen per asset:
  - `_read_attributes(filepath, sheet_name)` (privé, leest het attribuutblad van 1 bestand)
  - `_attributes_per_typering(otl_data, asset, mapping)` (privé, 1 asset met zijn eigen mapping)
  - `create_attributes_per_typering(filepaths, mappings, sheet_name, objecttypen_otl)` (geneste loop: per bestand, dan per asset; alles wordt gecombineerd)
- `domain_values.py` — bouwt domeinwaarden (enumeraties) per asset naast elkaar:
  - `_domain_values(filepath, asset, sheet_name)` (privé, 1 bestand)
  - `create_domain_values(filepaths, assets_by_key, sheet_name, include)`
- `type_taxonomy.py` — leest de taxonomie (`create_overview_taxonomy`) en maakt daarvan de hiërarchische **objecttype-tabel** (`create_type_table`) met tolerante kolomnaam-detectie en null-normalisatie. Assets zonder eigen GISIB-objecttype krijgen hun naam uit `assets.py`.
- `output_sheet.py` — Excel-hulpfuncties en `build_workbook_minimal(...)` voor de outputbladen.
- `output_sheetnames.py` — `SHEETS_OUT` (Enum) met vaste bladnamen.
- `toelichting_invulsheet.py` — `build_intro_text(...)` voor de Toelichting.
- `mappings.py` — geneste kolom-mappings: per bestand een mapping per asset (welke kolommen worden gelezen/hernomen), met één mapping per niveau (`mapping_attrs_niveau_2`, `mapping_attrs_niveau_3`) en voor assets zonder typering een mapping met alleen het Objecttype (`mapping_attrs_niveau_3_alleen_objecttype`, `mapping_attrs_niveau_4_alleen_objecttype`).
- `utils.py` — algemene hulpfuncties.
- `main.py` — voorbeeld/entrypoint dat de volledige pipeline aanroept.

## 🔧 Installatie
1. Gebruik **Python 3.10+**.
2. (Aanbevolen) Maak een virtual environment.
3. Installeer afhankelijkheden, bijv.:
   ```bash
   pip install pandas openpyxl numpy python-dotenv
   ```
   of via `requirements.txt` (als aanwezig):
   ```bash
   pip install -r requirements.txt
   ```

## ⚙️ Configuratie
Je kunt paden hardcoden of via `.env` aanleveren.

**Voorbeeld `.env`** (optioneel):
```env
FP_BOMEN=/pad/naar/bomen.xlsx
FP_BEPLANTING=/pad/naar/beplantingen.xlsx
FP_VERHARDING=/pad/naar/verhardingen.xlsx
```

**Voorbeeld in code:**
```python
filepaths = {
    "bomen": "/data/bomen.xlsx",
    "groen": "/data/beplantingen.xlsx",
    "grijs": "/data/verhardingen.xlsx",
    # "water": "/data/water.xlsx",   # later
}

from assets import Assets
assets_by_key = {
    "grijs": Assets.VERHARDINGSOBJECT.value,
    "groen": Assets.GROENOBJECT.value,
    "bomen": Assets.BOOM.value,
    # "water": Assets.WATER.value,   # later
}
```

## ▶️ Gebruik (typische flow)
```python
from assets import Assets
from attributes import create_attributes_per_typering
from domain_values import create_domain_values
from type_taxonomy import create_overview_taxonomy, create_type_table
from output_sheet import build_workbook_minimal
from mappings import maps  # geneste mapping: per bestand, per asset

objecttypen_otl = [o.value for o in Assets]

# 1) Paden
filepaths = {
    "bomen": "/data/bomen.xlsx",
    "groen": "/data/beplantingen.xlsx",
    "grijs": "/data/verhardingen.xlsx",
}

# 2) Attribuuttabel (samengevoegd over bestanden en assets)
attribuuttabel = create_attributes_per_typering(
    filepaths=filepaths,
    mappings=maps,
    sheet_name="OTL Objecttypen Eigenschappen",
    objecttypen_otl=objecttypen_otl,
)

# 3) Objecttype-hiërarchie (voor blad Type Taxonomie)
objecttypen_overview = create_overview_taxonomy(
    filepaths=filepaths, sheet_name="Objecttypen", objecttypen_otl=objecttypen_otl
)
objecttype_tabel = create_type_table(objecten_overview=objecttypen_overview)

# 4) Domeinwaarden
assets_by_key = {
    "grijs": Assets.VERHARDINGSOBJECT.value,
    "groen": Assets.GROENOBJECT.value,
    "bomen": Assets.BOOM.value,
}
domein_waarden = create_domain_values(
    filepaths=filepaths,
    assets_by_key=assets_by_key,
    include=["grijs", "groen", "bomen"],
    sheet_name="OTL Enumeratietype",
)

# 5) Kolommen voor het blad Domeinwaarden; ontbreken ze, dan worden alle kolommen geschreven
columns = ["Objecttype", "Type", "Type gedetailleerd", "Type extra gedetailleerd"]

# 6) Workbook schrijven
output_path = "/data/werkboek.xlsx"
build_workbook_minimal(
    objecttype_tabel=objecttype_tabel,
    attribuuttabel=attribuuttabel,
    domein_waarden=domein_waarden,
    columns=columns,
    output_path=output_path,
    fp_bomen=filepaths["bomen"],
    fp_beplanting=filepaths["groen"],
    fp_verharding=filepaths["grijs"],
    invul_data_rows=100,
)
print(f"Gereed: {output_path}")
```

## ➕ Asset toevoegen
**In een bestaand bestand** (zoals de beregeningsonderdelen in Beplantingen):
1. Zoek in het blad `OTL Objecttypen Eigenschappen` op welk niveau (`OTLClass_subtype_N_prefLabel`) het asset staat.
2. Voeg het asset toe aan `Assets` in `assets.py`.
3. Voeg het asset in `mappings.py` toe onder het juiste bestand, met de mapping van dat niveau. Heeft het asset geen typering onder zich, gebruik dan de mapping met alleen het Objecttype (bijv. `Assets.SPROEIKOP.value: mapping_attrs_niveau_3_alleen_objecttype`).
4. De keuzelijst Objecttype komt uit het blad `Objecttypen` en gebruikt de namen uit `assets.py`. Heeft een asset daar geen eigen GISIB-objecttype (de kolom `ExternalObjecttype_prefLabel` is leeg, of GISIB kent het alleen als type onder een ander objecttype, zoals Bedieningspaneel onder Onderdeel), dan neemt `type_taxonomy.py` de OTL-naam (`OTLClass_prefLabel`) als Objecttype, zonder Type, Type gedetailleerd of Type extra gedetailleerd. Zo sluit de sleutel in de Invulsheet aan op de kolom in de attribuuttabel.
5. Domeinwaarden worden per bestand gemaakt en krijgen het voorvoegsel van het hoofdasset (bij Beplantingen `Groenobject_`). Neem het asset daarom op in de hulpkolom J van de Invulsheet (zie `README_making_invulsheet.md`, stap 5.5).

**Water (later):**
1. Voeg `WATER` toe aan `Assets` in `assets.py`.
2. Voeg in `mappings.py` een bestand `"water"` toe met per asset de mapping van het juiste niveau.
3. Neem `"water"` op in `filepaths` en `assets_by_key` (in `main.py`).
4. Lever het Water-bestand (met juiste bladnamen) aan.

## ✅ Outputbladen
- **Toelichting invulsheet** — gegenereerde tekst met OTL-versies en instructies.
- **Invulsheet** — lege tabel `InvulTabel` met kolommen:
  `CAD-ID`, `GISIB-ID`, `Bewerkingscode`, `Objecttype`, `Type`, `Type gedetailleerd`, `Type extra gedetailleerd`.
- **Attributen** — attribuuttabel `Attribuuttabel` (met index), één kolom per combinatie van objecttype en typering.
- **Type Taxonomie** — `objecttype_tabel` als `Taxonomie_tabel`, kolomgewijs aflopend gesorteerd (NaN onderaan).
- **Domeinwaarden** — per asset naast elkaar geplaatste enumeraties; gevraagde kolommen of, als die ontbreken, alle beschikbare kolommen.
- **Variabelen** — kolom **Bewerkingscode** met waarden:
  `Nieuw`, `Verwijderen`, `Aanpassen`, `Instant laten`.

## 🛠️ Troubleshooting
- Controleer bladnamen exact (`OTL Objecttypen Eigenschappen`, `OTL Enumeratietype`).
- Lege **Domeinwaarden**? Dan misten waarschijnlijk kolommen — er is een fallback om **alle** kolommen te schrijven; check je `columns` parameter.
- Pas `mappings.py` aan als bronkolommen afwijken.
- Zet `invul_data_rows` (parameter van `build_workbook_minimal`) naar wens.

## 📜 Licentie
Interne/werkproject—kies zelf een licentie indien nodig.
