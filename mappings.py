from assets import Assets

# mapping per niveau: het getal is het OTLClass_subtype niveau waarop het asset als Objecttype staat
mapping_attrs_niveau_2 = {
    "OTLClass_subtype_2_prefLabel": "Objecttype",
    "OTLClass_subtype_3_prefLabel": "Type",
    "OTLClass_subtype_4_prefLabel": "Type gedetailleerd",
    "OTLClass_subtype_5_prefLabel": "Type extra gedetailleerd",
    "OTLProperty_prefLabel": "OTLProperty_prefLabel",
    "Demarcatie": "Demarcatie",
}

mapping_attrs_niveau_3 = {
    "OTLClass_subtype_3_prefLabel": "Objecttype",
    "OTLClass_subtype_4_prefLabel": "Type",
    "OTLClass_subtype_5_prefLabel": "Type gedetailleerd",
    "OTLProperty_prefLabel": "OTLProperty_prefLabel",
    "OTLClass_subtype_2_prefLabel": "OTLClass_subtype_2_prefLabel",
    "Demarcatie": "Demarcatie",
}

# assets zonder Type, Type gedetailleerd en Type extra gedetailleerd: alleen het Objecttype
mapping_attrs_niveau_3_alleen_objecttype = {
    "OTLClass_subtype_3_prefLabel": "Objecttype",
    "OTLProperty_prefLabel": "OTLProperty_prefLabel",
    "Demarcatie": "Demarcatie",
}

mapping_attrs_niveau_4_alleen_objecttype = {
    "OTLClass_subtype_4_prefLabel": "Objecttype",
    "OTLProperty_prefLabel": "OTLProperty_prefLabel",
    "Demarcatie": "Demarcatie",
}


# per bestand een mapping per asset
maps = {
    "grijs": {
        Assets.VERHARDINGSOBJECT.value: mapping_attrs_niveau_2,
    },
    "groen": {
        Assets.GROENOBJECT.value: mapping_attrs_niveau_2,
        Assets.TERREINDEEL.value: mapping_attrs_niveau_2,
        Assets.SPROEIKOP.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.VOCHTMETER.value: mapping_attrs_niveau_4_alleen_objecttype,
        Assets.WATERLEIDING.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.BEREGENINGSLEIDING.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.DRUPPELLEIDING.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.ELEKTRAKABEL.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.BEDIENINGSPANEEL.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.BEREGENINGSKAST.value: mapping_attrs_niveau_3_alleen_objecttype,
        Assets.POMP.value: mapping_attrs_niveau_3_alleen_objecttype,
    },
    "bomen": {
        Assets.BOOM.value: mapping_attrs_niveau_3,
    },
    # "water": {Assets.WATER.value: mapping_attrs_water}  # optional, if you have one
}
