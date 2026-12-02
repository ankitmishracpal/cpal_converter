"""Convert stage: raw files in any format -> standard CSVs. Run with convert.py."""
from . import cdc_wonder, dpd_crime, food_insecurity, hhs_snap, maternal_morbidity

# name of the drop folder under raw/  ->  the converter for it
CONVERTERS = {
    "cdc_wonder": cdc_wonder,
    "maternal_morbidity": maternal_morbidity,
    "hhs_snap": hhs_snap,
    "food_insecurity": food_insecurity,
    "dpd_crime": dpd_crime,
}
