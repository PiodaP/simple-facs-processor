from enum import StrEnum


class AllowedStatistics(StrEnum):
    MEAN = "Mean"
    MEDIAN = "Median"
    GEOMEAN = "GeoMean"
    PERCENT_PARENT = "% Parent"
    PERCENT_TOTAL = "% Total"
    PERCENT_GRANDPARENT = "% Grandparent"
    COUNT = "Count"
    RCV = "rCV"
    RSD = "rSD"
    CV = "CV"
    SD = "SD"
