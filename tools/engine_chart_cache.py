"""Remove the priced example's portfolio series when the engine candidate starts empty."""

from lxml import etree

SUMMARY_CHART = 'xl/charts/chart1.xml'
_CHART = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
_VALUES = ('RiskFloor', 'RiskBand', 'PortfolioBalance', 'RiskMedian')


def _clear(series: etree._Element, role: str, kind: str, name: str) -> None:
    """Require one live, named source and drop only its optional point cache."""
    node, = series.findall(_CHART + role)
    ref, = node
    if ref.tag != _CHART + kind + 'Ref':
        raise ValueError(f'Expected the summary chart reference for {name}.')
    formula, = ref.findall(_CHART + 'f')
    if formula.text != f"'Report_Data'!RMChart{name}":
        raise ValueError(f'Unexpected summary chart source for {name}.')
    for cache in ref.findall(_CHART + kind + 'Cache'):
        ref.remove(cache)


def clear_summary(data: bytes) -> bytes:
    """Retain the chart's formulas, legends and axes without precomputing ages or amounts."""
    chart = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    for series, value in zip(chart.iter(_CHART + 'ser'), _VALUES, strict=True):
        _clear(series, 'cat', 'str', 'PortfolioAge')
        _clear(series, 'val', 'num', value)
    if any(chart.find('.//' + _CHART + tag) is not None for tag in ('numCache', 'strCache', 'pt')):
        raise ValueError('Unexpected point data in the summary chart.')
    return etree.tostring(chart, encoding='UTF-8', xml_declaration=True, standalone=True)
