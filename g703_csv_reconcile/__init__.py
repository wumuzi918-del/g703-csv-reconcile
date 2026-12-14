"""QGIS Plugin entry point for G703 CSV & Attribute Table Reconciler."""


def classFactory(iface):
    from .plugin import G703CsvReconcilePlugin
    return G703CsvReconcilePlugin(iface)
