"""Dnevnik aplikacije. Svi moduli pišu ovako:

    from applog import log
    log.info("Konvertujem %s", path)
    log.exception("Neuspela konverzija")   # unutar except bloka

Za sada samo standardni logging bez fajla; pravi dnevnik u fajlu dolazi kasnije.
"""

import logging

log = logging.getLogger("konverter")
log.addHandler(logging.NullHandler())
