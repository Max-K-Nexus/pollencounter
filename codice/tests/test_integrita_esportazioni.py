"""Regressioni verificate sui documenti salvati e riaperti."""
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl

import dominio
import esportatori as exp
import sessione

LUNEDI = datetime(2026, 2, 9)


def lettura(graminee, alternaria=0, lunedi=LUNEDI):
    settimana = sessione.Settimana(lunedi)
    settimana.inserisci(1, "24", graminee)
    if alternaria:
        settimana.inserisci(1, "48", alternaria)
    return settimana


class TestAnnuale(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.cartella = Path(tmp.name)
        self.path, _ = exp.esporta_riepilogo_annuale(lettura(10, 4), self.cartella)

    def apri(self):
        wb = openpyxl.load_workbook(self.path)
        self.addCleanup(wb.close)
        return wb

    def aggiorna(self, settimana, scelta):
        _, n = exp.esporta_riepilogo_annuale(
            settimana, self.cartella, scegli_duplicati=lambda data: scelta)
        return n

    def test_somma_con_specie_diverse(self):
        s = lettura(2)
        self.assertEqual(self.aggiorna(s, "c"), 1)
        wb = self.apri()
        dati = wb["Dati 2026"]
        self.assertEqual((dati["Y4"].value, dati["AX4"].value), (12, 4))
        self.assertEqual((wb["W07"]["B28"].value, wb["W07"]["B53"].value), (12, 4))
        self.assertEqual(s.conteggi["24"][0], 2)

    def test_annulla_non_riscrive_neppure_il_foglio_settimanale(self):
        prima = self.path.read_bytes()
        self.assertEqual(self.aggiorna(lettura(2), "annulla"), 0)
        self.assertTrue(self.path.read_bytes() == prima, "File modificato dopo Annulla")

    def test_annulla_duplicato_ma_aggiunge_giorno_nuovo(self):
        s = lettura(2)
        s.inserisci(2, "24", 8)
        self.assertEqual(self.aggiorna(s, "annulla"), 1)
        wb = self.apri()
        self.assertEqual(wb["Dati 2026"]["Y5"].value, 8)
        self.assertEqual(wb["W07"]["B28"].value, 10)
        self.assertEqual(wb["W07"]["C28"].value, 8)
        self.assertEqual(wb["W07"]["I28"].value, 18)

    def test_aggiunta_parziale_non_cancella_giorni_assenti(self):
        s = sessione.Settimana(LUNEDI)
        s.inserisci(2, "24", 3)
        self.aggiorna(s, "a")
        wb = self.apri()
        self.assertEqual(wb["W07"]["B53"].value, 4)
        self.assertEqual(wb["W07"]["C28"].value, 3)

    def test_nuova_riga_conserva_le_due_letture(self):
        self.aggiorna(lettura(2), "b")
        wb = self.apri()
        self.assertEqual(wb["Dati 2026"]["Y4"].value, 10)
        self.assertEqual(wb["Dati 2026"]["Y5"].value, 2)
        self.assertEqual(wb["Calendario"]["B28"].value, "='Dati 2026'!CI4")
        self.assertEqual(wb["Calendario"]["C28"].value, "='Dati 2026'!CI5")
        self.assertEqual(wb["W07"]["B28"].value, 2)

    def test_nuova_riga_resta_visibile_dopo_un_aggiornamento_parziale(self):
        self.aggiorna(lettura(2), "b")
        s = sessione.Settimana(LUNEDI)
        s.inserisci(3, "24", 8)
        self.aggiorna(s, "a")
        self.assertEqual(self.apri()["W07"]["B28"].value, 2)

    def test_date_native_di_excel_non_creano_duplicati(self):
        wb = self.apri()
        wb["Dati 2026"]["A4"] = LUNEDI
        wb["Calendario"]["B3"] = LUNEDI
        wb.save(self.path)
        self.aggiorna(lettura(2), "c")
        wb = self.apri()
        self.assertEqual(wb["Dati 2026"]["Y4"].value, 12)
        self.assertIsNone(wb["Dati 2026"]["A5"].value)
        self.assertIsNone(wb["Calendario"]["C3"].value)

    def test_scelta_indipendente_per_giorno(self):
        s = lettura(2)
        s.inserisci(2, "24", 3)
        self.aggiorna(s, "a")
        scelte = {"09/02/2026": "annulla", "10/02/2026": "c"}
        _, n = exp.esporta_riepilogo_annuale(s, self.cartella, scelte.__getitem__)
        self.assertEqual(n, 1)
        wb = self.apri()
        self.assertEqual(wb["W07"]["B28"].value, 2)
        self.assertEqual(wb["W07"]["C28"].value, 6)

    def test_annuale_bloccato_non_viene_alterato(self):
        prima = self.path.read_bytes()
        with patch("os.replace", side_effect=PermissionError("file aperto")):
            with self.assertRaises(PermissionError):
                self.aggiorna(lettura(2), "a")
        self.assertTrue(self.path.read_bytes() == prima)
        self.assertEqual(list(self.cartella.iterdir()), [self.path])

    def test_azzeramento_esplicito_anche_dopo_riapertura(self):
        s = lettura(10, 4)
        s.correggi(1, "24", 0)
        s.correggi(1, "48", 0)
        path = exp.esporta_xlsx(s, self.cartella / "prova.xlsx")
        riaperta = sessione.carica_da_xlsx(path)
        self.assertEqual(self.aggiorna(riaperta, "a"), 0)
        self.assertEqual(self.apri()["Dati 2026"]["Y4"].value, 10)
        _, n = exp.esporta_riepilogo_annuale(
            riaperta, self.cartella, conferma_azzeramento=lambda data: data == "09/02/2026")
        self.assertEqual(n, 1)
        wb = self.apri()
        self.assertIsNone(wb["Dati 2026"]["Y4"].value)
        self.assertIsNone(wb["Dati 2026"]["AX4"].value)
        self.assertIsNone(wb["W07"]["B28"].value)

    def test_nota_e_giorno_vuoto_non_sono_rettifiche(self):
        s = sessione.Settimana(LUNEDI)
        s.aggiungi_nota(1, "CORREZIONE 10->0")
        _, n = exp.esporta_riepilogo_annuale(s, self.cartella, conferma_azzeramento=self.fail)
        self.assertEqual(n, 0)
        self.assertEqual(self.apri()["Dati 2026"]["Y4"].value, 10)

    def test_calendario_attivo_non_diventa_il_foglio_dati(self):
        wb = self.apri()
        wb.active = wb["Calendario"]
        wb.save(self.path)
        self.aggiorna(lettura(3, lunedi=datetime(2026, 2, 16)), "a")
        wb = self.apri()
        self.assertEqual(wb["Dati 2026"]["Y5"].value, 3)
        self.assertEqual(wb["Calendario"]["C28"].value, "='Dati 2026'!CI5")
        self.assertIsNone(wb["Calendario"]["DS1"].value)

    def test_struttura_errata_non_viene_sovrascritta(self):
        wb = self.apri()
        wb["Dati 2026"]["A3"] = "Altra tabella"
        wb.save(self.path)
        prima = self.path.read_bytes()
        with self.assertRaises(ValueError):
            self.aggiorna(lettura(2), "a")
        self.assertTrue(self.path.read_bytes() == prima)

    def test_due_settimane_iso_01_nello_stesso_anno(self):
        gennaio, dicembre = datetime(2024, 1, 1), datetime(2024, 12, 30)
        for data, n in [(gennaio, 5), (dicembre, 6), (dicembre, 7), (gennaio, 8)]:
            path, _ = exp.esporta_riepilogo_annuale(lettura(n, lunedi=data), self.cartella)
        wb = openpyxl.load_workbook(path)
        self.addCleanup(wb.close)
        settimane = [ws for ws in wb if ws.title.startswith("W01")]
        self.assertEqual(len(settimane), 2)
        self.assertEqual({ws["B28"].value for ws in settimane}, {7, 8})


class TestBollettino(unittest.TestCase):
    def test_media_da_totale_grezzo_come_nel_template(self):
        riga, = dominio.righe_bollettino({"24": [34] * 5 + [0, 0]}, 0.41, {})
        self.assertEqual(riga.concentrazioni[0], 13.9)
        self.assertEqual(riga.media, 10.0)
        self.assertEqual(riga.livello_media, "media")

    def test_mezzo_decimale_come_round_excel(self):
        self.assertEqual(dominio.concentrazione(5, 0.45), 2.3)
        riga, = dominio.righe_bollettino({"24": [5] * 7}, 0.45, {})
        self.assertEqual(riga.media, 2.3)

    @unittest.skipIf(exp._docx_module is None, "python-docx non installato")
    def test_colore_media_in_entrambi_i_bollettini_word(self):
        from docx import Document
        from docx.oxml.ns import qn

        s = sessione.Settimana(LUNEDI, fattore=0.41)
        for g in range(1, 6):
            s.inserisci(g, "24", 34)
        with tempfile.TemporaryDirectory() as tmp:
            docs = exp.genera_bollettini_word(s, tmp)
            self.assertEqual(len(docs), 2)
            for path in docs:
                media = Document(path).tables[0].cell(1, 8)
                colore = media._tc.xpath(".//w:shd")[0].get(qn("w:fill"))
                self.assertEqual(colore, dominio.LIVELLO_COLORE_WORD["media"])

    def test_errore_di_scrittura_conserva_il_file_precedente(self):
        def scrittura_interrotta(wb, path):
            Path(path).write_bytes(b"parziale")
            raise OSError("Disco pieno")

        with tempfile.TemporaryDirectory() as tmp:
            path = exp.esporta_xlsx(lettura(10), Path(tmp) / "prova.xlsx")
            prima = path.read_bytes()
            with patch.object(openpyxl.Workbook, "save", scrittura_interrotta):
                with self.assertRaises(OSError):
                    exp.esporta_xlsx(lettura(2), path)
            self.assertTrue(path.read_bytes() == prima)
            self.assertEqual(list(Path(tmp).iterdir()), [path])
