"""Verifica il recupero del journal anche dopo una seconda interruzione."""
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl

import sessione


class TestRecupero(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.cartella = Path(tmp.name)
        self.path = self.cartella / "~sessione_09-02-2026.jsonl"
        self.s = sessione.Settimana(datetime(2026, 2, 9))
        j = sessione.Journal(self.path)
        j.avvia(self.s)
        self.s.inserisci(1, "24", 10, journal=j)
        j.chiudi()

    def test_recupero_troncamento_utf8_con_copia_e_seconda_ripresa(self):
        originale = self.path.read_bytes() + b'{"t":"nota","testo":"caff\xc3'
        self.path.write_bytes(originale)
        self.assertEqual(sessione.recupera_sessioni(self.cartella)[0][1]["n_operazioni"], 1)
        s = sessione.ripristina_da_journal(self.path)
        self.assertEqual(s.totale_giorno(1), 10)
        self.assertEqual(self.path.read_bytes(), originale)
        j = sessione.Journal.riprendi(self.path)
        try:
            self.assertEqual(j.backup.read_bytes(), originale)
            s.inserisci(1, "48", 2, journal=j)
        finally:
            j.chiudi()
        self.assertEqual(sessione.ripristina_da_journal(self.path).conteggi, s.conteggi)
        self.assertEqual(len(sessione.recupera_sessioni(self.cartella)), 1)

    def test_backup_fallito_non_modifica_il_file(self):
        originale = self.path.read_bytes() + b'{"t":"add"'
        self.path.write_bytes(originale)
        with patch("os.fsync", side_effect=OSError("Disco pieno")):
            with self.assertRaises(OSError):
                sessione.Journal.riprendi(self.path)
        self.assertEqual(self.path.read_bytes(), originale)

    def test_riga_valida_senza_a_capo_non_si_fonde_con_la_successiva(self):
        self.path.write_bytes(self.path.read_bytes().rstrip())
        j = sessione.Journal.riprendi(self.path)
        try:
            self.s.inserisci(1, "48", 1, journal=j)
        finally:
            j.chiudi()
        self.assertEqual(sessione.ripristina_da_journal(self.path).totale_giorno(1), 11)

    def test_non_ignora_danni_interni_o_snapshot_incompleto(self):
        buono = self.path.read_bytes()
        for dati in (b'{"t":"inizi', buono + b'{"t":\n', buono + b'{"t":\n{"t":"undo"}\n'):
            self.path.write_bytes(dati)
            with self.assertRaises(ValueError):
                sessione.ripristina_da_journal(self.path)
            self.assertEqual(self.path.read_bytes(), dati)

    def test_eventi_incompleti_o_sconosciuti_non_vengono_saltati(self):
        originale = self.path.read_bytes()
        for evento in (b'{"t":"add"}\n', b'{"t":"sconosciuto"}\n', b'null\n'):
            self.path.write_bytes(originale + evento)
            with self.assertRaises(ValueError):
                sessione.ripristina_da_journal(self.path)
            self.assertEqual(self.path.read_bytes(), originale + evento)

    def test_creazione_esclusiva_non_tronca_il_journal(self):
        prima = self.path.read_bytes()
        with self.assertRaises(FileExistsError):
            sessione.Journal(self.path).avvia(self.s, sovrascrivi=False)
        self.assertEqual(self.path.read_bytes(), prima)

    def test_data_non_valida_non_diventa_la_settimana_corrente(self):
        path = self.cartella / "errato.xlsx"
        wb = openpyxl.Workbook()
        wb.active.title = "riepilogo_settimana"
        wb.active["J3"] = "31/02/2026"
        wb.save(path)
        wb.close()
        with self.assertRaisesRegex(ValueError, "J3"):
            sessione.carica_da_xlsx(path)
