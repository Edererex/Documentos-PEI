import unittest
from unittest.mock import patch, mock_open
import json
import os
from datetime import datetime, timedelta

# It's better to import the specific functions you are testing
from documentos_pei import carregar_licenca_local, salvar_licenca_local, validar_licenca, Application

class TestLicensing(unittest.TestCase):

    def test_carregar_licenca_local_success(self):
        """Test loading a valid license from a local file."""
        mock_data = json.dumps({"codigo": "VALID", "data_expiracao": "2099-12-31 23:59:59.999999"})
        with patch("os.path.exists", return_value=True):
            with patch("builtins.open", mock_open(read_data=mock_data)) as mock_file:
                licenca = carregar_licenca_local()
                self.assertEqual(licenca["codigo"], "VALID")
                mock_file.assert_called_with('licenca.json', 'r')

    def test_carregar_licenca_local_file_not_found(self):
        """Test loading when the license file does not exist."""
        with patch("os.path.exists", return_value=False):
            licenca = carregar_licenca_local()
            self.assertIsNone(licenca)

    def test_carregar_licenca_local_invalid_json(self):
        """Test loading when the license file contains invalid JSON."""
        with patch("os.path.exists", return_value=True):
            with patch("builtins.open", mock_open(read_data="invalid json")):
                licenca = carregar_licenca_local()
                self.assertIsNone(licenca)

    @patch('documentos_pei.json.dump')
    def test_salvar_licenca_local(self, mock_json_dump):
        """Test saving a license to a local file."""
        licenca = {"codigo": "TEST", "data_expiracao": "2099-01-01 00:00:00.000000"}
        m = mock_open()
        with patch("builtins.open", m):
            salvar_licenca_local(licenca)
            m.assert_called_once_with('licenca.json', 'w')
            mock_json_dump.assert_called_once_with(licenca, m())

    def test_validar_licenca_valid(self):
        """Test a valid license."""
        data_expiracao = (datetime.now() + timedelta(days=1)).strftime('%Y-%m-%d %H:%M:%S.%f')
        licenca = {"codigo": "VALID", "data_expiracao": data_expiracao}
        self.assertTrue(validar_licenca("VALID", licenca))

    def test_validar_licenca_invalid_code(self):
        """Test an invalid license code."""
        data_expiracao = (datetime.now() + timedelta(days=1)).strftime('%Y-%m-%d %H:%M:%S.%f')
        licenca = {"codigo": "VALID", "data_expiracao": data_expiracao}
        self.assertFalse(validar_licenca("INVALID", licenca))

    def test_validar_licenca_expired(self):
        """Test an expired license."""
        data_expiracao = (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%d %H:%M:%S.%f')
        licenca = {"codigo": "VALID", "data_expiracao": data_expiracao}
        self.assertFalse(validar_licenca("VALID", licenca))

import pandas as pd

class TestDataFiltering(unittest.TestCase):

    def setUp(self):
        """Set up a test instance of the Application class by mocking its __init__."""
        with patch('documentos_pei.Application.__init__', lambda x: None):
            self.app = Application()

        # Create a sample dataframe
        data = {
            'Ciclo': ['Anos Iniciais', 'Anos Iniciais', 'Anos Finais', 'Anos Finais', 'Ensino Médio'],
            'Ano/Série': ['1° ano', '1° ano', '6° ano', '6° ano', '1ª série'],
            'Bimestre': ['1°', '1°', '2°', '2°', '3°'],
            'Aula': [1, 2, 1, 2, 1],
            'Habilidade': ['H1', 'H2', 'H3', 'H4', 'H5'],
            'Objeto de conhecimento': ['O1', 'O2', 'O3', 'O4', 'O5']
        }
        self.app.excel_data = {
            "Matemática": pd.DataFrame(data)
        }

    def test_filter_data_standard(self):
        """Test filtering with a standard set of parameters."""
        params = {
            'Disciplina': 'Matemática',
            'Ciclo': 'Anos Iniciais',
            'Ano/Série': '1° ano',
            'Bimestre': '1°',
            'Aula': 1,
            'Quantidade de Aulas': 1
        }
        filtered_df = self.app.filter_data(params)
        self.assertEqual(len(filtered_df), 1)
        self.assertEqual(filtered_df.iloc[0]['Habilidade'], 'H1')

    def test_filter_data_no_results(self):
        """Test filtering that should yield no results."""
        params = {
            'Disciplina': 'Matemática',
            'Ciclo': 'Ensino Médio',
            'Ano/Série': '3ª série', # This doesn't exist in the data
            'Bimestre': '1°',
            'Aula': 1,
            'Quantidade de Aulas': 1
        }
        filtered_df = self.app.filter_data(params)
        self.assertEqual(len(filtered_df), 0)

    def test_filter_data_aula_range(self):
        """Test filtering over a range of 'Aula'."""
        params = {
            'Disciplina': 'Matemática',
            'Ciclo': 'Anos Finais',
            'Ano/Série': '6° ano',
            'Bimestre': '2°',
            'Aula': 1,
            'Quantidade de Aulas': 2
        }
        filtered_df = self.app.filter_data(params)
        self.assertEqual(len(filtered_df), 2)
        self.assertEqual(filtered_df.iloc[0]['Aula'], 1)
        self.assertEqual(filtered_df.iloc[1]['Aula'], 2)


from unittest.mock import Mock

class FakeCell:
    def __init__(self, text=""):
        self.text = text

    def __repr__(self):
        return f"<FakeCell text='{self.text}'>"

class TestDocumentGeneration(unittest.TestCase):

    def setUp(self):
        """Set up a test instance of the Application class and mock data."""
        with patch('documentos_pei.Application.__init__', lambda x: None):
            self.app = Application()

        # Mock excel_data for the application instance
        self.app.excel_data = {
            "Ciências": pd.DataFrame({
                'Habilidade': ['C1', 'C2'],
                'Objeto de conhecimento': ['OC1', 'OC2']
            })
        }

        # This is the data that would be filtered and passed to fill_table
        # In the actual application, this would be the result of app.filter_data()
        self.filtered_data = self.app.excel_data["Ciências"]


    def test_fill_table(self):
        """Test the fill_table method."""
        # Create a mock table using the FakeCell helper class
        mock_table = Mock()
        mock_table.rows = [
            Mock(), # Header row
            Mock(), # Data row 1
            Mock()  # Data row 2
        ]
        mock_table.rows[0].cells = [FakeCell('Habilidade'), FakeCell('Objeto de conhecimento')]
        mock_table.rows[1].cells = [FakeCell(), FakeCell()]
        mock_table.rows[2].cells = [FakeCell(), FakeCell()]

        params = {'Disciplina': 'Ciências'}

        # Since we are testing fill_table in isolation, we can mock filter_data
        # to return our pre-defined filtered_data
        with patch.object(self.app, 'filter_data', return_value=self.filtered_data):
            self.app.fill_table(mock_table, params)

        # Assertions
        # Check that the text of the cells in the data rows was set correctly
        self.assertEqual(mock_table.rows[1].cells[0].text, 'C1')
        self.assertEqual(mock_table.rows[1].cells[1].text, 'OC1')
        self.assertEqual(mock_table.rows[2].cells[0].text, 'C2')
        self.assertEqual(mock_table.rows[2].cells[1].text, 'OC2')

if __name__ == '__main__':
    unittest.main()
