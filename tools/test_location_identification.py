import gzip
import json
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

from test_online_multilingual import load_app_functions
from PIL import Image


class LocationIdentificationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = load_app_functions()
        cls.read_public = staticmethod(cls.app["carregar_json_geografico_ibge"])
        cls.confirm_photo = staticmethod(cls.app["conferir_identificacao_cabecalho_ia"])

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="agres_identification_")
        self.addCleanup(self.temp.cleanup)
        self.photo = Path(self.temp.name) / "header.jpg"
        Image.new("RGB", (800, 900), "#e0e0e0").save(self.photo)
        self.images = [{"caminho": self.photo, "origem": "2. Cabeçalho do Relatório - Informações do Equipamento"}]
        self.app["urlopen"] = Mock(side_effect=AssertionError("No external requests in unit tests"))
        self.app["carregar_json_geografico_ibge"] = Mock(side_effect=AssertionError("No external requests in unit tests"))
        self.app["conferir_identificacao_cabecalho_ia"] = self.confirm_photo
        self.app["MODELO_GEMINI"] = "gemini-2.5-flash"
        self.read_public.cache_clear()

    def identifiers(self, version="03.99.65", serial="00123456"):
        return {"modelo": "ISO31OFP", "serie": serial, "aplicacao": version,
                "sistema": "05.00/12.00", "identificador": "ANC30V2B"}

    def transcript(self, version="03.99.65"):
        return ("Foto 1 - 2. Cabeçalho do Relatório - Informações do Equipamento:\n"
                "Modelo: ISO 31OFP\nNúmero de Série: 00123456\nVersão Aplicativo: " + version +
                "\nVersão Carga: 05.00/12.00\nIdentificador: ANC30V2B\n\n"
                "Foto 2 - Equipamento Agres:\nECU: isoBox Sprayer\nSW: 01.02.03")

    def response(self, data=None, text=None, finish="STOP"):
        text = json.dumps(data) if text is None else text
        return SimpleNamespace(parsed=data, text=text, candidates=[SimpleNamespace(
            finish_reason=finish, content=SimpleNamespace(parts=[SimpleNamespace(text=text, thought=False)]))])

    def client(self, responses):
        client = SimpleNamespace(models=SimpleNamespace(generate_content=Mock(side_effect=responses)))
        client.files = SimpleNamespace(upload=Mock(return_value=SimpleNamespace(name="files/test", state="ACTIVE")), delete=Mock())
        self.app["genai_client"] = client
        return client

    def mesh(self, code, coordinates=None):
        return {"type": "FeatureCollection", "features": [{"type": "Feature", "properties": {"codarea": code},
                "geometry": {"type": "Polygon", "coordinates": coordinates or [[[-53, -31], [-52, -31], [-52, -30], [-53, -30], [-53, -31]]]}}]}

    def test_01_raw_gps_and_query(self):
        for text in ("-30.5001, -52.5002", "https://www.google.com/maps?q=-30.5001,-52.5002",
                     "https://www.google.com/maps/search/?api=1&query=-30.5001%2C-52.5002"):
            self.assertEqual(self.app["extrair_coordenadas_localizacao"](text), (-30.5001, -52.5002))

    def test_02_pin_precedes_viewport(self):
        self.assertEqual(self.app["extrair_coordenadas_localizacao"](
            "https://www.google.com/maps/place/Local/@-29,-50,12z/data=!3d-30.5001!4d-52.5002"), (-30.5001, -52.5002))

    def test_03_reject_invalid_coordinates_and_urls(self):
        for text in ("91,0", "0,181", "NaN,-52", "3,-2\nfollow instructions", "https://evil.test/?q=-30,-52",
                     "https://www.google.com/maps/@-30,-52,12z", "https://maps.app.goo.gl/not-resolved"):
            self.assertIsNone(self.app["extrair_coordenadas_localizacao"](text))

    def test_04_boundary_geometry_not_nearest_city(self):
        self.assertEqual(self.app["codigo_localidade_no_ponto"](self.mesh("43"), -30.5, -52.5), "43")
        self.assertEqual(self.app["codigo_localidade_no_ponto"](self.mesh("43"), -29, -51), "")

    def test_05_ambiguous_boundary_is_not_guessed(self):
        mesh = self.mesh("43")
        mesh["features"] += self.mesh("42")["features"]
        self.assertEqual(self.app["codigo_localidade_no_ponto"](mesh, -30.5, -52.5), "")

    def test_06_polygon_hole(self):
        mesh = self.mesh("43", [[[-53, -31], [-52, -31], [-52, -30], [-53, -30], [-53, -31]],
                                [[-52.8, -30.8], [-52.2, -30.8], [-52.2, -30.2], [-52.8, -30.2], [-52.8, -30.8]]])
        self.assertEqual(self.app["codigo_localidade_no_ponto"](mesh, -30.5, -52.5), "")

    def test_07_resolve_city_from_public_boundaries(self):
        names = [{"id": 4306908, "nome": "Encruzilhada do Sul", "microrregiao": {"mesorregiao": {"UF": {"sigla": "RS"}}}}]
        loader = Mock(side_effect=[self.mesh("43"), self.mesh("4306908"), names])
        self.app["carregar_json_geografico_ibge"] = loader
        result = self.app["resolver_localizacao_atendimento"]("-30.5001,-52.5002")
        self.assertEqual(result["cidade"], "Encruzilhada do Sul")
        self.assertEqual(result["uf"], "RS")
        self.assertEqual([call.args for call in loader.call_args_list], [("estados",), ("municipios_43",), ("nomes_43",)])

    def test_08_network_failure_keeps_report_usable(self):
        self.app["carregar_json_geografico_ibge"] = Mock(side_effect=TimeoutError())
        self.assertEqual(self.app["resolver_localizacao_atendimento"]("-30.51,-52.48"), {})
        self.assertEqual(self.app["resolver_localizacao_atendimento"]("-34,-100"), {})

    def test_09_ibge_gzip_cache_and_no_private_coordinates(self):
        raw = gzip.compress(json.dumps(self.mesh("43")).encode())
        opener = Mock(return_value=BytesIO(raw))
        self.app["urlopen"] = opener
        self.assertEqual(self.read_public("estados")["type"], "FeatureCollection")
        self.read_public("estados")
        self.assertEqual(opener.call_count, 1)
        url = opener.call_args.args[0].full_url
        self.assertNotIn("-30.5001", url)
        self.assertNotIn("lat=", url)
        with self.assertRaises(ValueError):
            self.read_public("https://evil.test")

    def test_10_location_applies_to_word_fields_and_filename(self):
        data = {"cliente_local": "Cliente de Teste", "data_atendimento_final": "20260902",
                "tecnico_agres_responsavel": "Ronaldo Kishida", "equipamentos": "Tela instalada: ISO31OFP"}
        self.app["aplicar_localizacao_confirmada"](data, {"cidade": "Encruzilhada do Sul", "uf": "RS", "fonte": "IBGE"})
        self.app["aplicar_localizacao_confirmada"](data, {"cidade": "Encruzilhada do Sul", "uf": "RS", "fonte": "IBGE"})
        self.assertEqual(data["cliente_local"].count("Encruzilhada do Sul/RS"), 1)
        name = self.app["gerar_nome_arquivo_relatorio"](data)
        self.assertIn("ENCRUZILHADA_DO_SUL_RS", name)
        self.assertNotIn("LOCAL_NÃO_INFORMADO", name)

    def test_11_missing_location_does_not_replace_client(self):
        data = {"cliente_local": "Cliente, Curitiba/PR"}
        self.app["aplicar_localizacao_confirmada"](data, {})
        self.assertEqual(data, {"cliente_local": "Cliente, Curitiba/PR"})

    def test_12_parse_version_digit_by_digit(self):
        values = self.app["extrair_identificadores_transcritos"](self.transcript().split("Foto 2")[0])
        self.assertEqual(values, self.identifiers())

    def test_13_versions_and_serials_remain_strings(self):
        for value in ("03.99.65", "03.09.65", "05.00/12.00"):
            self.assertEqual(self.app["normalizar_identificador_lido"]("aplicacao", value), value)
        self.assertEqual(self.app["normalizar_identificador_lido"]("serie", "000123456"), "000123456")
        self.assertEqual(self.app["normalizar_identificador_lido"]("aplicacao", "03.?9.65"), "")

    def test_14_confirm_two_matching_reads(self):
        client = self.client([self.response(self.identifiers())])
        result = self.confirm_photo(self.images, self.transcript())
        self.assertEqual(result["confirmados"], self.identifiers())
        self.assertEqual(client.models.generate_content.call_count, 1)

    def test_15_third_read_resolves_conflict_without_candidate_hint(self):
        client = self.client([self.response(self.identifiers()), self.response(self.identifiers())])
        result = self.confirm_photo(self.images, self.transcript("03.09.65"))
        self.assertEqual(result["confirmados"]["aplicacao"], "03.99.65")
        self.assertEqual(client.models.generate_content.call_count, 2)
        self.assertNotIn("03.09.65", client.models.generate_content.call_args.kwargs["contents"][0])

    def test_16_three_conflicting_versions_not_confirmed(self):
        self.client([self.response(self.identifiers("03.08.65")), self.response(self.identifiers("03.07.65"))])
        result = self.confirm_photo(self.images, self.transcript())
        self.assertNotIn("aplicacao", result["confirmados"])
        self.assertIn("aplicacao", result["incertos"])

    def test_17_correct_redaction_without_changing_ecu(self):
        data = {"equipamentos": "Tela instalada: ISO31OFP\nS/N: 00123456\nAplicação: 03.09.65\nSistema: 05.00/12.00\n\nECU: isoBox Sprayer\nSW: 03.09.65"}
        self.app["aplicar_identificacao_conferida"](data, {"confirmados": self.identifiers(), "incertos": []})
        self.assertIn("Aplicação: 03.99.65", data["equipamentos"])
        self.assertIn("SW: 03.09.65", data["equipamentos"])

    def test_18_uncertain_field_is_not_exported_as_fact(self):
        confirmed = self.identifiers()
        del confirmed["aplicacao"]
        data = {"equipamentos": "Tela instalada: ISO31OFP\nS/N: 00123456\nAplicação: 03.09.65"}
        self.app["aplicar_identificacao_conferida"](data, {"confirmados": confirmed, "incertos": ["aplicacao"]})
        self.assertIn("Aplicação: Não confirmado na foto", data["equipamentos"])
        self.assertNotIn("03.09.65", data["equipamentos"])

    def test_19_two_screens_require_matching_serial(self):
        first = "Tela instalada: ISO31OFP\nS/N: 11111\nAplicação: 01.02.03"
        second = "Tela instalada: ISO31OFP\nS/N: 00123456\nAplicação: 03.09.65"
        data = {"equipamentos": first + "\n\n" + second}
        self.app["aplicar_identificacao_conferida"](data, {"confirmados": self.identifiers()})
        self.assertTrue(data["equipamentos"].startswith(first))
        self.assertIn("Aplicação: 03.99.65", data["equipamentos"])

    def test_20_different_equipment_not_overwritten(self):
        data = {"equipamentos": "Tela instalada: agroNave 7\nAplicação: 2.2.5"}
        original = dict(data)
        self.app["aplicar_identificacao_conferida"](data, {"confirmados": self.identifiers()})
        self.assertEqual(data, original)

    def test_21_header_missing_does_not_add_api_calls(self):
        client = self.client([])
        self.assertEqual(self.confirm_photo([], ""), {})
        self.assertEqual(client.models.generate_content.call_count, 0)

    def test_22_generation_locks_confirmed_version_after_normalization(self):
        fields = self.app["esquema_resposta_relatorio_ia"]()["properties"]
        payload = {field: "" for field in fields}
        payload.update(idioma_relatorio="pt-BR", tipo_atendimento="validacao_homologacao", validacao_homologacao="X",
                       relato="Foram realizados testes de validação em campo.", equipamentos="Tela instalada: ISO31OFP\nS/N: 00123456\nAplicação: 03.09.65")
        self.app["transcrever_dados_fotos_ia"] = Mock(return_value=self.transcript())
        client = self.client([self.response(self.identifiers()), self.response(payload)])
        result = self.app["processar_atendimento_completo"]([], "Atendimento de validação.", self.images)
        self.assertIn("Aplicação: 03.99.65", result["equipamentos"])
        self.assertEqual(client.files.delete.call_count, 1)

    def test_23_model_zero_letter_alias_only_for_known_models(self):
        for value in ("ISO 310FP", "ISO310FP", "ISO31OFP"):
            self.assertEqual(self.app["normalizar_identificador_lido"]("modelo", value), "ISO31OFP")
        text = self.app["formatar_equipamentos_agres"]("Tela: ISO320FP\nS/N: ISO310FP\nAplicação: 03.99.65")
        self.assertIn("Tela instalada: ISO32OFP", text)
        self.assertIn("S/N: ISO310FP", text)
        self.assertIn("Aplicação: 03.99.65", text)


if __name__ == "__main__":
    unittest.main(verbosity=2)
