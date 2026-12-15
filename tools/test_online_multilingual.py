import ast
import base64
import gzip
import json
import logging
import re
import sys
import tempfile
import time
import unicodedata
import unittest
import zipfile
from copy import deepcopy
from datetime import date, datetime
from functools import lru_cache
from hashlib import sha1
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock
from zoneinfo import ZoneInfo
from urllib.parse import parse_qs, unquote, urlencode, urlparse
from urllib.request import Request, urlopen

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".qa_deps"))

from google.genai import types
from docx import Document
from docx.document import Document as DocumentClass
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from docx.table import _Cell, Table
from docxtpl import DocxTemplate, InlineImage
from PIL import Image, ImageOps
from shapely.geometry import Point, shape


def load_app_functions():
    tree = ast.parse((ROOT / "app.py").read_text(encoding="utf-8-sig"))
    namespace = dict(globals(), BASE_DIR=ROOT, TEMPLATE_PATH=ROOT / "modelo_tags.docx", MODELO_GEMINI="gemini-2.5-flash")
    namespace["st"] = SimpleNamespace(cache_data=lambda **options: lru_cache(maxsize=options.get("max_entries", 64)))
    nodes = []
    for node in tree.body:
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            try:
                namespace[node.targets[0].id] = ast.literal_eval(node.value)
            except (ValueError, TypeError):
                if node.targets[0].id == "TERMOS_NAO_CALIBRACAO":
                    exec(compile(ast.Module(body=[node], type_ignores=[]), "app_constants", "exec"), namespace)
                elif isinstance(node.value, ast.BinOp) and all(
                    isinstance(part, (ast.BinOp, ast.Constant, ast.Mult, ast.Add, ast.Sub, ast.Div, ast.FloorDiv))
                    for part in ast.walk(node.value)
                ):
                    namespace[node.targets[0].id] = eval(compile(ast.Expression(node.value), "app_constants", "eval"), {"__builtins__": {}})
        if isinstance(node, ast.FunctionDef):
            nodes.append(node)
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "app_functions", "exec"), namespace)
    return namespace


SAMPLES = {
    "pt-BR": "O atendimento foi realizado para corrigir uma falha intermitente na comunicação CAN. O técnico verificou os conectores e encontrou um terminal solto. Após corrigir o terminal, foram realizados testes durante trinta minutos. A comunicação permaneceu estável e o operador recebeu orientações sobre a inspeção do chicote.",
    "es": "El servicio se realizó para corregir una falla intermitente en la comunicación CAN. El técnico revisó los conectores y encontró un terminal flojo. Después de corregir el terminal, se realizaron pruebas durante treinta minutos. La comunicación permaneció estable y el operador recibió indicaciones sobre la inspección del arnés.",
    "en": "The service was performed to correct an intermittent CAN communication fault. The technician inspected the connectors and found a loose terminal. After correcting the terminal, tests were performed for thirty minutes. Communication remained stable and the operator received instructions for inspecting the harness.",
}


class OnlineMultilingualTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = load_app_functions()
        cls.read_photos = staticmethod(cls.app["transcrever_dados_fotos_ia"])

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="agres_multilingual_")
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
        self.audio = self.folder / "relato.m4a"
        self.audio.write_bytes(b"audio-original-preservado")
        self.photo = self.folder / "equipamento.png"
        Image.new("RGB", (800, 500), "#f3f4f5").save(self.photo)
        self.app["MODELO_GEMINI"] = "gemini-2.5-flash"
        self.app["transcrever_dados_fotos_ia"] = lambda materials: ""
        self.app["conferir_identificacao_cabecalho_ia"] = lambda images, reading: {}

    def data(self, language="pt-BR"):
        fields = self.app["esquema_resposta_relatorio_ia"]()["properties"]
        data = {field: "" for field in fields}
        data.update(
            idioma_relatorio=language,
            tipo_atendimento="suporte",
            suporte="X",
            data_visita="01 a 03/10/2026",
            cliente_local="Cliente teste, Mendoza/Argentina",
            equipamentos="Tela instalada: ISO34\nS/N: 0045143\nAplicação: 03.04.01\nECU: isoBox Spreader\nSW: 1.2.7",
            relato=SAMPLES[language],
        )
        return data

    def response(self, data=None, text=None, finish="STOP", parsed=False):
        if text is None:
            text = json.dumps(data or self.data(), ensure_ascii=False)
        return SimpleNamespace(
            text=text,
            parsed=data if parsed else None,
            candidates=[SimpleNamespace(content=SimpleNamespace(parts=[SimpleNamespace(text=text, thought=False)]), finish_reason=finish)],
        )

    def client(self, responses, file_state="ACTIVE"):
        client = SimpleNamespace(models=SimpleNamespace(generate_content=Mock(side_effect=responses)))
        counter = iter(range(100))
        client.files = SimpleNamespace(
            upload=Mock(side_effect=lambda **kwargs: SimpleNamespace(name=f"files/test-{next(counter)}", state=file_state)),
            get=Mock(return_value=SimpleNamespace(name="files/test-ready", state="ACTIVE")),
            delete=Mock(),
        )
        self.app["genai_client"] = client
        return client

    def process(self, responses, language="es", media=True):
        client = self.client(responses)
        data = self.app["processar_atendimento_completo"](
            [self.audio] if media else [], SAMPLES[language],
            [{"caminho": self.photo, "origem": "Equipamento Agres"}] if media else [],
        )
        return data, client

    def test_01_json_languages_and_identifiers(self):
        for language in SAMPLES:
            with self.subTest(language=language):
                original = self.data(language)
                result = self.app["extrair_json_resposta"](json.dumps(original, ensure_ascii=False))
                self.assertEqual(result, original)
                self.assertIn("0045143", result["equipamentos"])

    def test_02_json_raw_control_characters(self):
        result = self.app["extrair_json_resposta"]('{"relato":"Revisión de válvula\nDiagnóstico\tCAN"}')
        self.assertEqual(result["relato"], "Revisión de válvula\nDiagnóstico\tCAN")

    def test_03_json_markdown_braces_and_quotes(self):
        payload = {"relato": 'A peça {CAN} foi chamada "válvula".'}
        result = self.app["extrair_json_resposta"]("```json\n" + json.dumps(payload) + "\n```\nConcluído {ok}")
        self.assertEqual(result, payload)

    def test_04_reject_truncated_json(self):
        with self.assertRaises(ValueError):
            self.app["extrair_json_resposta"]('{"relato":"técnico chegou')

    def test_05_reject_empty_response(self):
        for text in ("", "No pude procesar", "Not available"):
            with self.subTest(text=text), self.assertRaises(ValueError):
                self.app["extrair_json_resposta"](text)

    def test_06_reject_duplicate_fields(self):
        with self.assertRaises(ValueError):
            self.app["extrair_json_resposta"]('{"relato":"uno", "relato":"dos"}')

    def test_07_reject_multiple_reports(self):
        with self.assertRaises(ValueError):
            self.app["extrair_json_resposta"]('{"relato":"uno"}\n{"relato":"dos"}')

    def test_08_reject_list_root(self):
        with self.assertRaises(ValueError):
            self.app["extrair_json_resposta"]('[{"relato":"uno"}]')

    def test_09_validate_schema_real_sdk(self):
        config = self.app["configuracao_resposta_relatorio_ia"]()
        self.assertEqual(config.response_mime_type, "application/json")
        self.assertEqual(config.response_json_schema["properties"]["idioma_relatorio"]["enum"], ["pt-BR", "es", "en"])
        self.assertEqual(config.thinking_config.thinking_budget, 1024)
        self.assertEqual(config.max_output_tokens, 32768)
        self.assertEqual(config.response_json_schema["required"], list(config.response_json_schema["properties"]))

    def test_10_schema_preserves_serial_as_string(self):
        data = self.app["validar_dados_resposta_ia"](self.data("es"))
        self.assertIn("0045143", data["equipamentos"])
        self.assertIsInstance(data["equipamentos"], str)

    def test_11_validate_missing_fields(self):
        with self.assertRaises(ValueError):
            self.app["validar_dados_resposta_ia"]({"relato": "prueba"})

    def test_12_validate_null_field(self):
        data = self.data()
        data["equipamentos"] = None
        with self.assertRaises(ValueError):
            self.app["validar_dados_resposta_ia"](data)

    def test_13_validate_empty_narrative(self):
        data = self.data()
        data["relato"] = "Not provided"
        with self.assertRaises(ValueError):
            self.app["validar_dados_resposta_ia"](data)

    def test_14_validate_unknown_language(self):
        data = self.data()
        data["idioma_relatorio"] = "fr"
        with self.assertRaises(ValueError):
            self.app["validar_dados_resposta_ia"](data)

    def test_15_ignore_thoughts_and_other_candidates(self):
        data = self.data("es")
        text = json.dumps(data)
        first = SimpleNamespace(content=SimpleNamespace(parts=[
            SimpleNamespace(text="Internal reasoning", thought=True),
            SimpleNamespace(text=text[:40], thought=False),
            SimpleNamespace(text=text[40:], thought=False),
        ]), finish_reason="STOP")
        second = SimpleNamespace(content=SimpleNamespace(parts=[SimpleNamespace(text="other report", thought=False)]))
        response = SimpleNamespace(candidates=[first, second])
        self.assertEqual(self.app["extrair_texto_resposta_ia"](response), text)
        self.assertEqual(self.app["ler_dados_resposta_ia"](response), data)

    def test_16_parsed_response_used(self):
        data = self.data("en")
        self.assertEqual(self.app["ler_dados_resposta_ia"](self.response(data, text="", parsed=True)), data)

    def test_17_reject_truncated_even_if_json_parses(self):
        with self.assertRaises(ValueError):
            self.app["ler_dados_resposta_ia"](self.response(self.data(), finish="MAX_TOKENS"))

    def test_18_process_three_languages(self):
        for language in SAMPLES:
            with self.subTest(language=language):
                data, client = self.process([self.response(self.data(language))], language)
                self.assertEqual(data["idioma_relatorio"], language)
                self.assertIn(SAMPLES[language], data["relato"])
                self.assertIn("S/N: 0045143", data["equipamentos"])
                self.assertEqual(client.models.generate_content.call_count, 1)
                self.assertEqual(client.files.delete.call_count, 2)

    def test_19_retry_empty_response(self):
        data, client = self.process([self.response(text=""), self.response(self.data("es"))])
        self.assertEqual(data["idioma_relatorio"], "es")
        self.assertEqual(client.models.generate_content.call_count, 2)
        for call in client.models.generate_content.call_args_list:
            self.assertEqual(sum(hasattr(part, "state") for part in call.kwargs["contents"]), 2)

    def test_20_retry_incompatible_fields(self):
        data, client = self.process([self.response(text='{"error":"invalid"}'), self.response(self.data("es"))])
        self.assertIn(SAMPLES["es"], data["relato"])
        self.assertEqual(client.models.generate_content.call_count, 2)

    def test_21_retry_max_tokens(self):
        data, client = self.process([self.response(self.data("es"), finish="MAX_TOKENS"), self.response(self.data("es"))])
        self.assertEqual(data["idioma_relatorio"], "es")
        self.assertEqual(client.models.generate_content.call_count, 2)

    def test_22_full_transcription_recovery(self):
        transcript = "Audio 1: " + SAMPLES["es"] + "\nFoto: ISO34, S/N 0045143."
        data, client = self.process([
            self.response(text=""), self.response(text="not json"),
            self.response(text=transcript), self.response(self.data("es")),
        ])
        self.assertEqual(data["idioma_relatorio"], "es")
        calls = client.models.generate_content.call_args_list
        self.assertEqual(len(calls), 4)
        self.assertIsNone(calls[2].kwargs["config"].response_json_schema)
        self.assertIn(transcript, calls[3].kwargs["contents"][1])
        self.assertTrue(all(sum(hasattr(part, "state") for part in c.kwargs["contents"]) == 2 for c in calls))

    def test_23_no_silent_incomplete_report(self):
        client = self.client([
            self.response(text=""), self.response(text=""), self.response(text="transcripción completa"), self.response(text=""),
        ])
        with self.assertRaisesRegex(RuntimeError, "pacote importado foi mantido"):
            self.app["processar_atendimento_completo"]([self.audio], SAMPLES["es"])
        self.assertEqual(client.files.delete.call_count, 1)
        self.assertEqual(self.audio.read_bytes(), b"audio-original-preservado")

    def test_24_empty_recovery_does_not_make_word(self):
        client = self.client([self.response(text=""), self.response(text=""), self.response(text="")])
        with self.assertRaises(RuntimeError):
            self.app["processar_atendimento_completo"]([self.audio], "notas")
        self.assertEqual(client.models.generate_content.call_count, 3)
        self.assertTrue(self.audio.exists())

    def test_25_truncated_recovery_rejected(self):
        client = self.client([self.response(text=""), self.response(text=""), self.response(text=SAMPLES["es"], finish="MAX_TOKENS")])
        with self.assertRaises(RuntimeError):
            self.app["processar_atendimento_completo"]([self.audio], "notas")
        self.assertEqual(client.models.generate_content.call_count, 3)

    def test_26_transient_api_retry(self):
        transient = RuntimeError("service unavailable")
        transient.code = 503
        data, client = self.process([transient, self.response(self.data("es"))])
        self.assertEqual(data["idioma_relatorio"], "es")
        self.assertEqual(client.models.generate_content.call_count, 2)

    def test_27_auth_failure_not_retried(self):
        failure = RuntimeError("invalid credentials")
        failure.code = 401
        client = self.client([failure])
        with self.assertRaises(RuntimeError):
            self.app["processar_atendimento_completo"]([self.audio], "notas")
        self.assertEqual(client.models.generate_content.call_count, 1)
        self.assertEqual(client.files.delete.call_count, 1)
        self.assertTrue(self.audio.exists())

    def test_28_remote_upload_failure_cleaned(self):
        client = self.client([], file_state="FAILED")
        with self.assertRaises(RuntimeError):
            self.app["processar_atendimento_completo"]([self.audio], "notas")
        self.assertEqual(client.models.generate_content.call_count, 0)
        self.assertEqual(client.files.delete.call_count, 1)
        self.assertTrue(self.audio.exists())

    def test_29_remote_cleanup_failure_keeps_report(self):
        client = self.client([self.response(self.data("es"))])
        client.files.delete.side_effect = RuntimeError("cleanup unavailable")
        data = self.app["processar_atendimento_completo"]([self.audio], SAMPLES["es"])
        self.assertEqual(data["idioma_relatorio"], "es")

    def test_30_text_only(self):
        data, client = self.process([self.response(self.data("en"))], "en", media=False)
        self.assertEqual(data["idioma_relatorio"], "en")
        self.assertEqual(client.files.upload.call_count, 0)

    def test_31_localized_defaults_and_connectors(self):
        expected = {"pt-BR": "Não informado", "es": "No informado", "en": "Not provided"}
        for language in SAMPLES:
            with self.subTest(language=language):
                data = self.app["normalizar_dados_relatorio"](self.data(language))
                self.assertEqual(data["calibracoes"], expected[language])
                if language != "pt-BR":
                    self.assertNotIn("Para fins de rastreabilidade", data["relato"])

    def test_32_configs_not_duplicated_in_narrative(self):
        for language in SAMPLES:
            with self.subTest(language=language):
                data = self.data(language)
                data.update(configuracoes="PWM: 180 Hz", calibracoes="Offset: 0,133 m")
                result = self.app["normalizar_dados_relatorio"](data)
                self.assertNotIn("180 Hz", result["relato"])
                self.assertNotIn("0,133 m", result["relato"])
                self.assertIn("180 Hz", result["configuracoes"])

    def test_33_word_labels_images_signatures_and_zip(self):
        artifact_dir = ROOT / "teste_auditoria_final_codex" / "multilingual"
        artifact_dir.mkdir(parents=True, exist_ok=True)
        for language in SAMPLES:
            with self.subTest(language=language):
                out = artifact_dir / language
                out.mkdir(exist_ok=True)
                data = self.app["normalizar_dados_relatorio"](self.data(language))
                data.update(tecnico_agres_responsavel="Henrique Chaves", tecnicos="Henrique Chaves", data_atendimento_final="20261003")
                evidence = {key: [self.photo] for key in self.app["CATEGORIAS_EVIDENCIAS"]}
                signatures = [{"nome": "Juan Álvarez", "representa": "Técnico del cliente", "caminho": self.photo}]
                path = self.app["gerar_docx"](data, evidence, {"info_equip": self.photo}, out, {}, signatures)
                with zipfile.ZipFile(path) as archive:
                    self.assertIsNone(archive.testzip())
                document = Document(path)
                paragraphs = list(self.app["iterar_paragrafos_word"](document))
                all_text = "\n".join(p.text for p in paragraphs)
                translate = self.app["texto_idioma_relatorio"]
                for label in ("RELATÓRIO DE ATENDIMENTO/ATIVIDADES", "Fotos:", "Configurações", "Outros Registros", "Assinaturas:"):
                    self.assertIn(translate(label, language), all_text)
                self.assertIn(translate("Fonte:", language) + " " + translate("O autor", language), all_text)
                self.assertIn(translate("Legenda:", language) + " " + translate("Registro de identificação, série, versão ou componentes do equipamento Agres.", language), all_text)
                self.assertIn(translate("Localização Maps:", language), all_text)
                self.assertIn("0045143", all_text)
                self.assertIn(SAMPLES[language], all_text)
                self.assertIn(translate("Nome:", language) + " Juan Álvarez", all_text)
                self.assertIn("Técnico del cliente", all_text)
                self.assertEqual(len(document.inline_shapes), 6)
                self.assertTrue(path.name.startswith("20261003_RELAT"))
                self.assertIn("HENRIQUE", path.name)
                for label in ("Fotos:", "Configurações", "Outros Registros", "Assinaturas:"):
                    paragraph = next(p for p in paragraphs if p.text.strip() == translate(label, language))
                    self.assertTrue(paragraph.paragraph_format.page_break_before or self.app["paragrafo_tem_quebra_pagina_imediata_antes"](paragraph))
                self.assertTrue(document.tables[-1].rows[0]._tr.xpath("./w:trPr/w:cantSplit"))
                last_text = [p.text for p in document.paragraphs if p.text.strip()][-1]
                self.assertEqual(last_text, translate("Assinaturas:", language))
                if language == "en":
                    self.assertIn("01 to 03/10/2026", all_text)
                    self.assertNotIn("Fonte:", all_text)
                    self.assertNotIn("Legenda:", all_text)
                elif language == "es":
                    self.assertNotIn("Não informado", all_text)
                    self.assertIn("Fuente: El autor", all_text)
                package = self.app["gerar_pacote_relatorio"](path, evidence, [], {"info_equip": self.photo}, out, {}, signatures)
                with zipfile.ZipFile(package) as archive:
                    self.assertIsNone(archive.testzip())
                    self.assertIn(path.name, archive.namelist())
                    self.assertEqual(sum(n.startswith("FOTOS DO ATENDIMENTO/") for n in archive.namelist()), 6)

    def test_34_custom_captions_kept(self):
        manual = "Ajuste especial | Texto escrito pelo técnico | Juan"
        result = self.app["montar_metadados_figura"]("fotos_configuracao", 0, 1, {"fotos_configuracao": manual}, "es")
        self.assertIn("Ajuste especial", result["titulo"])
        self.assertIn("Texto escrito pelo técnico", result["legenda"])
        self.assertIn("Juan", result["fonte"])

    def test_35_config_non_25_model(self):
        self.app["MODELO_GEMINI"] = "gemini-3.1-pro-preview"
        config = self.app["configuracao_resposta_relatorio_ia"]()
        self.assertIsNone(config.thinking_config)
        self.assertIsNotNone(config.response_json_schema)

    def test_36_placeholder_and_hidden_reasoning_do_not_become_report(self):
        thought_only = SimpleNamespace(candidates=[SimpleNamespace(content=SimpleNamespace(parts=[SimpleNamespace(text="pensamento", thought=True)]))])
        self.assertEqual(self.app["extrair_texto_resposta_ia"](thought_only), "")
        self.assertEqual(self.app["limpar_texto"]("No informado"), "")
        self.assertEqual(self.app["limpar_texto"]("Not provided"), "")

    def test_37_prompt_does_not_use_metadata_language(self):
        prompt = self.app["montar_prompt"](SAMPLES["es"] + "\nTécnico Responsável Agres: Henrique Chaves.")
        self.assertIn("espanhol argentino", prompt)
        self.assertIn("idioma dos menus nas fotos", prompt)
        self.assertIn(SAMPLES["es"], prompt)
        self.assertNotIn("Use português técnico", prompt)

    def test_38_model_name_does_not_consume_serial_label(self):
        for label in ("S/N:", "Serial:", "Sistema:"):
            with self.subTest(label=label):
                name = self.app["equipamento_para_nome"]({"equipamentos": "ISO34\n" + label + " 0045143"})
                self.assertEqual(name, "ISO34")
        self.assertEqual(self.app["equipamento_para_nome"]({"equipamentos": "agroNave 12W"}), "AGRONAVE12W")

    def test_39_invalid_xml_characters_removed_without_losing_text(self):
        result = self.app["limpar_texto"]("Versión\x00: 03.04.01\nS/N:\x0b 0045143\ud800\ufffe")
        self.assertEqual(result, "Versión: 03.04.01\nS/N: 0045143")
        self.assertEqual(self.app["limpar_texto"]("Ação, válvula, español, English"), "Ação, válvula, español, English")

    def test_40_photo_read_preserves_identifiers(self):
        transcript = "Tela: S/N 0045143\nECU: S/N ilegível\nANP40: 03.01.01"
        client = self.client([self.response(text=transcript)])
        self.assertIn(transcript, self.read_photos([self.photo]))
        config = client.models.generate_content.call_args.kwargs["config"]
        self.assertIsNone(config.response_json_schema)
        self.assertEqual(config.temperature, 0.0)
        self.assertEqual(config.max_output_tokens, 4096)
        self.assertIn("Não reutilize", client.models.generate_content.call_args.kwargs["contents"][0])

    def test_41_photo_read_retries_incomplete_response(self):
        client = self.client([self.response(text="", finish="MAX_TOKENS"), self.response(text="S/N: 00042")])
        self.assertIn("S/N: 00042", self.read_photos([self.photo]))
        self.assertEqual(client.models.generate_content.call_count, 2)

    def test_42_unreadable_photo_does_not_block_report_or_lose_media(self):
        self.app["transcrever_dados_fotos_ia"] = self.read_photos
        client = self.client([self.response(text=""), self.response(text=""), self.response(self.data("es"))])
        result = self.app["processar_atendimento_completo"]([self.audio], SAMPLES["es"], [self.photo])
        self.assertEqual(result["idioma_relatorio"], "es")
        self.assertIn("leitura não confirmada", client.models.generate_content.call_args.kwargs["contents"][0])
        self.assertEqual(client.files.delete.call_count, 2)
        self.assertEqual(self.audio.read_bytes(), b"audio-original-preservado")
        self.assertTrue(self.photo.exists())

    def test_43_location_international_dash_and_province(self):
        for label in (
            "Fábrica Metalfor – Marcos Juárez, Córdoba – Argentina",
            "Metalfor, Marcos Juárez, Córdoba, Argentina",
            "Marcos Juárez, Córdoba - Argentina",
        ):
            with self.subTest(label=label):
                self.assertEqual(self.app["extrair_cidade_uf"](label), ("Marcos Juárez", "ARGENTINA"))
        self.assertEqual(self.app["extrair_cidade_uf"]("Curitiba/PR"), ("Curitiba", "PR"))

    def test_44_photo_read_precedes_report_without_audio_upload_duplication(self):
        self.app["transcrever_dados_fotos_ia"] = self.read_photos
        data, client = self.process([
            self.response(text="Tela: S/N 0045143. ECU: ilegível."), self.response(self.data("es")),
        ])
        self.assertEqual(data["idioma_relatorio"], "es")
        calls = client.models.generate_content.call_args_list
        self.assertEqual(len(calls), 2)
        self.assertEqual(sum(hasattr(part, "state") for part in calls[0].kwargs["contents"]), 0)
        self.assertTrue(any(isinstance(part, types.Part) and part.inline_data for part in calls[0].kwargs["contents"]))
        self.assertEqual(sum(hasattr(part, "state") for part in calls[1].kwargs["contents"]), 2)
        self.assertIn("ECU: ilegível", calls[1].kwargs["contents"][0])
        self.assertEqual(client.files.upload.call_count, 2)
        self.assertEqual(client.files.delete.call_count, 2)

    def test_45_photo_crops_do_not_change_original(self):
        photo = self.folder / "photo_with_frame.jpg"
        image = Image.new("RGB", (1800, 1125), "white")
        image.paste(Image.new("RGB", (820, 1080), "#303030"), (490, 20))
        image.save(photo)
        original = photo.read_bytes()
        parts = self.app["partes_foto_para_leitura_ia"](photo)
        self.assertEqual(len(parts), 4)
        for part in parts:
            with Image.open(BytesIO(part.inline_data.data)) as crop:
                self.assertGreater(crop.width, 0)
                self.assertGreater(crop.height, 0)
                self.assertLess(crop.width, 900)
        self.assertEqual(photo.read_bytes(), original)

    def test_46_photo_read_isolates_each_photo(self):
        second = self.folder / "second.jpg"
        Image.new("RGB", (400, 400), "#303030").save(second)
        client = self.client([self.response(text="Tela S/N 001"), self.response(text="ECU S/N ilegível")])
        text = self.read_photos([self.photo, {"caminho": second, "origem": "ECU"}])
        self.assertIn("Tela S/N 001", text)
        self.assertIn("ECU S/N ilegível", text)
        self.assertEqual(client.models.generate_content.call_count, 2)
        for call in client.models.generate_content.call_args_list:
            self.assertEqual(sum(isinstance(part, types.Part) for part in call.kwargs["contents"]), 1)

    def test_47_photo_read_discards_degenerate_identifier(self):
        text = "ECU: isoBox Sprayer\nS/N: " + "0" * 3000 + "\nHW: V5A\nAplicação: 2.2.9"
        cleaned = self.app["limpar_leitura_fotos_ia"](text)
        self.assertIn("S/N: ilegível", cleaned)
        self.assertIn("HW: V5A", cleaned)
        self.assertIn("Aplicação: 2.2.9", cleaned)
        self.assertNotIn("0" * 16, cleaned)


if __name__ == "__main__":
    unittest.main(verbosity=2)
