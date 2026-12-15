import ast
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.table import _Cell


ROOT = Path(__file__).resolve().parents[1]
PYTHON = Path(sys.executable)
NODE = Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies/node/bin/node.exe"

HTML_FILES = [
    "static/offline/index.html",
    "static/offline/coleta_offline_agres.html",
    "static/coleta/index.html",
    "docs/index.html",
    "android-apk/app/src/main/assets/offline/index.html",
]


def read(path: str) -> str:
    return (ROOT / path).read_text(encoding="utf-8-sig")


def sha(path: str) -> str:
    return hashlib.sha256((ROOT / path).read_bytes()).hexdigest()


def assert_true(condition: bool, message: str) -> None:
    if not condition:
        raise AssertionError(message)


def run(cmd: list[str], label: str) -> None:
    result = subprocess.run(cmd, cwd=ROOT, text=True, capture_output=True, timeout=180)
    if result.returncode != 0:
        raise AssertionError(f"{label} falhou\nSTDOUT:\n{result.stdout}\nSTDERR:\n{result.stderr}")


def html_script(path: str) -> Path:
    content = read(path)
    match = re.search(r"<script>(.*?)</script>", content, flags=re.S)
    assert_true(match is not None, f"Script principal não encontrado em {path}")
    out = ROOT / "teste_auditoria_final_codex" / "js_check" / (Path(path).parts[-2] + "_" + Path(path).stem + ".js")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(match.group(1), encoding="utf-8")
    return out


def extract_app_functions(names: set[str]) -> dict:
    tree = ast.parse(read("app.py"))
    nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
    module = ast.Module(body=nodes, type_ignores=[])
    ast.fix_missing_locations(module)
    namespace = {
        "re": re,
        "unicodedata": unicodedata,
        "Path": Path,
        "Document": Document,
        "WD_ALIGN_PARAGRAPH": WD_ALIGN_PARAGRAPH,
        "WD_CELL_VERTICAL_ALIGNMENT": WD_CELL_VERTICAL_ALIGNMENT,
        "Pt": Pt,
        "_Cell": _Cell,
        "json": json,
        "TIPOS_ATENDIMENTO": {
            "suporte": "Suporte",
            "instalacao": "Instalação",
            "treinamento": "Treinamento",
            "validacao_homologacao": "Validação/Homologação",
        },
        "TIPOS_ATENDIMENTO_ARQUIVO": {
            "suporte": "SUPORTE",
            "instalacao": "INSTALACAO",
            "treinamento": "TREINAMENTO",
            "validacao_homologacao": "VALIDACAO",
        },
        "CAMPOS_SERVICO": ("suporte", "instalacao", "treinamento", "validacao_homologacao"),
        "ORDEM_TIPOS_ATENDIMENTO": ("suporte", "instalacao", "validacao_homologacao", "treinamento"),
    }
    exec(compile(module, "app_subset", "exec"), namespace)
    return namespace


def zip_names(zip_name: str) -> set[str]:
    with zipfile.ZipFile(ROOT / zip_name) as archive:
        bad = archive.testzip()
        assert_true(bad is None, f"{zip_name} corrompido: {bad}")
        return set(archive.namelist())


def test_01_app_py_compile():
    run([str(PYTHON), "-m", "py_compile", "app.py"], "app.py")


def test_02_build_release_py_compile():
    run([str(PYTHON), "-m", "py_compile", "build_release_packages.py"], "build_release_packages.py")


def test_03_manual_builder_py_compile():
    run([str(PYTHON), "-m", "py_compile", "tools/build_manual_relatorios_tecnicos.py"], "manual builder")


def test_04_audit_50_py_compile():
    run([str(PYTHON), "-m", "py_compile", "tools/audit_project_50_tests.py"], "audit 50")


def test_05_static_offline_js_syntax():
    run([str(NODE), "--check", str(html_script("static/offline/index.html"))], "JS static/offline")


def test_06_docs_js_syntax():
    run([str(NODE), "--check", str(html_script("docs/index.html"))], "JS docs")


def test_07_static_coleta_js_syntax():
    run([str(NODE), "--check", str(html_script("static/coleta/index.html"))], "JS static/coleta")


def test_08_android_asset_js_syntax():
    run([str(NODE), "--check", str(html_script("android-apk/app/src/main/assets/offline/index.html"))], "JS Android asset")


def test_09_static_offline_sw_syntax():
    run([str(NODE), "--check", "static/offline/sw.js"], "SW static/offline")


def test_10_docs_sw_syntax():
    run([str(NODE), "--check", "docs/sw.js"], "SW docs")


def test_11_static_coleta_sw_syntax():
    run([str(NODE), "--check", "static/coleta/sw.js"], "SW static/coleta")


def test_12_android_sw_syntax():
    run([str(NODE), "--check", "android-apk/app/src/main/assets/offline/sw.js"], "SW Android")


def test_13_html_copies_synced():
    hashes = {sha(path) for path in HTML_FILES}
    assert_true(len(hashes) == 1, "Cópias HTML offline divergentes")


def test_14_no_radio_inputs():
    for path in HTML_FILES:
        assert_true('type="radio" name="tipo_atendimento"' not in read(path), f"Rádio antigo em {path}")


def test_15_four_attendance_checkboxes():
    for path in HTML_FILES:
        assert_true(read(path).count('type="checkbox" name="tipo_atendimento"') == 4, f"Checkboxes incorretos em {path}")


def test_16_app_version_current():
    for path in HTML_FILES:
        assert_true('const APP_VERSION = "2026.12.15.02";' in read(path), f"APP_VERSION incorreta em {path}")


def test_17_cache_names_current():
    expected = {
        "static/offline/sw.js": "agres-offline-v66",
        "static/coleta/sw.js": "agres-coleta-v59",
        "docs/sw.js": "agres-pages-offline-v62",
        "android-apk/app/src/main/assets/offline/sw.js": "agres-pages-offline-v62",
    }
    for path, cache in expected.items():
        assert_true(cache in read(path), f"Cache {cache} ausente em {path}")


def test_18_sw_precache_static_offline():
    content = read("static/offline/sw.js")
    for asset in ("./index.html", "./coleta_offline_agres.html", "./reset.html", "./manifest.webmanifest", "./logo_agres.png"):
        assert_true(asset in content, f"Asset {asset} ausente no SW static/offline")


def test_19_sw_precache_docs():
    content = read("docs/sw.js")
    for asset in ("./index.html", "./manifest.webmanifest", "./logo_agres.png"):
        assert_true(asset in content, f"Asset {asset} ausente no SW docs")


def test_20_manifest_pwa_valid():
    for path in ("docs/manifest.webmanifest", "static/offline/manifest.webmanifest", "android-apk/app/src/main/assets/offline/manifest.webmanifest"):
        data = json.loads(read(path))
        assert_true(data["display"] == "standalone", f"display inválido em {path}")
        assert_true(data["start_url"] == "./", f"start_url inválido em {path}")
        assert_true(data["icons"][0]["src"] == "./logo_agres.png", f"ícone inválido em {path}")


def test_21_logo_files_exist_and_nonempty():
    for path in ("docs/logo_agres.png", "static/offline/logo_agres.png", "android-apk/app/src/main/assets/offline/logo_agres.png", "assets/logo_agres.png"):
        assert_true((ROOT / path).stat().st_size > 1000, f"Logo ausente ou muito pequena: {path}")


def test_22_attendance_normalization_rules():
    ns = extract_app_functions({"normalizar_busca", "valor_para_texto", "limpar_texto", "normalizar_tipo_atendimento", "normalizar_tipos_atendimento"})
    normalize = ns["normalizar_tipos_atendimento"]
    cases = [
        (["suporte", "treinamento"], ["suporte", "treinamento"]),
        (["instalacao", "treinamento"], ["instalacao", "treinamento"]),
        (["validacao_homologacao", "treinamento"], ["validacao_homologacao"]),
        (["suporte", "instalacao"], ["suporte"]),
        ("homologação e treinamento", ["validacao_homologacao"]),
    ]
    for value, expected in cases:
        assert_true(normalize(value) == expected, f"Normalização inválida para {value!r}: {normalize(value)!r}")


def test_23_apply_attendance_markers():
    ns = extract_app_functions({"normalizar_busca", "valor_para_texto", "limpar_texto", "normalizar_tipo_atendimento", "normalizar_tipos_atendimento", "escolher_tipos_atendimento", "aplicar_tipos_atendimento"})
    data = {}
    ns["aplicar_tipos_atendimento"](data, ["instalacao", "treinamento"])
    assert_true(data["instalacao"] == "X" and data["treinamento"] == "X", "Instalação + treinamento não marcou X")
    assert_true(data["suporte"] == "" and data["validacao_homologacao"] == "", "Campos indevidos marcados")


def test_24_attendance_filename_labels():
    ns = extract_app_functions({"normalizar_busca", "valor_para_texto", "limpar_texto", "normalizar_tipo_atendimento", "normalizar_tipos_atendimento", "escolher_tipos_atendimento", "tipo_atendimento_para_nome"})
    assert_true(ns["tipo_atendimento_para_nome"]({"tipos_atendimento": ["suporte", "treinamento"]}) == "SUPORTE_TREINAMENTO", "Nome suporte+treinamento inválido")
    assert_true(ns["tipo_atendimento_para_nome"]({"tipos_atendimento": ["instalacao", "treinamento"]}) == "INSTALACAO_TREINAMENTO", "Nome instalação+treinamento inválido")
    assert_true(ns["tipo_atendimento_para_nome"]({"tipos_atendimento": ["validacao_homologacao", "treinamento"]}) == "VALIDACAO", "Nome validação exclusiva inválido")


def test_25_offline_exclusive_messages_present():
    html = read("static/offline/index.html")
    assert_true('input[name="tipo_atendimento"][value="validacao_homologacao"]' in html, "Correção de troca da validação ausente")
    assert_true("Suporte e Instalação não devem ser combinados" in html, "Mensagem suporte+instalação ausente")


def test_26_offline_package_contract():
    html = read("static/offline/index.html")
    for token in ("tipos_atendimento: []", "selecione o Tipo de Atendimento antes de exportar", "setDraftAttendanceTypes", "packageTextSync", "exported_at: new Date().toISOString()", "data_atendimento_final: dateForFileName()", "salvamento local não foi atualizado"):
        assert_true(token in html, f"Contrato offline ausente: {token}")


def test_27_offline_export_buttons_present():
    html = read("static/offline/index.html")
    for token in ("Exportar Pacote Relatório Offline", "Compartilhar Pacote Relatório Offline", "id=\"exportBtn\"", "exportDraft", "showDownloadFallback"):
        assert_true(token in html, f"Exportação offline ausente: {token}")


def test_28_offline_media_limits_present():
    html = read("static/offline/index.html")
    for token in ("MAX_IMAGE_FILE_BYTES", "MAX_AUDIO_FILE_BYTES", "MAX_PACKAGE_BYTES", "IMAGE_MAX_SIDE", "IMAGE_JPEG_QUALITY"):
        assert_true(token in html, f"Limite/compactação ausente: {token}")


def test_29_offline_persistence_present():
    html = read("static/offline/index.html")
    for token in ("indexedDB.open", "putDraft", "scheduleSave", "navigator.storage.persist"):
        assert_true(token in html, f"Persistência offline ausente: {token}")


def test_30_offline_location_present():
    html = read("static/offline/index.html")
    for token in ("navigator.geolocation", "localizacao_maps", "Abrir Maps"):
        assert_true(token in html, f"Localização offline ausente: {token}")


def test_31_offline_audio_present():
    html = read("static/offline/index.html")
    for token in ("MediaRecorder", "Gravar áudio", "Parar gravação", "is-recording"):
        assert_true(token in html, f"Áudio offline ausente: {token}")


def test_32_offline_signature_present():
    html = read("static/offline/index.html")
    for token in ("Assinar em tela cheia", "signatureModal", "setSignatureLandscape", "Limpar assinatura"):
        assert_true(token in html, f"Assinatura offline ausente: {token}")


def test_33_modelo_tags_docx_integrity():
    with zipfile.ZipFile(ROOT / "modelo_tags.docx") as archive:
        assert_true(archive.testzip() is None, "modelo_tags.docx corrompido")
    doc = Document(ROOT / "modelo_tags.docx")
    text = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    for token in ("{{ suporte }}", "{{ instalacao }}", "{{ treinamento }}", "{{ relato }}"):
        assert_true(token in text, f"Placeholder ausente no modelo: {token}")


def test_34_word_validation_header_exclusive():
    ns = extract_app_functions({"normalizar_busca", "valor_para_texto", "limpar_texto", "normalizar_tipo_atendimento", "normalizar_tipos_atendimento", "escrever_celula_servico", "aplicar_tipo_atendimento_word"})
    tmp = Path(tempfile.gettempdir()) / "agres_audit_validacao.docx"
    shutil.copy2(ROOT / "modelo_tags.docx", tmp)
    ns["aplicar_tipo_atendimento_word"](tmp, {"tipos_atendimento": ["validacao_homologacao", "treinamento"]})
    row_text = " | ".join(cell.text.replace("\n", "/") for cell in Document(tmp).tables[0].rows[0].cells)
    assert_true("VALIDAÇÃO/HOMOLOGAÇÃO" in row_text and "TREINAMENTO" not in row_text, f"Cabeçalho exclusivo inválido: {row_text}")


def test_35_manual_docx_integrity():
    path = ROOT / "MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx"
    with zipfile.ZipFile(path) as archive:
        assert_true(archive.testzip() is None, "Manual DOCX corrompido")
    doc = Document(path)
    assert_true(doc.styles["Normal"].font.name == "Arial", "Manual não está em Arial no estilo Normal")
    assert_true(round(doc.sections[0].top_margin.cm, 1) == 3.0, "Margem superior do manual incorreta")


def test_36_requirements_expected():
    req = read("requirements.txt")
    for token in ("streamlit==1.56.0", "google-genai==2.8.0", "docxtpl==0.20.2", "python-docx==1.2.0", "pillow==12.2.0"):
        assert_true(token in req, f"Dependência ausente: {token}")


def test_37_android_manifest_permissions():
    manifest = read("android-apk/app/src/main/AndroidManifest.xml")
    for token in ("android.permission.CAMERA", "android.permission.RECORD_AUDIO", "android.permission.ACCESS_FINE_LOCATION", "android.permission.ACCESS_COARSE_LOCATION"):
        assert_true(token in manifest, f"Permissão Android ausente: {token}")


def test_38_android_manifest_security():
    manifest = read("android-apk/app/src/main/AndroidManifest.xml")
    assert_true('android:usesCleartextTraffic="false"' in manifest, "Cleartext traffic deveria estar falso")
    assert_true('android:allowBackup="false"' in manifest, "Backup Android deveria estar falso")
    assert_true('android:maxSdkVersion="28"' in manifest, "WRITE_EXTERNAL_STORAGE sem maxSdkVersion esperado")


def test_39_android_gradle_version():
    gradle = read("android-apk/app/build.gradle")
    assert_true('versionName "1.0.20"' in gradle and "versionCode 21" in gradle, "Versão APK incorreta")
    assert_true("minSdk 26" in gradle and "targetSdk 35" in gradle, "SDK Android incorreto")


def test_40_android_mainactivity_bridge():
    main = read("android-apk/app/src/main/java/br/com/agres/relatorios/MainActivity.java")
    for token in ("APP_ORIGIN = \"https://agres-offline.local/\"", "addJavascriptInterface", "saveImage", "saveJson", "shareJson"):
        assert_true(token in main, f"Bridge Android ausente: {token}")


def test_41_android_share_json_no_text():
    main = read("android-apk/app/src/main/java/br/com/agres/relatorios/MainActivity.java")
    assert_true("Intent.EXTRA_STREAM" in main, "Compartilhamento não anexa arquivo")
    assert_true("Intent.EXTRA_TEXT" not in main and "Pacote JSON da coleta offline Agres" not in main, "Texto extra indevido no compartilhamento")


def test_42_android_camera_file_provider_security():
    provider = read("android-apk/app/src/main/java/br/com/agres/relatorios/CameraFileProvider.java")
    for token in ("contains(\"..\")", "getCanonicalFile", "MODE_READ_ONLY", "application/json"):
        assert_true(token in provider, f"Segurança/provider ausente: {token}")


def test_43_android_workflow_present():
    workflow = read(".github/workflows/build-android-apk.yml")
    for token in ("workflow_dispatch", "gradle --no-daemon :app:assembleDebug", "actions/upload-artifact@v4", "cp docs/index.html android-apk/app/src/main/assets/offline/index.html"):
        assert_true(token in workflow, f"Workflow APK incompleto: {token}")


def test_44_online_import_zip_json_present():
    app = read("app.py")
    for token in (
        "extrair_texto_pacote_offline",
        "ZipFile",
        "Pacote offline incompatível",
        "tipo_atendimento",
        "tipos_atendimento",
        "strict=False",
        "prompt_retentativa",
        "response_json_schema",
        "ler_dados_resposta_ia",
        "extrair_texto_resposta_ia",
        "IMAGENS PRIORITÁRIAS PARA IDENTIFICAÇÃO DOS EQUIPAMENTOS AGRES",
        "3. Evidências Fotográficas - Equipamento Agres",
    ):
        assert_true(token in app, f"Importação online incompleta: {token}")
    ns = extract_app_functions({"extrair_json_resposta"})
    resposta = '{"tipo_atendimento": "validacao_homologacao", "equipamentos": "Tela instalada: ISO31OFP\nS/N: 046059"}'
    dados = ns["extrair_json_resposta"](resposta)
    assert_true("S/N: 046059" in dados["equipamentos"], "Parser da IA não recuperou quebra de linha em string JSON")
    ns_equipamentos = extract_app_functions(
        {
            "valor_para_texto",
            "limpar_texto",
            "normalizar_busca",
            "codigo_modelo_isoview",
            "rotulo_modelo_isoview",
            "expandir_modelos_isoview_texto",
            "normalizar_modelos_equipamentos_agres",
            "formatar_equipamentos_agres",
        }
    )
    formatado = ns_equipamentos["formatar_equipamentos_agres"](
        "Tela instalada: AGRONAVE7\nS/N: L10071A414910842\nECU: ISOBOXSPRAYER\nSW: 1.4.14\nModelo: ISO31OFP"
    )
    assert_true("Tela instalada: agroNave 7" in formatado, "Modelo de tela Agres não foi padronizado")
    assert_true("ECU: isoBox Sprayer" in formatado, "Modelo de ECU Agres não foi padronizado")
    assert_true("Modelo: ISO31OFP" in formatado, "Modelo isoView não foi preservado como código")
    ns_fallback = extract_app_functions(
        {
            "valor_para_texto",
            "limpar_texto",
            "normalizar_busca",
            "codigo_modelo_isoview",
            "rotulo_modelo_isoview",
            "expandir_modelos_isoview_texto",
            "normalizar_modelos_equipamentos_agres",
            "formatar_equipamentos_agres",
            "extrair_equipamentos_fallback_contexto",
        }
    )
    fallback_equip = ns_fallback["extrair_equipamentos_fallback_contexto"](
        "versão do isoview 03.04.01 e ECU isoBox Spreader 1.2.7 proprietária"
    )
    assert_true("Tela instalada: isoView" in fallback_equip, "Fallback não identificou isoView no contexto")
    assert_true("Aplicação: 03.04.01" in fallback_equip, "Fallback não identificou versão do isoView")
    assert_true("ECU: isoBox Spreader" in fallback_equip and "SW: 1.2.7" in fallback_equip, "Fallback não identificou ECU/SW")


def test_45_online_generation_guardrails_present():
    app = read("app.py")
    for token in (
        "pronto_para_geracao",
        "tecnico_agres_salvo",
        "data_final_salva",
        "Gerar relatório técnico agora",
        "Não copiar para o relato listas de parâmetros",
        "resumir_equipamentos_para_relato",
    ):
        assert_true(token in app, f"Guardrail de geração ausente: {token}")
    ns = extract_app_functions(
        {
            "valor_para_texto",
            "limpar_texto",
            "normalizar_busca",
            "finalizar_frase",
            "resumir_equipamentos_para_relato",
            "montar_complemento_rastreabilidade",
        }
    )
    complemento = ns["montar_complemento_rastreabilidade"](
        {
            "cliente_local": "Cliente Teste",
            "equipamentos": "Tela instalada: agroNave 7\nS/N: L10071\nAplicação: 2.2.5\nComando de pulverização: ArAG",
            "configuracoes": "Largura: 8,96 m\nBicos por seção: 8",
            "calibracoes": "Vazão aferida: 120 L/min",
        }
    )
    assert_true("S/N: L10071" in complemento and "Aplicação: 2.2.5" in complemento, "Identificação essencial do equipamento saiu do relato")
    assert_true("Largura: 8,96" not in complemento and "Vazão aferida" not in complemento, "Configurações/calibrações foram duplicadas no relato")
    assert_true("Comando de pulverização" not in complemento, "Descrição não essencial de equipamento foi duplicada no relato")


def test_46_online_zip_final_present():
    app = read("app.py")
    for token in ("gerar_pacote_relatorio", "FOTOS DO ATENDIMENTO", "Baixar Word + fotos (.zip)"):
        assert_true(token in app, f"ZIP final incompleto: {token}")


def test_47_release_packages_rebuild_and_integrity():
    run([str(PYTHON), "build_release_packages.py"], "build_release_packages")
    for zip_name in ("arquivos_finais_github.zip", "agres_offline_android_project.zip", "agres_offline_iphone_ipad_pwa.zip"):
        zip_names(zip_name)


def test_48_release_packages_no_secrets():
    for zip_name in ("arquivos_finais_github.zip", "agres_offline_android_project.zip", "agres_offline_iphone_ipad_pwa.zip"):
        names = zip_names(zip_name)
        assert_true(not any(name.endswith("/secrets.toml") or name == "secrets.toml" for name in names), f"secrets.toml vazou em {zip_name}")


def test_49_release_packages_required_files():
    expected = {
        "arquivos_finais_github.zip": ("app.py", "docs/index.html", "static/offline/index.html", "android-apk/app/build.gradle", "modelo_tags.docx"),
        "agres_offline_android_project.zip": ("android-apk/app/src/main/assets/offline/index.html", "android-apk/app/build.gradle", ".github/workflows/build-android-apk.yml"),
        "agres_offline_iphone_ipad_pwa.zip": ("docs/index.html", "docs/sw.js", "docs/manifest.webmanifest", "docs/logo_agres.png"),
    }
    for zip_name, required in expected.items():
        names = zip_names(zip_name)
        missing = [name for name in required if name not in names]
        assert_true(not missing, f"Arquivos ausentes em {zip_name}: {missing}")


def test_50_no_stale_release_references():
    stale = (
        "1.0.17",
        "2026.06.18.26",
        "2026.07.21.02",
        "agres-pages-offline-v52",
        "agres-offline-v56",
        "agres-coleta-v49",
        "agres-pages-offline-v59",
        "agres-offline-v63",
        "agres-coleta-v56",
    )
    for path in ("ARQUIVOS_DE_ENTREGA.md", "CHECKLIST_LIBERACAO_CAMPO.md", "RELATORIO_AUDITORIA_FINAL.md", "build_release_packages.py", "android-apk/app/build.gradle"):
        content = read(path)
        found = [token for token in stale if token in content]
        assert_true(not found, f"Referências antigas em {path}: {found}")


TESTS = [
    ("app.py compila", test_01_app_py_compile),
    ("build_release_packages.py compila", test_02_build_release_py_compile),
    ("gerador do manual compila", test_03_manual_builder_py_compile),
    ("script de 50 testes compila", test_04_audit_50_py_compile),
    ("JS static/offline compila", test_05_static_offline_js_syntax),
    ("JS docs compila", test_06_docs_js_syntax),
    ("JS static/coleta compila", test_07_static_coleta_js_syntax),
    ("JS Android asset compila", test_08_android_asset_js_syntax),
    ("SW static/offline compila", test_09_static_offline_sw_syntax),
    ("SW docs compila", test_10_docs_sw_syntax),
    ("SW static/coleta compila", test_11_static_coleta_sw_syntax),
    ("SW Android compila", test_12_android_sw_syntax),
    ("HTMLs offline sincronizados", test_13_html_copies_synced),
    ("sem radios antigos", test_14_no_radio_inputs),
    ("4 checkboxes de atendimento", test_15_four_attendance_checkboxes),
    ("APP_VERSION atual", test_16_app_version_current),
    ("caches atuais", test_17_cache_names_current),
    ("precache static/offline completo", test_18_sw_precache_static_offline),
    ("precache docs completo", test_19_sw_precache_docs),
    ("manifestos PWA válidos", test_20_manifest_pwa_valid),
    ("logos presentes", test_21_logo_files_exist_and_nonempty),
    ("normalização de tipos", test_22_attendance_normalization_rules),
    ("marcadores de atendimento", test_23_apply_attendance_markers),
    ("nomes de tipo para arquivo", test_24_attendance_filename_labels),
    ("mensagens de exclusividade", test_25_offline_exclusive_messages_present),
    ("contrato do pacote offline", test_26_offline_package_contract),
    ("botões de exportação offline", test_27_offline_export_buttons_present),
    ("limites de mídia offline", test_28_offline_media_limits_present),
    ("persistência offline", test_29_offline_persistence_present),
    ("localização offline", test_30_offline_location_present),
    ("áudio offline", test_31_offline_audio_present),
    ("assinatura offline", test_32_offline_signature_present),
    ("modelo Word íntegro", test_33_modelo_tags_docx_integrity),
    ("cabeçalho Word validação exclusiva", test_34_word_validation_header_exclusive),
    ("manual DOCX íntegro", test_35_manual_docx_integrity),
    ("requirements corretos", test_36_requirements_expected),
    ("permissões Android", test_37_android_manifest_permissions),
    ("segurança Android manifest", test_38_android_manifest_security),
    ("versão Gradle Android", test_39_android_gradle_version),
    ("bridge Android", test_40_android_mainactivity_bridge),
    ("compartilhamento Android sem texto extra", test_41_android_share_json_no_text),
    ("CameraFileProvider seguro", test_42_android_camera_file_provider_security),
    ("workflow APK presente", test_43_android_workflow_present),
    ("importação online ZIP/JSON", test_44_online_import_zip_json_present),
    ("guardrails de geração online", test_45_online_generation_guardrails_present),
    ("ZIP final do relatório", test_46_online_zip_final_present),
    ("pacotes finais íntegros", test_47_release_packages_rebuild_and_integrity),
    ("pacotes sem secrets", test_48_release_packages_no_secrets),
    ("pacotes com arquivos necessários", test_49_release_packages_required_files),
    ("sem referências antigas", test_50_no_stale_release_references),
]


def main() -> int:
    failures = []
    for index, (name, fn) in enumerate(TESTS, start=1):
        try:
            fn()
            print(f"OK {index:02d} - {name}")
        except Exception as exc:
            message = f"ERRO {index:02d} - {name}: {exc}"
            failures.append(message)
            print(message)
    if failures:
        print("\nFalhas encontradas:")
        print("\n".join(failures))
        return 1
    print("\nTodos os 50 testes passaram.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
