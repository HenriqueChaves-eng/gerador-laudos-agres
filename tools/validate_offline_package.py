import argparse
import json
import shutil
import sys
import time
import tomllib
import uuid
import zipfile
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".qa_deps"))
from google import genai
from PIL import Image, ImageOps, UnidentifiedImageError
from docx import Document
from test_online_multilingual import load_app_functions


def validate_package(source, live=False):
    source = Path(source).resolve()
    original = source.read_bytes()
    original_hash = sha256(original).hexdigest()
    output = ROOT / "teste_auditoria_final_codex" / "pacotes_reais" / source.stem
    draft = output / "rascunho"
    reports = output / "relatorio"
    draft.mkdir(parents=True, exist_ok=True)
    reports.mkdir(parents=True, exist_ok=True)
    app = load_app_functions()
    app.update(shutil=shutil, BytesIO=BytesIO, ImageOps=ImageOps,
               UnidentifiedImageError=UnidentifiedImageError, uuid=uuid)
    upload = SimpleNamespace(name=source.name, type="application/zip" if source.suffix.lower() == ".zip" else "application/json",
                             getvalue=lambda: original)
    if source.suffix.lower() == ".zip":
        with zipfile.ZipFile(BytesIO(original)) as archive:
            assert archive.testzip() is None, "ZIP com erro de integridade"
    package_text, _ = app["extrair_texto_pacote_offline"](upload)
    package = json.loads(package_text)
    manifesto = app["importar_pacote_offline"](upload, draft, app["novo_manifesto_rascunho"]())
    audios, header, evidence, extra, signatures = app["caminhos_salvos_rascunho"](draft, manifesto)
    stats = manifesto["importacao_offline"]
    assert stats["audios_recebidos"] == stats["audios_salvos"]
    assert stats["imagens_recebidas"] == stats["imagens_salvas"]
    assert not stats["erros_audio"] and not stats["erros_imagem"]
    for key in ("data_atendimento_inicio", "data_atendimento_final", "tecnico_agres_responsavel"):
        assert manifesto[key] == package[key], f"Metadado alterado: {key}"
    assert len(audios) == len(package.get("audios", []))
    assert sum(bool(item) for item in header.values()) == sum(bool(item) for item in package.get("cabecalho", {}).values())
    for key in app["CATEGORIAS_EVIDENCIAS"]:
        assert len(evidence[key]) == len(package.get("evidencias", {}).get(key, [])), f"Foto perdida: {key}"
    photo_paths = [path for path in header.values() if path]
    photo_paths += [path for paths in evidence.values() for path in paths] + extra
    signature_paths = [item["caminho"] for item in signatures if item.get("caminho")]
    for path in photo_paths + signature_paths:
        with Image.open(path) as image:
            image.verify()
    priority = app["selecionar_imagens_equipamentos_agres"](header, evidence)
    results = {"generator_version": app["VERSAO_GERADOR"], "package_version": package.get("app_version"),
               "original_sha256": original_hash, "import": stats,
               "photos": len(photo_paths), "signature_images": len(signature_paths),
               "priority_images": len(priority), "live": live}
    print(f"Importacao OK: {len(audios)} audios, {len(photo_paths)} fotos, {len(signature_paths)} assinatura(s); {len(priority)} imagens para IA.", flush=True)
    client = None
    try:
        if live:
            config = tomllib.loads((ROOT / ".streamlit/secrets.toml").read_text(encoding="utf-8-sig"))
            client = genai.Client(api_key=config["GOOGLE_API_KEY"])
            app["MODELO_GEMINI"] = str(config.get("GEMINI_MODEL", "gemini-2.5-flash")).removeprefix("models/")
            calls = []

            def generate_content(**kwargs):
                start = time.monotonic()
                response = client.models.generate_content(**kwargs)
                calls.append({"seconds": round(time.monotonic() - start, 2),
                              "finish_reasons": [str(candidate.finish_reason) for candidate in response.candidates or []]})
                if kwargs["config"].response_json_schema is None:
                    (output / f"leitura_auxiliar_{len(calls)}.txt").write_text(app["extrair_texto_resposta_ia"](response), encoding="utf-8")
                print(f"IA: chamada {len(calls)} concluida em {calls[-1]['seconds']}s.", flush=True)
                return response

            app["genai_client"] = SimpleNamespace(files=client.files, models=SimpleNamespace(generate_content=generate_content))
            context = app["contexto_manifesto_para_geracao"](manifesto)
            location = app["resolver_localizacao_atendimento"](manifesto.get("localizacao_maps", ""))
            if location:
                context += f"\nMunicípio/UF do ponto informado, identificado por malhas do IBGE: {location['cidade']}/{location['uf']}."
            print("Localizacao: " + (f"{location['cidade']}/{location['uf']}" if location else "nao confirmada"), flush=True)
            data = app["processar_atendimento_completo"](audios, context, priority)
            data["localizacao_maps"] = manifesto.get("localizacao_maps") or data.get("localizacao_maps", "")
            app["aplicar_localizacao_confirmada"](data, location)
            data["contexto_coleta"] = context
            data["data_visita"] = app["formatar_periodo_atendimento"](manifesto["data_atendimento_inicio"], manifesto["data_atendimento_final"])
            data["data_atendimento_final"] = manifesto["data_atendimento_final"]
            data["tecnico_agres_responsavel"] = manifesto["tecnico_agres_responsavel"]
            data["tecnicos"] = manifesto["tecnico_agres_responsavel"]
            app["aplicar_tipos_atendimento"](data, manifesto["tipos_atendimento"])
            for key, signature_config in app["ASSINATURAS_RESPONSAVEIS"].items():
                name = app["limpar_texto"](manifesto.get("responsaveis", {}).get(key, ""))
                if name:
                    data[signature_config["campo"]] = name
            (output / "dados_gerados.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            word = app["gerar_docx"](data, evidence, header, reports, manifesto["legendas_evidencias"], signatures)
            final_zip = app["gerar_pacote_relatorio"](word, evidence, extra, header, reports,
                                                      manifesto["legendas_evidencias"], signatures)
            with zipfile.ZipFile(word) as word_zip:
                assert word_zip.testzip() is None, "Word corrompido"
            with zipfile.ZipFile(final_zip) as archive:
                assert archive.testzip() is None, "ZIP final corrompido"
                pictures = [name for name in archive.namelist() if name.startswith("FOTOS DO ATENDIMENTO/")]
                assert len(pictures) == len(photo_paths) + len(signature_paths), "Imagem ausente no ZIP final"
            doc = Document(word)
            all_text = "\n".join(p.text for p in app["iterar_paragrafos_word"](doc))
            assert manifesto["tecnico_agres_responsavel"] in all_text, "Tecnico ausente no Word"
            assert word.name.startswith(manifesto["data_atendimento_final"] + "_"), "Data incorreta no nome do Word"
            assert len(doc.element.xpath(".//w:drawing")) >= len(photo_paths) + len(signature_paths)
            for item in signatures:
                for key in ("nome", "representa"):
                    if item.get(key):
                        assert item[key] in all_text, f"Assinatura sem {key}"
            results.update(language=data["idioma_relatorio"], ai_calls=calls, word=str(word), zip=str(final_zip),
                           narrative_words=len(data["relato"].split()), zip_images=len(pictures))
            print(f"Geracao OK: idioma={data['idioma_relatorio']}; relato={results['narrative_words']} palavras; ZIP={len(pictures)} imagens.", flush=True)
            print(f"WORD: {word}", flush=True)
            print(f"ZIP: {final_zip}", flush=True)
    finally:
        if client:
            client.close()
        results["original_unchanged"] = sha256(source.read_bytes()).hexdigest() == original_hash
        (output / "validacao.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    assert results["original_unchanged"], "Arquivo original alterado"


def main():
    parser = argparse.ArgumentParser(description="Validar importacao e geracao de um pacote offline em pasta isolada.")
    parser.add_argument("package", type=Path)
    parser.add_argument("--live", action="store_true", help="Usar a IA configurada e gerar Word/ZIP reais.")
    args = parser.parse_args()
    validate_package(args.package, args.live)


if __name__ == "__main__":
    main()
