import json
import sys
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".qa_deps"))
from google import genai
from test_online_multilingual import SAMPLES, load_app_functions


def main():
    config = tomllib.loads((ROOT / ".streamlit/secrets.toml").read_text(encoding="utf-8-sig"))
    client = genai.Client(api_key=config["GOOGLE_API_KEY"])
    app = load_app_functions()
    app["genai_client"] = client
    app["MODELO_GEMINI"] = str(config.get("GEMINI_MODEL", "gemini-2.5-flash")).removeprefix("models/")
    results = []
    try:
        for language, narrative in SAMPLES.items():
            context = narrative + "\n\nTécnico Responsável Agres: Henrique Chaves.\nTipo de Atendimento selecionado: Suporte.\nPeríodo do atendimento: 01 a 03/10/2026.\nFotos de cabeçalho do relatório: 0 imagem(ns) anexada(s)."
            try:
                data = app["processar_atendimento_completo"]([], context)
                ok = data["idioma_relatorio"] == language and len(data["relato"].split()) >= 30
                results.append({"input_language": language, "output_language": data["idioma_relatorio"], "passed": ok})
                print(f"{language}: idioma retornado={data['idioma_relatorio']}; {'OK' if ok else 'FALHOU'}", flush=True)
            except Exception as error:
                # Do not print provider messages or credentials in validation logs.
                cause = error.__cause__ or error
                results.append({"input_language": language, "passed": False, "error_type": type(cause).__name__, "status_code": getattr(cause, "code", None)})
                print(f"{language}: teste externo não concluído ({type(cause).__name__}, código {getattr(cause, 'code', 'indisponível')})", flush=True)
                break
    finally:
        client.close()
    folder = ROOT / "teste_auditoria_final_codex" / "multilingual"
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "live_results.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if len(results) == 3 and all(r["passed"] for r in results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
