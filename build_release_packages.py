from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

root = Path(__file__).resolve().parent
main_zip = root / "arquivos_finais_github.zip"
apk_zip = root / "agres_offline_android_project.zip"
ios_zip = root / "agres_offline_iphone_ipad_pwa.zip"
online_zip = root / "atualizacao_gerador_online_2026.10.20.01.zip"
dirs = (".github", "android-apk", "assets", "docs", "static")
files = (
    ".gitignore", ".streamlit/config.toml", ".streamlit/secrets.toml.example",
    "app.py", "requirements.txt", "modelo_tags.docx", "iniciar_app_local.bat",
    "GUIA_OFFLINE_IPAD.md", "GERAR_APK_PELO_GITHUB.md",
    "RELATORIO_AUDITORIA_FINAL.md", "CHECKLIST_LIBERACAO_CAMPO.md",
    "MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx",
    "ARQUIVOS_DE_ENTREGA.md",
    "ATUALIZACAO_GERADOR_2026.10.05.01.md", "ATUALIZACAO_GERADOR_2026.10.05.02.md", "build_release_packages.py",
    "ATUALIZACAO_GERADOR_2026.10.20.01.md",
    "ATUALIZACAO_OFFLINE_2026.12.15.01.md",
    "ATUALIZACAO_OFFLINE_2026.12.15.02.md",
    "tools/test_offline_drag_photos.cjs",
    "tools/test_offline_drag_audio.cjs",
    "tools/audit_project_50_tests.py", "tools/test_online_multilingual.py",
    "tools/validate_online_live.py", "tools/validate_offline_package.py",
    "tools/test_location_identification.py",
)


def allowed(path: Path) -> bool:
    relative = path.relative_to(root)
    return (
        path.is_file()
        and not {"__pycache__", ".gradle", "build"}.intersection(relative.parts)
        and path.name != "secrets.toml"
        and path.suffix.lower() not in {".pyc", ".log"}
        and path.name not in {main_zip.name, apk_zip.name, ios_zip.name, online_zip.name}
    )


for target in (main_zip, apk_zip, ios_zip, online_zip):
    target.unlink(missing_ok=True)

with ZipFile(main_zip, "w", ZIP_DEFLATED) as output:
    selected = [path for directory in dirs for path in (root / directory).rglob("*")]
    selected += [root / name for name in files]
    for path in sorted({path for path in selected if allowed(path)}):
        output.write(path, path.relative_to(root).as_posix())

with ZipFile(apk_zip, "w", ZIP_DEFLATED) as output:
    android_dirs = (".github", "android-apk", "docs")
    selected = [path for directory in android_dirs for path in (root / directory).rglob("*")]
    selected += [
        root / "GERAR_APK_PELO_GITHUB.md",
        root / "MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx",
    ]
    for path in sorted({path for path in selected if allowed(path)}):
        output.write(path, path.relative_to(root).as_posix())

with ZipFile(ios_zip, "w", ZIP_DEFLATED) as output:
    docs_root = root / "docs"
    for path in sorted(path for path in docs_root.rglob("*") if allowed(path)):
        output.write(path, path.relative_to(root).as_posix())
    for name in ("GUIA_OFFLINE_IPAD.md", "MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx"):
        path = root / name
        if allowed(path):
            output.write(path, path.name)

with ZipFile(online_zip, "w", ZIP_DEFLATED) as output:
    for name in ("app.py", "requirements.txt", "ATUALIZACAO_GERADOR_2026.10.20.01.md"):
        output.write(root / name, name)

for target in (main_zip, apk_zip, ios_zip, online_zip):
    with ZipFile(target) as archive:
        assert archive.testzip() is None
        assert not any(name.endswith("/secrets.toml") or name == "secrets.toml" for name in archive.namelist())
        print(f"{target.name}: {len(archive.namelist())} arquivos, {target.stat().st_size} bytes")
