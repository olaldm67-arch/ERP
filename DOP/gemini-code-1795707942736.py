import os

ROOT_DIR = "."
OUT_FILE = "project_bundle.txt"

INCLUDE_EXT = {".py", ".sql", ".json", ".ini", ".cfg", ".txt", ".md"}
EXCLUDE_DIRS = {"__pycache__", ".git", ".venv", "venv", ".vscode", "logs", "build", "dist"}
EXCLUDE_FILES = {OUT_FILE, "pack_project.py"}
MAX_FILE_KB = 500  # Пропускаем слишком крупные текстовые дампы и логи


def main():
    collected = []

    for root, dirs, files in os.walk(ROOT_DIR):
        dirs[:] = sorted(d for d in dirs if d not in EXCLUDE_DIRS)
        for fname in sorted(files):
            if fname in EXCLUDE_FILES:
                continue
            ext = os.path.splitext(fname)[1].lower()
            if ext not in INCLUDE_EXT:
                continue
            full_path = os.path.join(root, fname)
            if os.path.getsize(full_path) > MAX_FILE_KB * 1024:
                continue
            rel_path = os.path.relpath(full_path, ROOT_DIR)
            collected.append((rel_path, full_path))

    with open(OUT_FILE, "w", encoding="utf-8") as out:
        out.write("=== СТРУКТУРА ПРОЕКТА ===\n")
        for rel_path, _ in collected:
            out.write(f"- {rel_path}\n")
        out.write("\n")

        for rel_path, full_path in collected:
            try:
                with open(full_path, "r", encoding="utf-8") as f:
                    content = f.read()
            except UnicodeDecodeError:
                with open(full_path, "r", encoding="cp1251", errors="replace") as f:
                    content = f.read()

            out.write(f"\n{'=' * 60}\n")
            out.write(f"FILE: {rel_path}\n")
            out.write(f"{'=' * 60}\n")
            out.write(content)
            if not content.endswith("\n"):
                out.write("\n")

    size_kb = os.path.getsize(OUT_FILE) / 1024
    print(f"Готово! Собрано файлов: {len(collected)}, файл: {OUT_FILE} ({size_kb:.1f} КБ)")


if __name__ == "__main__":
    main()