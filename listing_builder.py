import os
from docx import Document
from docx.shared import Pt


def collect_py_files_to_docx(directory, output_file='all_py_code.docx'):
    """
    Собирает все файлы .py из заданного каталога и подкаталогов
    и записывает их код в файл .docx с заголовками для каждого файла.
    Сохраняет отступы и форматирование, используя моноширинный шрифт.
    """
    doc = Document()

    for root, dirs, files in os.walk(directory):
        for file in files:
            if file.endswith('.py'):
                # Получаем относительный путь к файлу из базового каталога
                rel_path = os.path.relpath(os.path.join(root, file), directory)

                # Добавляем заголовок
                heading = doc.add_heading(f"Файл {rel_path}", level=1)

                # Читаем код
                file_path = os.path.join(root, file)
                with open(file_path, 'r', encoding='utf-8') as f:
                    code = f.read()

                # Добавляем текст
                p = doc.add_paragraph()
                run = p.add_run(code)
                run.font.name = 'Courier New' # Моноширинный для лучшего отображения отступов
                run.font.size = Pt(10)

                # Тут можно добавить разрыв страницы после конца каждого файла
                # doc.add_page_break()

    # Сохраняем документ
    doc.save(output_file)
    print(f"Document saved as {output_file}")


if __name__ == "__main__":
    directory = r"C:\Your\Directory" # Поменяйте
    collect_py_files_to_docx(directory)