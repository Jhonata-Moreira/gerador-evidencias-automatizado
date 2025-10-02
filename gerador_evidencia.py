import os
from datetime import datetime
from docx import Document
from enum import Enum

class TextAcao(Enum):
    ACAO_1 = "[Acão]"
    ACAO_2 = "[Acão]"
    ACAO_3 = "[Acão]"

class TextResultado(Enum):
    RESULTADO_1 = "[Resultado]"
    RESULTADO_2 = "[Resultado]"
    RESULTADO_3 = "[Resultado]"     

def get_latest_print_order(base_path):
    folders = [f for f in os.listdir(base_path) if os.path.isdir(os.path.join(base_path))]
    folders.sort(key=lambda date: datetime.strptime(date, "%d-%m-%Y"), reverse=True)
    return os.path.join(base_path, folders[0]) if folders else None

def gera_evidencia_docx():
    base_path = "prints"
    lastet_folder = get_latest_print_order(base_path)

    if not lastet_folder:
        print("Nenhuma pasta de prints encontrada")
        return
    
    today_date = datetime.now().strftime("%d%m%Y")
    docx_filename = f"UST_{today_date}_cliente_perfil.docx"
    document = Document()
    document.add_paragraph(f"----------------------------------------------------- Evidencias Automatizadas ------------------------------------------------------------"
                           f"\n Executor de testes Josue Messias............... Data da execução: {datetime.now().strftime("%d/%m/%Y")}")
    
    for file in sorted(os.listdir(lastet_folder)):
        if file.endswith(".png") or file.endswith(".jpg") or file.endswith(".jpeg"):
            try:
                print_number = int(file[0])
            except ValueError:
                print(f"Arquivo {file} ignorado (Nome inválido).")
                continue

            text = TextAcao[
                f"ACAO_{print_number}"].value if f"ACAO_{print_number}" in TextAcao.__members__ else "[Ação] - Segue evidencia"
            
            text1 = TextResultado[
                f"RESULTADO_{print_number}"].value if f"RESULTADO_{print_number}" in TextResultado.__members__ else "[Resultado] - Segue evidencia"
            
            document.add_paragraph(text)
            document.add_paragraph(text1)
            document.add_picture(os.path.join(lastet_folder, file))

    document.save(docx_filename)
    print(f"Arquivo {docx_filename} gerado com sucesso")


if __name__ == "__main__":
    gera_evidencia_docx()