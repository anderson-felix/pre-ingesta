"""Cria somente dados sintéticos no diretório do exemplo; não executa o fluxo."""

from pathlib import Path
from openpyxl import Workbook


def generate(root):
    inbox = Path(root) / "examples/inbox"
    inbox.mkdir(parents=True, exist_ok=True)
    (inbox / "balancete_202601.csv").write_bytes(
        'Código;Descrição;Valor\n001;"ação, com ""aspas""\ne outra linha";123456789012345.67\n002;NA;10.50\n'.encode("cp1252"))
    (inbox / "Memoria_calculo_emitidas_202601.txt").write_bytes(b"Codigo;Descricao\r\n001;Memoria\r\n")
    wb = Workbook()
    wb.remove(wb.active)
    for title in ("BASE_PREMIOS", "BASE_SINISTROS"):
        sheet = wb.create_sheet(title)
        sheet.append(["Codigo", "Valor"])
        sheet.append(["0001", "123.45"])
    wb.save(inbox / "RVNE_IBNR_202601.xlsx")
    wb.close()
    wb = Workbook()
    wb.active.title = "GRUPO_RAMOS"
    wb.active.append(["Codigo", "Descricao"])
    wb.active.append(["001", "Mapeamento"])
    wb.save(inbox / "GRUPO_RAMOS_SUSEP.xlsx")
    wb.close()
    return inbox


if __name__ == "__main__":
    print(generate(Path(__file__).resolve().parents[1]))
