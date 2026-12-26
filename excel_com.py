"""Base segura para automação via Excel COM. A escrita só é permitida com mapa validado."""
from pathlib import Path
import shutil
import time

def create_working_copy(source_xlsb, output_xlsb):
    source = Path(source_xlsb)
    output = Path(output_xlsb)
    if source.resolve() == output.resolve():
        raise ValueError("O destino tem de ser diferente do ficheiro original.")
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)
    return output

def open_excel_copy(path, visible=True):
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Instale pywin32 para utilizar a automação Excel.") from exc
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = visible
    excel.DisplayAlerts = False
    excel.EnableEvents = True
    excel.AskToUpdateLinks = False
    workbook = excel.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0, ReadOnly=False)
    return excel, workbook

def find_anchor(workbook, sheet_name, label):
    sheet = workbook.Worksheets(sheet_name)
    found = sheet.Cells.Find(
        What=label, After=sheet.Cells(1, 1),
        LookIn=-4163, LookAt=2, SearchOrder=1, SearchDirection=1,
        MatchCase=False
    )
    if found is None:
        raise RuntimeError(f"Não foi encontrada a âncora '{label}' na folha '{sheet_name}'.")
    return found.Row, found.Column

def write_cells_sequentially(sheet, operations, delay_seconds=0.15):
    """
    operations: lista ordenada de {"cell": "B146", "value": "..."}.
    Cada célula é escrita isoladamente. Eventos Excel ficam ativos.
    ATENÇÃO: só chamar depois de validar o perfil e as ações necessárias para abrir linhas.
    """
    written = []
    for operation in operations:
        address = operation["cell"]
        value = operation.get("value")
        target = sheet.Range(address)
        if target.MergeCells:
            target = target.MergeArea.Cells(1, 1)
        if target.HasFormula:
            raise RuntimeError(f"Recusada escrita sobre fórmula em {address}.")
        if target.Locked:
            raise RuntimeError(f"Célula protegida/bloqueada: {address}.")
        target.Value = value
        # Dar tempo ao Excel/VBA para processar o evento de alteração.
        sheet.Application.Calculate()
        time.sleep(delay_seconds)
        written.append(address)
    return written

def close_excel(excel, workbook, save=True):
    try:
        if workbook is not None:
            workbook.Save() if save else None
            workbook.Close(SaveChanges=save)
    finally:
        if excel is not None:
            excel.Quit()
