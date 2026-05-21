import re

import win32com.client


DEFAULT_TRANSACTION = "IW53"
DEFAULT_NOTE_FIELD_IDS = (
    "wnd[0]/usr/ctxtRIWO00-QMNUM",
    "wnd[0]/usr/ctxtQMEL-QMNUM",
    "wnd[0]/usr/ctxtVIQMEL-QMNUM",
)
DEFAULT_DESCRIPTION_IDS = (
    # Preencha pela interface depois de listar os controles da sua tela.
)
DEFAULT_MEASURES_TAB_ID = "wnd[0]/usr/tabsTAB_GROUP_10/tabp10\\TAB11"
DEFAULT_MEASURE_TEXT_BUTTON_ID = (
    "wnd[0]/usr/tabsTAB_GROUP_10/tabp10\\TAB11/"
    "ssubSUB_GROUP_10:SAPLIQS0:7120/"
    "tblSAPLIQS0MASSNAHMEN_VIEWER/btnQMICON-LTMASS[5,1]"
)
MEASURE_TEXT_BUTTON_MARKER = "btnQMICON-LTMASS"
TEXT_LINE_MARKERS = (
    "RSTXT-TXLINE",
    "RTEXTLINE",
    "TLINE-TDLINE",
    "TXLINE",
)


def get_session():
    sap_gui = win32com.client.GetObject("SAPGUI")
    application = sap_gui.GetScriptingEngine
    connection = application.Children(0)
    return connection.Children(0)


def walk_controls(control, depth=0):
    indent = "  " * depth
    text = getattr(control, "Text", "")
    name = getattr(control, "Name", "")
    print(f"{indent}{control.Id} | {control.Type} | {name} | {text}")

    for index in range(control.Children.Count):
        walk_controls(control.Children(index), depth + 1)


def read_control_text(session, control_id):
    control = session.findById(control_id)

    if hasattr(control, "Text"):
        return control.Text

    if hasattr(control, "GetLineText"):
        lines = []
        for index in range(control.LineCount):
            lines.append(control.GetLineText(index))
        return "\n".join(lines)

    raise TypeError(f"O controle {control_id} nao expoe texto diretamente.")


def find_first_existing(session, control_ids):
    last_error = None

    for control_id in control_ids:
        if not control_id:
            continue
        try:
            return session.findById(control_id)
        except Exception as error:
            last_error = error

    raise LookupError(f"Nenhum controle encontrado. Ultimo erro: {last_error}")


def find_controls_by_id_part(control, id_part):
    matches = []
    control_id = getattr(control, "Id", "")
    if id_part in control_id:
        matches.append(control)

    for child in _children(control):
        matches.extend(find_controls_by_id_part(child, id_part))

    return matches


def measure_button_row(control):
    control_id = getattr(control, "Id", "")
    match = re.search(r"btnQMICON-LTMASS\[\d+,(\d+)\]", control_id)
    if not match:
        return 9999
    return int(match.group(1))


def dump_controls(control, output, depth=0):
    indent = "  " * depth
    text = getattr(control, "Text", "")
    name = getattr(control, "Name", "")
    output.write(f"{indent}{control.Id} | {control.Type} | {name} | {text}\n")

    for index in range(control.Children.Count):
        dump_controls(control.Children(index), output, depth + 1)


def save_controls_dump(session, file_path):
    with open(file_path, "w", encoding="utf-8") as output:
        dump_controls(session.findById("wnd[0]"), output)


def open_service_note(session, note, transaction=DEFAULT_TRANSACTION, note_field_id=""):
    note = str(note).strip()
    if not note:
        raise ValueError("Nota vazia.")

    if transaction:
        session.StartTransaction(transaction)

    field = (
        session.findById(note_field_id)
        if note_field_id
        else find_first_existing(session, DEFAULT_NOTE_FIELD_IDS)
    )
    field.Text = note
    field.SetFocus()
    session.findById("wnd[0]").sendVKey(0)


def read_situation_description(session, description_id=""):
    control_ids = [description_id, *DEFAULT_DESCRIPTION_IDS]
    return read_control_text(session, find_first_existing(session, control_ids).Id)


def open_first_measure_text(
    session,
    measures_tab_id=DEFAULT_MEASURES_TAB_ID,
    measure_text_button_id=DEFAULT_MEASURE_TEXT_BUTTON_ID,
):
    session.findById(measures_tab_id).select()

    try:
        button = session.findById(measure_text_button_id)
    except Exception:
        buttons = find_controls_by_id_part(session.findById("wnd[0]"), MEASURE_TEXT_BUTTON_MARKER)
        if not buttons:
            raise LookupError(
                "Nao encontrei botao de texto na aba Medidas. "
                "Essa nota pode estar sem medida/texto, ou o layout do SAP mudou."
            )
        buttons.sort(key=measure_button_row)
        button = buttons[0]

    button.SetFocus()
    button.press()


def _children(control):
    try:
        count = control.Children.Count
    except Exception:
        return

    for index in range(count):
        yield control.Children(index)


def _read_multiline_control(control):
    if hasattr(control, "GetLineText") and hasattr(control, "LineCount"):
        return [control.GetLineText(index).rstrip() for index in range(control.LineCount)]
    return []


def _collect_text_lines(control, lines):
    control_id = getattr(control, "Id", "")
    control_type = getattr(control, "Type", "")
    text = getattr(control, "Text", "")

    multiline_lines = _read_multiline_control(control)
    if multiline_lines:
        lines.extend(multiline_lines)
    elif text and (
        any(marker in control_id for marker in TEXT_LINE_MARKERS)
        or control_type in {"GuiTextedit", "GuiTextField", "GuiCTextField"}
    ):
        lines.append(text.rstrip())

    for child in _children(control):
        _collect_text_lines(child, lines)


def clean_text_lines(lines):
    cleaned = []

    for line in lines:
        line = line.rstrip()
        line = re.sub(r"^\s*\*\s?", "", line)
        line = re.sub(r"\s+", " ", line).strip()

        is_ruler = line.startswith("....+") or line.startswith("...+") or "+...." in line
        if is_ruler:
            continue

        if not line.strip():
            continue

        cleaned.append(line)

    return cleaned


def join_text_in_one_line(lines):
    return " ".join(clean_text_lines(lines)).strip()


def read_current_sap_text_screen(session):
    lines = []
    _collect_text_lines(session.findById("wnd[0]"), lines)
    return join_text_in_one_line(lines)


def read_first_measure_text(session):
    open_first_measure_text(session)
    text = read_current_sap_text_screen(session)

    try:
        session.findById("wnd[0]").sendVKey(3)
    except Exception:
        pass

    return text


def process_note(session, note, transaction=DEFAULT_TRANSACTION, note_field_id="", description_id=""):
    open_service_note(session, note, transaction, note_field_id)

    if not description_id and not DEFAULT_DESCRIPTION_IDS:
        return read_first_measure_text(session)

    return read_situation_description(session, description_id)


if __name__ == "__main__":
    session = get_session()

    # 1) Rode assim primeiro, com a tela da nota aberta, para descobrir o ID.
    walk_controls(session.findById("wnd[0]"))

    # 2) Depois substitua abaixo pelo ID encontrado para o campo Txt.descr.situacao.
    # Exemplo:
    # control_id = "wnd[0]/usr/tabsTAB_GROUP_10/tabp10\\TAB01/..."
    # print(read_control_text(session, control_id))
