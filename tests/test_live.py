"""
Live integration test of the msaccess_ui_pilot_* tools against a real Access.

Skipped unless MSACCESS_UI_PILOT_LIVE_TESTS=1.  Needs Microsoft Access installed.

It builds a small database (invented names, no real data) in the folder
MSACCESS_UI_PILOT_LIVE_DIR (default tests/live-data).  The folder must be a
trusted location, so that the event procedures run; otherwise the tests fail.  Each test works on a fresh copy.  It
starts only its own Access instances and terminates only their PIDs; any
Access the user has open is left alone.

Checks: input arrives (events visible in the form's state), Access never
becomes the foreground window, and no Access process stays behind.

Run with:
    set MSACCESS_UI_PILOT_LIVE_TESTS=1
    set MSACCESS_UI_PILOT_LIVE_DIR=<a trusted folder>   (optional)
    python -m pytest tests/test_live.py -v
"""

import os
import pprint
import shutil
import sys
import time
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(os.environ.get("MSACCESS_UI_PILOT_LIVE_TESTS") != "1",
                                reason="live Access test; set MSACCESS_UI_PILOT_LIVE_TESTS=1")

LIVE_DIR = Path(os.environ.get("MSACCESS_UI_PILOT_LIVE_DIR") or Path(__file__).resolve().parent / "live-data")

from msaccess_ui_pilot import actions as ft  # noqa: E402
from msaccess_ui_pilot import menu as mnu  # noqa: E402
from msaccess_ui_pilot import win32 as w32  # noqa: E402
from msaccess_ui_pilot.session import msaccess_pids as _list_msaccess_pids  # noqa: E402
from msaccess_ui_pilot.session import wait_pid_gone as _wait_pid_gone  # noqa: E402


def _get_com_pid(app) -> int:
    hwnd = app.hWndAccessApp
    return w32.window_thread_pid(int(hwnd() if callable(hwnd) else hwnd))[1]

AC_FORM, AC_SAVE_YES = 2, 1
AC_LABEL, AC_COMMAND_BUTTON, AC_CHECK_BOX, AC_TEXT_BOX, AC_COMBO_BOX = 100, 104, 106, 109, 111
AC_SUBFORM = 112
AC_DETAIL, AC_HEADER, AC_FOOTER = 0, 1, 2
AC_CMD_FORM_HDR_FTR = 36
AC_CMD_TABULAR_LAYOUT = 569
VIEW_SINGLE, VIEW_CONTINUOUS, VIEW_DATASHEET = 0, 1, 2
# Database property UseMDIMode.  Tabbed documents (default of new databases) fill the Access window
# and ignore InsideWidth/InsideHeight.
MDI_MODES = {"overlapping": 1, "tabbed": 0}

CHECKS_CODE = """
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Nz(Me.txtNote, "") Like "ask*" Then
        If MsgBox("Save " & Me.txtNote & "?", vbYesNo + vbQuestion, "Confirm save") = vbNo Then Cancel = True
    End If
End Sub

Private Sub cmdMsg_Click()
    Me.txtResult = "msg " & MsgBox("Continue?", vbYesNoCancel, "Button MsgBox")
End Sub

Private Sub cmdInput_Click()
    Me.txtResult = "input " & InputBox("Your name?", "Button InputBox")
End Sub

Private Sub cmdTwo_Click()
    MsgBox "First", vbOKOnly, "First box"
    Me.txtResult = "two " & MsgBox("Second?", vbYesNo, "Second box")
End Sub

Private Sub cmdPopup_Click()
    DoCmd.OpenForm "frmPopup", WindowMode:=acDialog
    If CurrentProject.AllForms("frmPopup").IsLoaded Then
        Me.txtResult = "popup " & Forms!frmPopup!txtAnswer
        DoCmd.Close acForm, "frmPopup"
    End If
End Sub
"""

POPUP_CODE = """
Private Sub cmdOK_Click()
    Me.Visible = False
End Sub
"""

ITEMS_CODE = """
Private Sub cmdHdr_Click()
    Me.txtHdrClicks = Nz(Me.txtHdrClicks, 0) + 1
End Sub
"""

MENU_MODULE = """
Private Declare PtrSafe Function CreatePopupMenu Lib "user32" () As LongPtr
Private Declare PtrSafe Function DestroyMenu Lib "user32" (ByVal hMenu As LongPtr) As Long
Private Declare PtrSafe Function AppendMenuW Lib "user32" (ByVal hMenu As LongPtr, ByVal uFlags As Long, _
    ByVal uIDNewItem As LongPtr, ByVal lpNewItem As LongPtr) As Long
Private Declare PtrSafe Function TrackPopupMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal uFlags As Long, _
    ByVal x As Long, ByVal y As Long, ByVal nReserved As Long, ByVal hWnd As LongPtr, ByVal prcRect As LongPtr) As Long

Private m_Log As String

Public Sub MenuLog(ByVal Text As String)
    m_Log = m_Log & Text & ";"
End Sub

Public Function ReadMenuLog() As String
    ReadMenuLog = m_Log
    m_Log = ""
End Function

Public Function MenuFilter() As Boolean
    MenuLog "filter " & Screen.ActiveControl.Parent!ID
End Function

Public Function MenuAsk() As Boolean
    MenuLog "answer " & MsgBox("Really?", vbYesNo, "Menu box")
End Function

Public Function CreateMenus() As Boolean
    CreateMenu "mnuControl", "&Filter by name"
    CreateMenu "mnuForm", "&Filter by form"
    CreateMenu "mnuPopup", "&Filter by name"
End Function

Private Sub CreateMenu(ByVal MenuName As String, ByVal FirstCaption As String)
    Dim Bar As Object
    Set Bar = CommandBars.Add(MenuName, 5, False, True)
    AddEntry Bar, FirstCaption, "=MenuFilter()"
    AddEntry(Bar, "Locked", "=MenuFilter()").Enabled = False
    AddEntry Bar, "Twice", "=MenuFilter()"
    AddEntry Bar, "Twice", "=MenuFilter()"
    AddEntry(Bar, "Ask", "=MenuAsk()").State = -1
    With Bar.Controls.Add(10)
        .Caption = "More"
        .Controls.Add(1).Caption = "Inner"
    End With
End Sub

Private Function AddEntry(ByVal Bar As Object, ByVal Caption As String, ByVal Action As String) As Object
    Set AddEntry = Bar.Controls.Add(1)
    AddEntry.Caption = Caption
    AddEntry.OnAction = Action
End Function

Public Sub ShowApiMenu()
    Dim Menu As LongPtr
    Dim Inner As LongPtr
    Dim Chosen As Long
    Menu = CreatePopupMenu()
    Inner = CreatePopupMenu()
    AppendMenuW Menu, 0, 1, StrPtr("&Filter by name")
    AppendMenuW Menu, 1, 2, StrPtr("Locked")
    AppendMenuW Menu, &H800, 0, 0
    AppendMenuW Menu, 0, 3, StrPtr("Twice")
    AppendMenuW Menu, 0, 4, StrPtr("Twice")
    AppendMenuW Menu, 8, 5, StrPtr("Ask")
    AppendMenuW Inner, 0, 6, StrPtr("Inner")
    AppendMenuW Menu, &H10, Inner, StrPtr("More")
    Chosen = TrackPopupMenu(Menu, &H100, 300, 300, 0, Application.hWndAccessApp, 0)
    DestroyMenu Menu
    If Chosen = 1 Then MenuFilter
    If Chosen = 5 Then MenuAsk
End Sub
"""

MENU_FORM_CODE = """
Private Sub txtName_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MenuLog "up " & Button
    If Button = acRightButton Then
        {opener}
    End If
End Sub
"""

EVENT_MODULE = """
Private m_Log As String

Public Sub LogEvent(ByVal Text As String)
    m_Log = m_Log & Text & ";"
End Sub

Public Function ReadEventLog() As String
    ReadEventLog = m_Log
    m_Log = ""
End Function
"""

EVENT_CODE = """
Private Sub {ctl}_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    LogEvent "up"
End Sub

Private Sub {ctl}_Click()
    LogEvent "click"
End Sub

Private Sub {ctl}_DblClick(Cancel As Integer)
    LogEvent "double"
End Sub
"""

FORM_CODE = """
Private Sub txtQty_AfterUpdate()
    Me.txtDouble = Nz(Me.txtQty, 0) * 2
End Sub

Private Sub cmdCount_Click()
    Me.txtClicks = Nz(Me.txtClicks, 0) + 1
End Sub
"""


def _build_database(path: Path, windows: str) -> None:
    """tblOrders + frmOrders (single form) built in an own, hidden Access."""
    import win32com.client

    before = _list_msaccess_pids()
    app = win32com.client.DispatchEx("Access.Application")
    pid = _get_com_pid(app)
    assert pid and pid not in before, "COM returned an Access that was already running"
    try:
        app.NewCurrentDatabase(str(path))
        db = app.CurrentDb()
        db.Properties("UseMDIMode").Value = MDI_MODES[windows]
        db.Execute("CREATE TABLE tblOrders (ID COUNTER CONSTRAINT pkOrders PRIMARY KEY, "
                   "Customer TEXT(50), Status TEXT(20), Paid YESNO, Qty LONG)")
        for i in range(1, 6):
            db.Execute(f"INSERT INTO tblOrders (Customer, Status, Paid, Qty) "
                       f"VALUES ('Customer {i}', 'Open', False, {i})")
        frm = app.CreateForm()
        frm.RecordSource = "tblOrders"
        name = frm.Name

        def add(ctype, ctl_name, top, source="", left=1500, width=2400):
            ctl = app.CreateControl(name, ctype, 0, "", source, left, top, width, 300)
            ctl.Name = ctl_name
            return ctl

        add(AC_TEXT_BOX, "txtCustomer", 200, "Customer")
        add(AC_TEXT_BOX, "txtQty", 600, "Qty").AfterUpdate = "[Event Procedure]"
        add(AC_TEXT_BOX, "txtDouble", 1000)
        combo = add(AC_COMBO_BOX, "cboStatus", 1400, "Status")
        combo.RowSourceType = "Value List"
        combo.RowSource = "Open;Shipped;Closed"
        add(AC_CHECK_BOX, "chkPaid", 1800, "Paid", width=300)
        button = add(AC_COMMAND_BUTTON, "cmdCount", 2200)
        button.Caption = "Count"
        button.OnClick = "[Event Procedure]"
        add(AC_TEXT_BOX, "txtClicks", 2600)
        frm.HasModule = True
        frm.Module.AddFromString(FORM_CODE)
        app.DoCmd.Save(AC_FORM, name)
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)
        app.DoCmd.Rename("frmOrders", AC_FORM, name)
        _build_item_forms(app, db)
        _build_dialog_forms(app, db)
        _build_row_forms(app)
        _build_anchor_forms(app)
        _build_menu_forms(app)
        _build_event_forms(app)
    finally:
        try:
            app.Quit(2)
        finally:
            app = None
            if not _wait_pid_gone(pid, 15):
                os.system(f"taskkill /F /PID {pid} >NUL 2>&1")


def _section(frm, index):
    """Form.Section(index) as property get (late binding would call it as a method)."""
    import pythoncom
    import win32com.client

    ole = frm._oleobj_
    return win32com.client.Dispatch(
        ole.Invoke(ole.GetIDsOfNames("Section"), 0, pythoncom.DISPATCH_PROPERTYGET, True, index))


def _new_form(app, record_source, view, name, controls, code=None, header_footer=False, detail_height=None):
    """Create, save and rename a form.  controls: (type, name, section, left, top, width, source)."""
    frm = app.CreateForm()
    frm.RecordSource = record_source
    frm.DefaultView = view
    temp = frm.Name
    if header_footer:
        app.DoCmd.RunCommand(AC_CMD_FORM_HDR_FTR)
        _section(frm, AC_HEADER).Height = 500
        _section(frm, AC_FOOTER).Height = 450
    created = {}
    for ctype, ctl_name, section, left, top, width, source in controls:
        ctl = app.CreateControl(temp, ctype, section, "", source, left, top, width, 300)
        ctl.Name = ctl_name
        created[ctl_name] = ctl
    if detail_height:
        _section(frm, AC_DETAIL).Height = detail_height
    if code:
        frm.HasModule = True
        frm.Module.AddFromString(code)
    app.DoCmd.Save(AC_FORM, temp)
    app.DoCmd.Close(AC_FORM, temp, AC_SAVE_YES)
    app.DoCmd.Rename(name, AC_FORM, temp)
    return created


def _build_item_forms(app, db) -> None:
    """tblItems: 30 items of order 1, 3 of order 2.  frmItems: continuous with
    header (text box, button) and footer; frmItemsDS: datasheet; frmOrderItems:
    single form with both as subforms."""
    db.Execute("CREATE TABLE tblItems (ID COUNTER CONSTRAINT pkItems PRIMARY KEY, "
               "OrderID LONG, ItemName TEXT(50), Done YESNO)")
    for order, count in ((1, 30), (2, 3)):
        for i in range(1, count + 1):
            db.Execute(f"INSERT INTO tblItems (OrderID, ItemName, Done) VALUES ({order}, 'Item {i:02d}', False)")
    items = "SELECT * FROM tblItems ORDER BY ID"
    _new_form(app, items, VIEW_CONTINUOUS, "frmItems", [
        (AC_TEXT_BOX, "txtName", AC_DETAIL, 300, 50, 2400, "ItemName"),
        (AC_CHECK_BOX, "chkDone", AC_DETAIL, 3000, 80, 300, "Done"),
        (AC_TEXT_BOX, "txtHdr", AC_HEADER, 300, 100, 1500, ""),
        (AC_COMMAND_BUTTON, "cmdHdr", AC_HEADER, 2000, 100, 1200, ""),
        (AC_TEXT_BOX, "txtHdrClicks", AC_HEADER, 3400, 100, 600, ""),
        (AC_TEXT_BOX, "txtFooter", AC_FOOTER, 300, 80, 1500, ""),
    ], code=ITEMS_CODE, header_footer=True, detail_height=400)
    app.DoCmd.OpenForm("frmItems", 1)  # design view: button event
    frm = app.Forms("frmItems")
    frm.Controls("cmdHdr").Caption = "Header"
    frm.Controls("cmdHdr").OnClick = "[Event Procedure]"
    app.DoCmd.Close(AC_FORM, "frmItems", AC_SAVE_YES)
    _new_form(app, items, VIEW_DATASHEET, "frmItemsDS", [
        (AC_TEXT_BOX, "txtName", AC_DETAIL, 300, 50, 2400, "ItemName"),
        (AC_CHECK_BOX, "chkDone", AC_DETAIL, 3000, 80, 300, "Done"),
    ])
    _new_form(app, "tblOrders", VIEW_SINGLE, "frmOrderItems", [
        (AC_TEXT_BOX, "txtCustomer", AC_DETAIL, 1500, 100, 2400, "Customer"),
        (AC_SUBFORM, "sfrItems", AC_DETAIL, 300, 600, 4500, ""),
        (AC_SUBFORM, "sfrItemsDS", AC_DETAIL, 5100, 600, 4000, ""),
    ])
    app.DoCmd.OpenForm("frmOrderItems", 1)
    frm = app.Forms("frmOrderItems")
    for ctl_name, source in (("sfrItems", "Form.frmItems"), ("sfrItemsDS", "Form.frmItemsDS")):
        sfr = frm.Controls(ctl_name)
        sfr.SourceObject = source
        sfr.LinkMasterFields = "ID"
        sfr.LinkChildFields = "OrderID"
        sfr.Height = 3200
    app.DoCmd.Close(AC_FORM, "frmOrderItems", AC_SAVE_YES)


def _build_dialog_forms(app, db) -> None:
    """tblChecks (CheckCode required) + frmChecks with MsgBox/InputBox/acDialog code + frmPopup."""
    db.Execute("CREATE TABLE tblChecks (ID COUNTER CONSTRAINT pkChecks PRIMARY KEY, "
               "CheckCode TEXT(10), Remark TEXT(50))")
    db.TableDefs("tblChecks").Fields("CheckCode").Required = True
    for i in range(1, 4):
        db.Execute(f"INSERT INTO tblChecks (CheckCode, Remark) VALUES ('C{i}', 'Note {i}')")
    buttons = ("cmdMsg", "cmdInput", "cmdTwo", "cmdPopup")
    _new_form(app, "tblChecks", VIEW_SINGLE, "frmChecks", [
        (AC_TEXT_BOX, "txtCode", AC_DETAIL, 1500, 200, 1500, "CheckCode"),
        (AC_TEXT_BOX, "txtNote", AC_DETAIL, 1500, 600, 2400, "Remark"),
        (AC_TEXT_BOX, "txtResult", AC_DETAIL, 1500, 1000, 2400, ""),
        *[(AC_COMMAND_BUTTON, name, AC_DETAIL, 300 + i * 1300, 1500, 1200, "") for i, name in enumerate(buttons)],
    ], code=CHECKS_CODE)
    _new_form(app, "", VIEW_SINGLE, "frmPopup", [
        (AC_TEXT_BOX, "txtAnswer", AC_DETAIL, 1500, 200, 2000, ""),
        (AC_COMMAND_BUTTON, "cmdOK", AC_DETAIL, 1500, 700, 1200, ""),
    ], code=POPUP_CODE)
    for name, controls in (("frmChecks", buttons), ("frmPopup", ("cmdOK",))):
        app.DoCmd.OpenForm(name, 1)
        frm = app.Forms(name)
        for ctl in controls:
            frm.Controls(ctl).Caption = ctl[3:]
            frm.Controls(ctl).OnClick = "[Event Procedure]"
        if name == "frmChecks":
            frm.BeforeUpdate = "[Event Procedure]"
        else:
            frm.PopUp = True
            frm.Modal = True
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)


def _build_anchor_forms(app) -> None:
    """frmAnchors: check boxes that anchoring moves or covers in a wide window;
    frmWide: wider than the window, so it scrolls."""
    _new_form(app, "", VIEW_SINGLE, "frmAnchors", [
        (AC_TEXT_BOX, "txtFirst", AC_DETAIL, 200, 100, 1500, ""),
        (AC_CHECK_BOX, "chkRight", AC_DETAIL, 6000, 100, 300, ""),
        (AC_CHECK_BOX, "chkCovered", AC_DETAIL, 4000, 700, 300, ""),
        (AC_LABEL, "lblCover", AC_DETAIL, 200, 700, 3000, ""),  # created later: lies on top
    ])
    _new_form(app, "", VIEW_SINGLE, "frmWide", [
        (AC_TEXT_BOX, "txtLeft", AC_DETAIL, 200, 100, 1500, ""),
        (AC_CHECK_BOX, "chkLeft", AC_DETAIL, 200, 700, 300, ""),
        (AC_TEXT_BOX, "txtFarRight", AC_DETAIL, 28000, 100, 1500, ""),
        (AC_CHECK_BOX, "chkFarRight", AC_DETAIL, 28000, 700, 300, ""),
    ])
    for name, boxes in (("frmAnchors", ("chkRight", "chkCovered")), ("frmWide", ("chkLeft", "chkFarRight"))):
        app.DoCmd.OpenForm(name, 1)
        frm = app.Forms(name)
        for box in boxes:
            frm.Controls(box).DefaultValue = "0"
        if name == "frmAnchors":
            frm.Controls("lblCover").Caption = "Label"
            frm.Controls("lblCover").HorizontalAnchor = 2  # both: stretches to the right
            frm.Controls("chkRight").HorizontalAnchor = 1  # right
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)


def _build_row_forms(app) -> None:
    """Continuous forms that are wider than their design.  frmRows: combo box and
    text box stretched in one layout, a check box anchored to the right, one
    covered by a stretched label.  frmRowsLayout (subform of frmRowsMain): the
    check box is anchored to the left, but stretched neighbors push it aside."""
    items = "SELECT * FROM tblItems ORDER BY ID"
    _new_form(app, items, VIEW_CONTINUOUS, "frmRows", [
        (AC_TEXT_BOX, "txtName", AC_DETAIL, 300, 60, 1500, "ItemName"),
        (AC_COMBO_BOX, "cboOrder", AC_DETAIL, 1900, 60, 1500, "OrderID"),
        (AC_CHECK_BOX, "chkRight", AC_DETAIL, 6000, 420, 300, "Done"),
        (AC_CHECK_BOX, "chkCovered", AC_DETAIL, 5300, 420, 300, ""),
        (AC_LABEL, "lblCover", AC_DETAIL, 300, 420, 3000, ""),
    ], detail_height=780)
    _new_form(app, items, VIEW_CONTINUOUS, "frmRowsLayout", [
        (AC_TEXT_BOX, "txtId", AC_DETAIL, 300, 60, 1000, "ID"),
        (AC_TEXT_BOX, "txtName", AC_DETAIL, 1400, 60, 1500, "ItemName"),
        (AC_TEXT_BOX, "txtOrder", AC_DETAIL, 3000, 60, 1500, "OrderID"),
        (AC_CHECK_BOX, "chkLeft", AC_DETAIL, 4600, 60, 300, "Done"),
    ], detail_height=420)
    for name, layout, both in (("frmRows", ("txtName", "cboOrder"), ("txtName", "cboOrder", "lblCover")),
                               ("frmRowsLayout", ("txtId", "txtName", "txtOrder", "chkLeft"),
                                ("txtName", "txtOrder"))):
        app.DoCmd.OpenForm(name, 1)
        frm = app.Forms(name)
        for ctl in layout:
            frm.Controls(ctl).InSelection = True
        app.DoCmd.RunCommand(AC_CMD_TABULAR_LAYOUT)
        for ctl in both:
            frm.Controls(ctl).HorizontalAnchor = 2
        if name == "frmRows":
            frm.Controls("chkRight").HorizontalAnchor = 1
            frm.Controls("lblCover").Caption = "Label"
            frm.Controls("cboOrder").RowSourceType = "Value List"
            frm.Controls("cboOrder").RowSource = "1;2;3"
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)
    _new_form(app, "", VIEW_SINGLE, "frmRowsMain", [
        (AC_TEXT_BOX, "txtMain", AC_DETAIL, 300, 60, 1500, ""),
        (AC_SUBFORM, "sfrRows", AC_DETAIL, 300, 500, 6500, ""),
    ])
    app.DoCmd.OpenForm("frmRowsMain", 1)
    sfr = app.Forms("frmRowsMain").Controls("sfrRows")
    sfr.SourceObject = "Form.frmRowsLayout"
    sfr.Height = 6000
    sfr.HorizontalAnchor = 2
    app.DoCmd.Close(AC_FORM, "frmRowsMain", AC_SAVE_YES)


def _build_menu_forms(app) -> None:
    """frmMenuBar: ShortcutMenuBar of a control (txtName) and of the form (txtOrder); frmMenuPopup: ShowPopup in
    MouseUp, built-in menu off; frmMenuApi: TrackPopupMenu in MouseUp.  frmMenuMain has them as subforms."""
    component = app.VBE.ActiveVBProject.VBComponents.Add(1)
    component.Name = "modMenus"
    component.CodeModule.AddFromString(MENU_MODULE)
    app.DoCmd.Save(5, "modMenus")
    items = "SELECT * FROM tblItems ORDER BY ID"
    for name, opener in (("frmMenuBar", ""), ("frmMenuPopup", 'CommandBars("mnuPopup").ShowPopup'),
                         ("frmMenuApi", "ShowApiMenu")):
        _new_form(app, items, VIEW_CONTINUOUS, name, [
            (AC_TEXT_BOX, "txtName", AC_DETAIL, 300, 50, 1800, "ItemName"),
            (AC_TEXT_BOX, "txtOrder", AC_DETAIL, 2300, 50, 1200, "OrderID"),
        ], code=MENU_FORM_CODE.format(opener=opener), detail_height=400)
        app.DoCmd.OpenForm(name, 1)
        frm = app.Forms(name)
        frm.Controls("txtName").OnMouseUp = "[Event Procedure]"
        if opener:
            frm.ShortcutMenu = False
        else:
            frm.ShortcutMenuBar = "mnuForm"
            frm.Controls("txtName").ShortcutMenuBar = "mnuControl"
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)
    subforms = ("frmMenuBar", "frmMenuPopup", "frmMenuApi")
    _new_form(app, "", VIEW_SINGLE, "frmMenuMain", [
        (AC_TEXT_BOX, "txtMain", AC_DETAIL, 300, 50, 1500, ""),
        *[(AC_SUBFORM, f"sfr{name[3:]}", AC_DETAIL, 300 + i * 4300, 500, 4200, "") for i, name in enumerate(subforms)],
    ])
    app.DoCmd.OpenForm("frmMenuMain", 1)
    for name in subforms:
        sfr = app.Forms("frmMenuMain").Controls(f"sfr{name[3:]}")
        sfr.SourceObject = f"Form.{name}"
        sfr.Height = 2500
    app.DoCmd.Close(AC_FORM, "frmMenuMain", AC_SAVE_YES)


def _build_event_forms(app) -> None:
    """Forms that log the mouse events of their controls.  frmEvents: continuous; frmEventsDeep: single;
    frmEventsSingle: single, with a combo box, a button in the header and frmEventsDeep as subform.
    frmEventsMain has frmEvents and frmEventsSingle as subforms."""
    component = app.VBE.ActiveVBProject.VBComponents.Add(1)
    component.Name = "modEvents"
    component.CodeModule.AddFromString(EVENT_MODULE)
    app.DoCmd.Save(5, "modEvents")
    logged = [
        (AC_TEXT_BOX, "txtLog", AC_DETAIL, 300, 50, 1200, ""),
        (AC_COMMAND_BUTTON, "cmdLog", AC_DETAIL, 1700, 50, 800, ""),
        (AC_CHECK_BOX, "chkLog", AC_DETAIL, 2700, 80, 300, ""),
        (AC_LABEL, "lblLog", AC_DETAIL, 3200, 50, 800, ""),
    ]
    code = "".join(EVENT_CODE.format(ctl=ctl[1]) for ctl in logged)
    _new_form(app, "SELECT * FROM tblItems ORDER BY ID", VIEW_CONTINUOUS, "frmEvents", logged, code=code,
              detail_height=400)
    _new_form(app, "", VIEW_SINGLE, "frmEventsDeep", logged, code=code)
    _new_form(app, "", VIEW_SINGLE, "frmEventsSingle", [
        *logged,
        (AC_COMBO_BOX, "cboLog", AC_DETAIL, 300, 450, 1500, ""),
        (AC_SUBFORM, "sfrDeep", AC_DETAIL, 100, 900, 4200, ""),
        (AC_COMMAND_BUTTON, "cmdHdrLog", AC_HEADER, 300, 100, 1000, ""),
    ], code=code + EVENT_CODE.format(ctl="cmdHdrLog"), header_footer=True)
    _new_form(app, "", VIEW_SINGLE, "frmEventsMain", [
        *logged,
        (AC_SUBFORM, "sfrEvents", AC_DETAIL, 300, 600, 4600, ""),
        (AC_SUBFORM, "sfrSingle", AC_DETAIL, 5100, 50, 4700, ""),
    ], code=code)
    subforms = {"frmEventsSingle": {"sfrDeep": ("frmEventsDeep", 900)},
                "frmEventsMain": {"sfrEvents": ("frmEvents", 2500), "sfrSingle": ("frmEventsSingle", 3300)}}
    for name in ("frmEvents", "frmEventsDeep", "frmEventsSingle", "frmEventsMain"):
        app.DoCmd.OpenForm(name, 1)
        frm = app.Forms(name)
        frm.Controls("lblLog").Caption = "Label"
        names = [ctl[1] for ctl in logged]
        if name == "frmEventsSingle":
            names.append("cmdHdrLog")
            frm.Controls("cboLog").RowSourceType = "Value List"
            frm.Controls("cboLog").RowSource = "Red;Green;Blue"
        for ctl_name in names:
            for event in ("OnMouseUp", "OnClick", "OnDblClick"):
                setattr(frm.Controls(ctl_name), event, "[Event Procedure]")
        for sfr_name, (source, height) in subforms.get(name, {}).items():
            frm.Controls(sfr_name).SourceObject = f"Form.{source}"
            frm.Controls(sfr_name).Height = height
        app.DoCmd.Close(AC_FORM, name, AC_SAVE_YES)


def _is_trusted(path: Path) -> bool:
    """Whether Access runs the VBA code of `path` (trusted location)."""
    import win32com.client

    before = _list_msaccess_pids()
    app = win32com.client.DispatchEx("Access.Application")
    pid = _get_com_pid(app)
    assert pid and pid not in before, "COM returned an Access that was already running"
    try:
        app.OpenCurrentDatabase(str(path))
        return bool(app.CurrentProject.IsTrusted)
    finally:
        _quit_caller_instance(app, pid)


def _copy_with_retry(source: Path, target: Path) -> None:
    # a freshly closed database is briefly locked (virus scanner); retry
    for attempt in range(20):
        try:
            target.unlink(missing_ok=True)
            shutil.copy2(source, target)
            return
        except PermissionError:
            if attempt == 19:
                raise
            time.sleep(0.5)


@pytest.fixture(scope="module", params=list(MDI_MODES))
def windows(request):
    """How the test database shows its forms; every test runs with both."""
    return request.param


@pytest.fixture(scope="module")
def template(windows):
    LIVE_DIR.mkdir(parents=True, exist_ok=True)
    path = LIVE_DIR / "Orders-template.accdb"
    path.unlink(missing_ok=True)
    _build_database(path, windows)
    if not _is_trusted(path):
        pytest.fail(f"{LIVE_DIR} is not a trusted location: the event procedures would not run; "
                    "set MSACCESS_UI_PILOT_LIVE_DIR to a trusted folder")
    return path


@pytest.fixture
def database(template):
    """A fresh copy of the test database for each test."""
    path = LIVE_DIR / "Orders.accdb"
    _copy_with_retry(template, path)
    return path


def _ok(result: dict) -> dict:
    assert result.get("error") is None, result
    assert result["foreground_ok"] is True, result
    assert result["dialog"] is None, result
    return result


def _value(control: str):
    state = _ok(ft.cmd_state("frmOrders", controls=[control]))
    return state["form_state"]["controls"][control]["Value"]


@pytest.mark.parametrize("window_state", ["hidden", "behind"])
def test_single_form_without_foreground(database, window_state):
    before = _list_msaccess_pids()
    started = _ok(ft.cmd_session("start", open_path=str(database), window_state=window_state))
    pid = started["pid"]
    assert pid not in before
    try:
        _ok(ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500))
        _ok(ft.cmd_prepare("frmOrders", [{"goto": 2}, {"focus": "txtQty"}]))

        # text box: click (selects all), type, Tab -> value replaced
        clicked = _ok(ft.cmd_click("frmOrders", "txtCustomer"))
        assert clicked["form_state"]["active_control"] == "txtCustomer"
        _ok(ft.cmd_keys([{"chars": "Ann"}, {"key": "tab"}], form="frmOrders"))
        assert _value("txtCustomer") == "Ann"

        # AfterUpdate event procedure runs
        _ok(ft.cmd_click("frmOrders", "txtQty"))
        _ok(ft.cmd_keys([{"chars": "7"}, {"key": "tab"}]))
        assert _value("txtDouble") == 14

        # button: mouse click twice, Enter once -> three Click events
        _ok(ft.cmd_click("frmOrders", "cmdCount"))
        _ok(ft.cmd_click("frmOrders", "cmdCount"))
        _ok(ft.cmd_keys([{"key": "enter"}]))
        assert _value("txtClicks") == 3

        # check box toggles once
        _ok(ft.cmd_click("frmOrders", "chkPaid"))
        assert _value("chkPaid") in (True, -1)

        # combo by text, then by list row
        _ok(ft.cmd_combo("frmOrders", "cboStatus", text="Shipped"))
        assert _value("cboStatus") == "Shipped"
        _ok(ft.cmd_combo("frmOrders", "cboStatus", row=2))
        assert _value("cboStatus") == "Closed"

        # leave and come back: the record was saved with all values
        _ok(ft.cmd_prepare("frmOrders", [{"goto": 3}, {"goto": 2}]))
        saved = _ok(ft.cmd_state("frmOrders", controls=[], saved_record=True))["form_state"]["saved_record"]
        assert saved["Customer"] == "Ann"
        assert saved["Qty"] == 7
        assert saved["Status"] == "Closed"
        assert saved["Paid"] in (True, -1)
    finally:
        stopped = ft.cmd_session("stop")
    assert stopped["stopped"] is True
    assert pid not in _list_msaccess_pids()


def _state(form, subform=None, controls=(), saved_record=False):
    return _ok(ft.cmd_state(form, controls=list(controls), saved_record=saved_record,
                                subform=subform))["form_state"]


def _saved_name(form, row, subform=None):
    _ok(ft.cmd_prepare(form, [{"goto": row}], subform=subform))
    return _state(form, subform, saved_record=True)["saved_record"]["ItemName"]


@pytest.mark.parametrize("window_state", ["hidden", "behind"])
def test_continuous_datasheet_and_subforms_without_foreground(database, window_state):
    started = _ok(ft.cmd_session("start", open_path=str(database), window_state=window_state))
    pid = started["pid"]
    try:
        # -- continuous form with header and footer (30 rows, about 6 visible)
        _ok(ft.cmd_open("frmItems", where="OrderID=1", inside_width=6000, inside_height=3400))
        _ok(ft.cmd_click("frmItems", "txtName", row=3))
        _ok(ft.cmd_keys([{"chars": "Row 3 typed"}], form="frmItems"))
        moved = _ok(ft.cmd_click("frmItems", "txtName", row=4))
        assert moved["form_state"]["current_record"] == 4
        assert _saved_name("frmItems", 3) == "Row 3 typed"

        checked = _ok(ft.cmd_click("frmItems", "chkDone", row=5))
        assert checked["form_state"]["current_record"] == 5
        assert _state("frmItems", controls=["chkDone"])["controls"]["chkDone"]["Value"] in (True, -1)

        with pytest.raises(RuntimeError, match="not visible"):
            ft.cmd_click("frmItems", "txtName", row=30)
        # first 30, then back: 26 and 27 are visible in a small and in a high window
        _ok(ft.cmd_prepare("frmItems", [{"goto": 30}, {"goto": 25}]))
        far = _ok(ft.cmd_click("frmItems", "txtName", row=26))
        assert far["form_state"]["current_record"] == 26

        # header button and text box, then a detail row with the remembered geometry
        _ok(ft.cmd_click("frmItems", "cmdHdr"))
        assert _state("frmItems", controls=["txtHdrClicks"])["controls"]["txtHdrClicks"]["Value"] == 1
        in_header = _ok(ft.cmd_click("frmItems", "txtHdr"))
        assert in_header["form_state"]["active_control"] == "txtHdr"
        back = _ok(ft.cmd_click("frmItems", "txtName", row=27))
        assert back.get("row_geometry", "").startswith("cached")
        assert back["form_state"]["current_record"] == 27
        assert back["form_state"]["active_control"] == "txtName"
        _ok(ft.cmd_click("frmItems", "txtFooter"))
        assert _state("frmItems")["active_control"] == "txtFooter"
        _ok(ft.cmd_open("frmItems", action="close"))

        # -- datasheet: calibrated click, typing, Down saves
        _ok(ft.cmd_open("frmItemsDS", view="datasheet", where="OrderID=1",
                            inside_width=6000, inside_height=3400))
        with pytest.raises(RuntimeError, match="calibrate"):
            ft.cmd_click("frmItemsDS", "txtName", row=4)
        _ok(ft.cmd_prepare("frmItemsDS", [{"calibrate": "txtName"}]))
        cell = _ok(ft.cmd_click("frmItemsDS", "txtName", row=4))
        assert cell["form_state"]["current_record"] == 4
        _ok(ft.cmd_keys([{"chars": "Grid 4"}, {"key": "down"}], form="frmItemsDS"))
        assert _state("frmItemsDS")["current_record"] == 5
        assert _saved_name("frmItemsDS", 4) == "Grid 4"
        _ok(ft.cmd_open("frmItemsDS", action="close"))

        # -- subforms: order 2 has 3 items
        _ok(ft.cmd_open("frmOrderItems", where="ID=2", inside_width=9800, inside_height=4400))
        entered = _ok(ft.cmd_click("frmOrderItems", "sfrItems.txtName", row=2))
        assert len(entered["clicks"]) == 1
        assert entered["form_state"]["active_control"] == "sfrItems"
        assert _state("frmOrderItems", "sfrItems")["current_record"] == 2
        _ok(ft.cmd_keys([{"chars": "Sub 2"}], form="frmOrderItems"))
        inside = _ok(ft.cmd_click("frmOrderItems", "sfrItems.chkDone", row=3))
        assert len(inside["clicks"]) == 1  # focus already inside
        sub = _state("frmOrderItems", "sfrItems", controls=["chkDone"])
        assert sub["current_record"] == 3
        assert sub["controls"]["chkDone"]["Value"] in (True, -1)
        _ok(ft.cmd_click("frmOrderItems", "txtCustomer"))  # leaving the subform saves
        assert _saved_name("frmOrderItems", 2, subform="sfrItems") == "Sub 2"
        assert _saved_name("frmOrderItems", 1, subform="sfrItems") == "Item 01"

        _ok(ft.cmd_click("frmOrderItems", "sfrItems.txtName", row="new"))
        assert _state("frmOrderItems", "sfrItems")["current_record"] == 4
        _ok(ft.cmd_keys([{"chars": "Sub new"}], form="frmOrderItems"))
        _ok(ft.cmd_click("frmOrderItems", "txtCustomer"))
        assert _state("frmOrderItems", "sfrItems")["record_count"] == 4
        assert _saved_name("frmOrderItems", 4, subform="sfrItems") == "Sub new"

        # datasheet subform: calibrate, focus back to the main form, then a two-step click
        _ok(ft.cmd_prepare("frmOrderItems", [{"calibrate": "txtName"}], subform="sfrItemsDS"))
        # a mouse click sometimes does not leave a datasheet subform (not reproducible at will):
        # then it is reported, never silent
        leave = _ok(ft.cmd_click("frmOrderItems", "txtCustomer"))
        if leave["form_state"]["active_control"] != "txtCustomer":
            assert "did not move the focus" in leave["warnings"][0]
            _ok(ft.cmd_prepare("frmOrderItems", [{"focus": "txtCustomer"}]))
        two_step = _ok(ft.cmd_click("frmOrderItems", "sfrItemsDS.txtName", row=3))
        assert len(two_step["clicks"]) == 1
        assert two_step["form_state"]["active_control"] == "sfrItemsDS"
        _ok(ft.cmd_keys([{"chars": "DS 3"}], form="frmOrderItems"))
        _ok(ft.cmd_prepare("frmOrderItems", [{"focus": "txtCustomer"}]))  # leaving saves
        assert _saved_name("frmOrderItems", 3, subform="sfrItemsDS") == "DS 3"
    finally:
        stopped = ft.cmd_session("stop")
    assert stopped["stopped"] is True
    assert pid not in _list_msaccess_pids()


def _fg(result: dict) -> dict:
    """Like _ok, but a dialog may be open."""
    assert result.get("error") is None, result
    assert result["foreground_ok"] is True, result
    return result


def _box(result: dict) -> dict:
    """The open message box of a result."""
    assert result["dialog"], result
    boxes = [d for d in result["dialog"]["dialogs"] if d.get("class") == "#32770"]
    assert boxes, result["dialog"]
    return boxes[0]


def _result_text():
    return _state("frmChecks", controls=["txtResult"])["controls"]["txtResult"]["Value"]


@pytest.mark.parametrize("window_state", ["hidden", "behind"])
def test_dialogs_without_foreground(database, window_state):
    started = _ok(ft.cmd_session("start", open_path=str(database), window_state=window_state))
    pid = started["pid"]
    try:
        # high enough for the whole detail section: otherwise PageDown scrolls instead of leaving the record
        _ok(ft.cmd_open("frmChecks", inside_width=6500, inside_height=7000))

        # BeforeUpdate MsgBox raised by a COM save (precondition): Yes -> the blocked call finishes, saved
        _ok(ft.cmd_prepare("frmChecks", [{"goto": 1}, {"value": {"txtNote": "ask yes"}}]))
        blocked = _fg(ft.cmd_prepare("frmChecks", [{"save": True}]))
        assert "blocked" in blocked
        assert _box(blocked)["title"] == "Confirm save"
        answered = _ok(ft.cmd_dialog("answer", button="yes", form="frmChecks"))
        assert answered["dialog_closed"] is True
        assert answered["pending_calls"][0]["status"] == "ok"
        assert answered["form_state"]["dirty"] is False

        # same box raised by the user (PageDown leaves the record): No -> Cancel, record stays dirty
        _ok(ft.cmd_click("frmChecks", "txtNote"))
        typed = _fg(ft.cmd_keys([{"chars": "ask no"}, {"key": "pagedown"}], form="frmChecks"))
        assert _box(typed)["title"] == "Confirm save"
        refused = _ok(ft.cmd_dialog("answer", button="no", form="frmChecks"))
        assert refused["form_state"]["dirty"] is True
        assert refused["form_state"]["current_record"] == 1
        _ok(ft.cmd_keys([{"key": "escape"}, {"key": "escape"}], form="frmChecks"))
        assert _state("frmChecks")["dirty"] is False

        # required field: Access refuses the save without any message -> warning
        _ok(ft.cmd_prepare("frmChecks", [{"goto": "new"}]))
        _ok(ft.cmd_click("frmChecks", "txtNote"))
        silent = _ok(ft.cmd_keys([{"chars": "no code"}, {"key": "pagedown"}], form="frmChecks"))
        assert any("record not saved" in w for w in silent.get("warnings", [])), silent
        _ok(ft.cmd_keys([{"key": "escape"}, {"key": "escape"}], form="frmChecks"))
        _ok(ft.cmd_prepare("frmChecks", [{"goto": 1}]))

        # MsgBox from a button: Cancel
        shown = _fg(ft.cmd_click("frmChecks", "cmdMsg"))
        assert {b["name"] for b in _box(shown)["buttons"]} == {"IDYES", "IDNO", "IDCANCEL"}
        guarded = ft.cmd_click("frmChecks", "txtNote")
        assert "message box" in guarded["error"]  # no input while the box is open
        _ok(ft.cmd_dialog("answer", button="cancel"))
        assert _result_text() == "msg 2"

        # InputBox: with text, then cancelled
        _fg(ft.cmd_click("frmChecks", "cmdInput"))
        _ok(ft.cmd_dialog("answer", button="ok", text="Ann"))
        assert _result_text() == "input Ann"
        _fg(ft.cmd_click("frmChecks", "cmdInput"))
        _ok(ft.cmd_dialog("answer", button="cancel"))
        assert _result_text() == "input "

        # two boxes in a row: vbOKOnly (OK has id 2), then Yes/No
        _fg(ft.cmd_click("frmChecks", "cmdTwo"))
        first = _fg(ft.cmd_dialog("answer", button="ok"))
        assert first["answered"]["title"] == "First box"
        assert _box(first)["title"] == "Second box"
        _ok(ft.cmd_dialog("answer", button="no"))
        assert _result_text() == "two 7"

        # acDialog form: only it takes input; filled in like any form
        popup = _fg(ft.cmd_click("frmChecks", "cmdPopup"))
        assert popup["dialog"]["dialogs"][0]["class"] == "OFormPopup"
        assert "frmPopup" in ft.cmd_click("frmChecks", "txtNote")["error"]
        _fg(ft.cmd_click("frmPopup", "txtAnswer"))
        _fg(ft.cmd_keys([{"chars": "pop"}], form="frmPopup"))
        _ok(ft.cmd_click("frmPopup", "cmdOK"))
        assert _result_text() == "popup pop"
    finally:
        stopped = ft.cmd_session("stop")
    assert stopped["stopped"] is True
    assert pid not in _list_msaccess_pids()


# -- attach to a running instance, window state 'front' ---------------------------------------------

def _start_caller_instance(path: Path):
    """An Access instance as a caller (e.g. a check script) would open it: own process, hidden."""
    import win32com.client

    before = _list_msaccess_pids()
    app = win32com.client.DispatchEx("Access.Application")
    pid = _get_com_pid(app)
    assert pid and pid not in before, "COM returned an Access that was already running"
    app.OpenCurrentDatabase(str(path))
    return app, pid


def _quit_caller_instance(app, pid) -> None:
    try:
        app.Quit(2)
    finally:
        if not _wait_pid_gone(pid, 15):
            os.system(f"taskkill /F /PID {pid} >NUL 2>&1")


def _click_events(control: str, **click) -> str:
    """Mouse events that one click on a control of frmEventsMain fires."""
    app = ft._require().app
    app.Eval("ReadEventLog()")
    _ok(ft.cmd_click("frmEventsMain", control, **click))
    return app.Eval("ReadEventLog()")


@pytest.mark.parametrize("window_state", ["hidden", "behind"])
def test_click_fires_its_events_once(database, window_state):
    _ok(ft.cmd_session("start", open_path=str(database), window_state=window_state))
    try:
        _ok(ft.cmd_open("frmEventsMain", inside_width=6000, inside_height=4000))
        for name in ("txtLog", "cmdLog", "chkLog", "lblLog"):
            assert _click_events(name) == "up;click;", name
            for row in (1, 2):
                assert _click_events(f"sfrEvents.{name}", row=row) == "up;click;", (name, row)
        for control in ("txtLog", "sfrEvents.txtLog"):
            assert _click_events("cmdLog") == "up;click;"  # ends the state that the double click leaves (see below)
            assert _click_events(control, double=True) == "up;click;double;up;", control
        # a hidden Access fires no Click for text boxes after a double click: reported, never silent
        result = _ok(ft.cmd_click("frmEventsMain", "txtLog"))
        suppressed = any("Click event did not run" in text for text in result.get("warnings", []))
        assert suppressed is (window_state == "hidden"), result
        assert ft._require().app.Eval("ReadEventLog()") == ("up;" if suppressed else "up;click;")
    finally:
        assert ft.cmd_session("stop").get("error") is None


@pytest.mark.parametrize("window_state", ["hidden", "behind"])
def test_click_in_single_form_subforms(database, window_state):
    _ok(ft.cmd_session("start", open_path=str(database), window_state=window_state))
    try:
        _ok(ft.cmd_open("frmEventsMain", inside_width=10000, inside_height=4500))
        controls = [f"{path}.{name}" for path in ("sfrSingle", "sfrSingle.sfrDeep")
                    for name in ("txtLog", "cmdLog", "chkLog", "lblLog")] + ["sfrSingle.cmdHdrLog"]
        for control in controls:
            assert _click_events("cmdLog") == "up;click;"  # the focus comes from the main form
            for _ in range(2):  # and is in the subform already
                assert _click_events(control) == "up;click;", control
        for choice, value in (({"row": 1}, "Green"), ({"text": "Blue"}, "Blue")):
            assert _click_events("txtLog") == "up;click;"
            _ok(ft.cmd_combo("frmEventsMain", "sfrSingle.cboLog", **choice))
            state = _ok(ft.cmd_state("frmEventsMain", controls=["cboLog"], subform="sfrSingle"))
            assert state["form_state"]["controls"]["cboLog"]["Value"] == value
    finally:
        assert ft.cmd_session("stop").get("error") is None


def test_attach_to_running_instance(database):
    copy = LIVE_DIR / "Caller.accdb"
    _copy_with_retry(database, copy)
    app, pid = _start_caller_instance(copy)
    try:
        # by path: the instance that has the file open; nothing copied
        started = _ok(ft.cmd_session("start", attach_path=str(copy)))
        assert started["pid"] == pid and started["attached"] is True
        _ok(ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500))
        _ok(ft.cmd_click("frmOrders", "cmdCount"))
        assert _value("txtClicks") == 1
        stopped = ft.cmd_session("stop")
        assert stopped == {"stopped": True, "pid": pid, "detached": True}
        assert pid in _list_msaccess_pids(), "stop must not end an attached instance"

        # by pid (and both): same instance, state kept from the first attach
        _ok(ft.cmd_session("start", attach_pid=pid, attach_path=str(copy)))
        _ok(ft.cmd_click("frmOrders", "cmdCount"))
        assert _value("txtClicks") == 2
        ft.cmd_session("stop")
        assert pid in _list_msaccess_pids()

        # the caller still drives its instance
        assert app.Forms("frmOrders").Controls("txtClicks").Value == 2
    finally:
        ft.cmd_session("stop")
        _quit_caller_instance(app, pid)
    assert pid not in _list_msaccess_pids()


def test_attach_without_match(database):
    with pytest.raises(RuntimeError, match="no running Access instance"):
        ft.cmd_session("start", attach_path=str(database))
    assert ft._session is None


def test_ignored_size_is_reported(own_session, windows):
    """As tabbed documents, forms fill the Access window: open warns instead of claiming the requested size."""
    opened = _ok(ft.cmd_open("frmItems", inside_width=6000, inside_height=3400))
    if windows == "tabbed":
        frm = ft._session.app.Forms("frmItems")
        assert f"{frm.InsideWidth} x {frm.InsideHeight} twips" in opened["warnings"][0]
    else:
        assert "warnings" not in opened
    assert "warnings" not in _ok(ft.cmd_open("frmOrders"))


def test_front_window_state(database):
    started = ft.cmd_session("start", open_path=str(database), window_state="front")
    pid = started["pid"]
    try:
        assert started.get("error") is None, started
        assert started["foreground_ok"] is True and started["allow_foreground"] is True
        assert started["access_in_foreground"] is True, started  # foreground lock lifted by activate_window
        assert ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500).get("error") is None
        assert ft.cmd_click("frmOrders", "cmdCount").get("error") is None
        assert ft.cmd_keys([{"key": "enter"}]).get("error") is None
        state = ft.cmd_state("frmOrders", controls=["txtClicks"])
        assert state["foreground_ok"] is True
        assert state["form_state"]["controls"]["txtClicks"]["Value"] == 2
        assert ft.cmd_open("frmEventsMain", inside_width=6000, inside_height=4000).get("error") is None
        app = ft._require().app
        for control in ("txtLog", "cmdLog", "chkLog", "lblLog", "sfrEvents.txtLog", "sfrEvents.cmdLog"):
            app.Eval("ReadEventLog()")
            assert ft.cmd_click("frmEventsMain", control).get("error") is None
            assert app.Eval("ReadEventLog()") == "up;click;", control
    finally:
        stopped = ft.cmd_session("stop")
    assert stopped["stopped"] is True
    assert pid not in _list_msaccess_pids()


def test_screen_recording_pace_and_cursor(database):
    """front + show_cursor + pace: the real cursor ends on the clicked control; configure changes the speed."""
    import win32api

    started = ft.cmd_session("start", open_path=str(database), window_state="front", typing_cps=15,
                             cursor_seconds=0.6, action_pause=0.6, show_cursor=True)
    pid = started["pid"]
    try:
        assert started.get("error") is None, started
        assert started["settings"]["base"]["action_pause"] == 0.6 and started["settings"]["show_cursor"] is True
        assert ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500).get("error") is None
        t0 = time.monotonic()
        clicked = ft.cmd_click("frmOrders", "txtCustomer")
        assert clicked.get("error") is None, clicked
        assert time.monotonic() - t0 >= 0.6  # action_pause of the base setting
        window = clicked["clicks"][-1]
        hwnd = ft._session.app.Forms("frmOrders").Hwnd
        x, y = win32api.GetCursorPos()
        left, top, right, bottom = w32.window_rect(int(hwnd))
        assert left <= x < right and top <= y < bottom, (x, y, window)

        changed = ft.cmd_session("configure", speed=3)
        assert changed["settings"]["effective"]["action_pause"] == 0.2
        assert changed["settings"]["base"]["typing_cps"] == 15.0  # base setting kept
        assert ft.cmd_keys([{"chars": "Rec"}, {"key": "tab"}], form="frmOrders").get("error") is None
        state = ft.cmd_state("frmOrders", controls=["txtCustomer"])
        assert state["form_state"]["controls"]["txtCustomer"]["Value"] == "Rec"
        assert ft.cmd_session("status")["settings"]["speed"] == 3.0
    finally:
        stopped = ft.cmd_session("stop")
    assert stopped["stopped"] is True
    assert pid not in _list_msaccess_pids()


def test_click_and_keys_after_access_lost_the_foreground(database):
    """Another Access instance takes the foreground; input to the session must not touch it."""
    copy = LIVE_DIR / "Caller.accdb"
    _copy_with_retry(database, copy)
    app, other_pid = _start_caller_instance(copy)
    try:
        app.DoCmd.OpenForm("frmOrders")
        other = app.Forms("frmOrders")
        other.Controls("txtQty").SetFocus()
        other_main = w32.main_window(other_pid)
        other_thread = w32.window_thread_pid(other_main)[0]

        started = ft.cmd_session("start", open_path=str(database), window_state="front")
        assert started.get("error") is None and started["access_in_foreground"] is True, started
        assert ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500).get("error") is None
        assert ft.cmd_click("frmOrders", "txtQty").get("error") is None

        assert w32.activate_window(other_main), "Windows refused the foreground to the other instance"
        time.sleep(0.5)
        other_focus = w32.focus_window(other_thread)
        assert w32.focus_window(ft._session.thread_id) == 0, "the focus loss did not happen"
        with pytest.raises(RuntimeError, match="no focus window.*Click the control first"):
            ft.cmd_keys([{"chars": "x"}], form="frmOrders")

        assert ft.cmd_click("frmOrders", "txtCustomer").get("error") is None
        assert ft.cmd_keys([{"chars": "Ann"}, {"key": "tab"}], form="frmOrders").get("error") is None
        state = ft.cmd_state("frmOrders", controls=["txtCustomer"])["form_state"]
        assert state["controls"]["txtCustomer"]["Value"] == "Ann"

        assert w32.foreground_info(other_pid)["is_own"] is True, "the other instance lost the foreground"
        assert w32.focus_window(other_thread) == other_focus != 0
        assert other.Controls("txtCustomer").Value == "Customer 1" and other.Dirty in (False, 0)
        assert other.ActiveControl.Name == "txtQty"
    finally:
        other = None
        ft.cmd_session("stop")
        _quit_caller_instance(app, other_pid)


@pytest.mark.parametrize("row", [None, 2])
def test_first_click_into_a_continuous_subform_acts(own_session, row):
    _ok(ft.cmd_open("frmOrderItems"))
    clicked = _ok(ft.cmd_click("frmOrderItems", "sfrItems.chkDone", row=row))
    assert len(clicked["clicks"]) == 1
    assert clicked["form_state"]["active_control"] == "sfrItems"
    assert _state("frmOrderItems", subform="sfrItems", controls=["chkDone"])["controls"]["chkDone"]["Value"] in (True, -1)


def test_space_key_acts_once(own_session):
    _ok(ft.cmd_open("frmOrders", inside_width=7000, inside_height=4500))
    _ok(ft.cmd_prepare("frmOrders", [{"focus": "cmdCount"}]))
    _ok(ft.cmd_keys([{"key": "space"}], form="frmOrders"))
    assert _value("txtClicks") == 1
    _ok(ft.cmd_prepare("frmOrders", [{"focus": "chkPaid"}]))
    _ok(ft.cmd_keys([{"key": "space"}], form="frmOrders"))
    assert _value("chkPaid") in (True, -1)


@pytest.fixture
def own_session(database):
    started = _ok(ft.cmd_session("start", open_path=str(database)))
    try:
        yield started
    finally:
        ft.cmd_session("stop")


def test_click_finds_controls_moved_by_anchoring(own_session):
    _ok(ft.cmd_open("frmAnchors", inside_width=12000, inside_height=4000))
    design_x = w32.dpi_for_window(w32.main_window(own_session["pid"])) * 6150 // 1440
    clicked = _ok(ft.cmd_click("frmAnchors", "chkRight"))
    assert clicked["clicks"][0]["point"][0] > design_x + 100, "the window is not wider than the form"
    assert clicked["value"] == {"before": 0, "after": -1}
    assert "warnings" not in clicked


def test_covered_control_is_an_error(own_session):
    _ok(ft.cmd_open("frmAnchors", inside_width=12000, inside_height=4000))
    with pytest.raises(RuntimeError, match="chkCovered cannot be clicked.*lblCover"):
        ft.cmd_click("frmAnchors", "chkCovered")
    assert _state("frmAnchors", controls=["chkCovered"])["controls"]["chkCovered"]["Value"] == 0


def test_click_in_a_scrolled_form(own_session):
    _ok(ft.cmd_open("frmWide", inside_width=8000, inside_height=4000))
    _ok(ft.cmd_prepare("frmWide", [{"focus": "txtFarRight"}]))  # Access scrolls to the right
    for control in ("chkFarRight", "chkLeft", "chkFarRight"):
        clicked = _ok(ft.cmd_click("frmWide", control))
        assert clicked["value"]["before"] != clicked["value"]["after"], control
        assert clicked["form_state"]["active_control"] == control
        assert "warnings" not in clicked


def _done_ids() -> list:
    rs = ft._session.app.CurrentDb().OpenRecordset("SELECT ID FROM tblItems WHERE Done ORDER BY ID")
    ids = []
    while not rs.EOF:
        ids.append(rs.Fields("ID").Value)
        rs.MoveNext()
    rs.Close()
    return ids


@pytest.mark.parametrize("form, control, subform", [
    ("frmRows", "chkRight", None),
    ("frmRowsMain", "sfrRows.chkLeft", "sfrRows"),
])
def test_click_in_rows_moved_by_anchoring(own_session, form, control, subform):
    _ok(ft.cmd_open(form, inside_width=12000, inside_height=7000))
    expected = []
    for goto, row in ((None, None), (None, 3), (None, 2), (20, 20), (None, 21)):  # also scrolled
        if goto:
            _ok(ft.cmd_prepare(form, [{"goto": goto}], subform=subform))
        clicked = _ok(ft.cmd_click(form, control, row=row))
        assert "warnings" not in clicked, clicked
        _ok(ft.cmd_prepare(form, [{"save": True}], subform=subform))
        expected.append(row or 1)
        assert _done_ids() == sorted(expected), (row, clicked["clicks"])
    # the same row again: switched back, no other record changed
    _ok(ft.cmd_click(form, control, row=21))
    _ok(ft.cmd_prepare(form, [{"save": True}], subform=subform))
    assert _done_ids() == sorted(expected[:-1])


def test_new_row_covered_control_and_stretched_combo(own_session):
    _ok(ft.cmd_open("frmRows", inside_width=12000, inside_height=7000))
    _ok(ft.cmd_combo("frmRows", "cboOrder", row=2))  # the arrow is at the end of the stretched box
    assert _state("frmRows", controls=["cboOrder"])["controls"]["cboOrder"]["Value"] in (3, "3")
    for row in (None, 3):
        with pytest.raises(RuntimeError, match="chkCovered cannot be clicked.*lblCover"):
            ft.cmd_click("frmRows", "chkCovered", row=row)
    _ok(ft.cmd_prepare("frmRows", [{"goto": 33}]))
    _ok(ft.cmd_click("frmRows", "chkRight", row="new"))
    _ok(ft.cmd_prepare("frmRows", [{"save": True}]))
    assert _done_ids() == [34]


# -- context menus ------------------------------------------------------------------------------------

MENU_ENTRIES = [
    {"text": "Filter by name", "enabled": True},
    {"text": "Locked", "enabled": False},
    {"text": "Twice", "enabled": True},
    {"text": "Twice", "enabled": True},
    {"text": "Ask", "enabled": True, "checked": True},
    {"text": "More", "enabled": True, "submenu": True},
]


def _menu_log() -> str:
    result = ft._session.call_with_timeout("menu log", lambda app: app.Eval("ReadMenuLog()"), 3.0)
    assert result["status"] == "ok", result
    return result["value"] or ""


@pytest.fixture
def menu_session(database, request):
    started = _ok(ft.cmd_session("start", open_path=str(database), window_state=getattr(request, "param", "hidden")))
    try:
        assert ft._session.call_with_timeout("menus", lambda app: app.Eval("CreateMenus()"), 5.0)["status"] == "ok"
        yield started
    finally:
        ft.cmd_session("stop")


def _open_context_menu(form, control, row=None) -> dict:
    result = _ok(ft.cmd_click(form, control, row=row, button="right"))
    assert result["menu"]["open"] is True, pprint.pformat(result)  # complete, pytest shortens a dict
    return result


@pytest.mark.parametrize("menu_session", ["hidden", "behind"], indirect=True)
@pytest.mark.parametrize("name", ["MenuBar", "MenuPopup", "MenuApi"])
def test_context_menu(menu_session, name):
    form = f"frm{name}"
    _ok(ft.cmd_open(form))
    assert _open_context_menu(form, "txtName")["menu"]["entries"] == MENU_ENTRIES
    assert _menu_log() == "up 2;"  # MouseUp fires once

    # an open menu is reported, not worked around
    for blocked in (ft.cmd_click(form, "txtOrder"), ft.cmd_keys([{"key": "tab"}], form=form)):
        assert "context menu" in blocked["error"] and blocked["menu"]["open"]
    assert ft.cmd_state(form)["menu"]["entries"] == MENU_ENTRIES

    for text, message in (("Nothing", "no entry"), ("Locked", "disabled"), ("Twice", "2 entries"),
                          ("More", "submenu")):
        with pytest.raises(ValueError, match=message):
            ft.cmd_menu("choose", text=text)
    assert _ok(ft.cmd_menu("read"))["menu"]["entries"] == MENU_ENTRIES
    assert _menu_log() == ""

    chosen = _ok(ft.cmd_menu("choose", text="&Filter by name", form=form))
    assert chosen["chosen"]["text"] == "Filter by name" and "menu" not in chosen
    assert _menu_log() == "filter 1;"

    # an open submenu, as the mouse pointer opens it: the wanted entry is in the menu behind it
    _open_context_menu(form, "txtName")
    session = ft._session
    more = [entry["text"] for entry in MENU_ENTRIES].index("More")
    assert mnu.mark_entry(session.pid, session.open_menu(), more)
    w32.post_key_down(session.open_menu().target, "right")
    time.sleep(1)
    assert [entry["text"] for entry in session.open_menu().entries] == ["Inner"]
    assert _ok(ft.cmd_menu("choose", text="Filter by name", form=form))["chosen"]["text"] == "Filter by name"
    assert _menu_log() == "up 2;filter 1;"

    # close without choosing
    _open_context_menu(form, "txtName")
    assert "menu" not in _ok(ft.cmd_menu("close", form=form))
    assert _menu_log() == "up 2;"
    assert ft.cmd_menu("read")["menu"] == {"open": False}
    assert "no context menu" in ft.cmd_menu("choose", text="Ask")["error"]

    # an entry that opens a message box
    _open_context_menu(form, "txtName")
    asked = ft.cmd_menu("choose", text="Ask")
    assert asked["dialog"]["dialogs"][0]["title"] == "Menu box"
    assert ft.cmd_dialog("answer", "yes")["dialog_closed"]
    assert _menu_log() == "up 2;answer 6;"

    # rows of a continuous subform
    _ok(ft.cmd_open(form, action="close"))
    _ok(ft.cmd_open("frmMenuMain", inside_width=14000, inside_height=4000))
    for row in (3, 2):
        _open_context_menu("frmMenuMain", f"sfr{name}.txtName", row=row)
        _ok(ft.cmd_menu("choose", text="filter by name", form="frmMenuMain"))
        assert _menu_log() == f"up 2;filter {row};"

    # input works as before
    _ok(ft.cmd_click("frmMenuMain", "txtMain"))
    _ok(ft.cmd_keys([{"chars": "x"}, {"key": "tab"}], form="frmMenuMain"))


def test_context_menu_of_the_form_and_no_menu(menu_session):
    _ok(ft.cmd_open("frmMenuBar"))
    entries = _open_context_menu("frmMenuBar", "txtOrder", row=2)["menu"]["entries"]
    assert entries[0]["text"] == "Filter by form"
    _ok(ft.cmd_menu("choose", text="Filter by form"))
    assert _menu_log() == "filter 2;"
    _ok(ft.cmd_open("frmMenuPopup"))
    assert _ok(ft.cmd_click("frmMenuPopup", "txtOrder", button="right"))["menu"] == {"open": False}


@pytest.mark.parametrize("form", ["frmMenuBar", "frmMenuPopup", "frmMenuApi"])
def test_stop_with_an_open_context_menu(menu_session, form):
    _ok(ft.cmd_open(form))
    _open_context_menu(form, "txtName")
    stopped = ft.cmd_session("stop")
    assert stopped["quit"] == "ok"  # not blocked by the menu; Access may still end slowly, with or without a menu
    assert menu_session["pid"] not in _list_msaccess_pids()


def test_built_in_context_menu(menu_session):
    _ok(ft.cmd_open("frmOrders"))
    entries = _open_context_menu("frmOrders", "txtCustomer")["menu"]["entries"]
    assert len(entries) > 3 and all(entry["text"] for entry in entries), entries
    _ok(ft.cmd_menu("close"))
    _ok(ft.cmd_open("frmItemsDS", view="datasheet"))
    _ok(ft.cmd_prepare("frmItemsDS", [{"calibrate": "txtName"}]))
    clicked = _open_context_menu("frmItemsDS", "txtName", row=3)
    assert clicked["form_state"]["current_record"] == 3
    _ok(ft.cmd_menu("close"))
