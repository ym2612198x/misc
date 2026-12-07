"""
Multi Custom Headers - Burp Suite Extension
Adds multiple configurable headers to all in-scope requests.

Load via: Extender > Extensions > Add > Extension type: Python
Requires Jython standalone JAR configured in Extender > Options.
"""

from burp import IBurpExtender, IHttpListener, ITab, ISessionHandlingAction
from javax.swing import (JPanel, JTable, JScrollPane, JButton,
                          JTextField, BoxLayout, Box, JLabel)
from javax.swing.table import DefaultTableModel
from java.awt import BorderLayout, FlowLayout, Dimension
import java.lang.String as JString


EXTENSION_NAME = "Multi Custom Headers"

# --- Default headers loaded on startup (edit as needed) ---
DEFAULT_HEADERS = [
    # ("X-Forwarded-For", "127.0.0.1"),
    # ("X-Custom-Header", "value"),
]


class BurpExtender(IBurpExtender, IHttpListener, ISessionHandlingAction, ITab):

    def registerExtenderCallbacks(self, callbacks):
        self._callbacks = callbacks
        self._helpers = callbacks.getHelpers()
        callbacks.setExtensionName(EXTENSION_NAME)

        self._build_ui()

        callbacks.addSuiteTab(self)
        callbacks.registerHttpListener(self)
        callbacks.registerSessionHandlingAction(self)
        print("[+] {} loaded".format(EXTENSION_NAME))

    # ------------------------------------------------------------------ ISessionHandlingAction

    def getActionName(self):
        return EXTENSION_NAME

    def performAction(self, currentRequest, macroItems):
        self._inject_headers(currentRequest)

    # ------------------------------------------------------------------ UI

    def _build_ui(self):
        self._panel = JPanel(BorderLayout())

        # Table
        self._model = DefaultTableModel(["Header Name", "Header Value"], 0)
        for name, value in DEFAULT_HEADERS:
            self._model.addRow([name, value])

        self._table = JTable(self._model)
        self._table.setFillsViewportHeight(True)
        scroll = JScrollPane(self._table)

        # Input row
        input_panel = JPanel(FlowLayout(FlowLayout.LEFT))
        self._name_field = JTextField(20)
        self._value_field = JTextField(30)

        add_btn = JButton("Add", actionPerformed=self._add_header)
        remove_btn = JButton("Remove Selected", actionPerformed=self._remove_header)
        clear_btn = JButton("Clear All", actionPerformed=self._clear_headers)

        input_panel.add(JLabel("Name:"))
        input_panel.add(self._name_field)
        input_panel.add(JLabel("Value:"))
        input_panel.add(self._value_field)
        input_panel.add(add_btn)
        input_panel.add(remove_btn)
        input_panel.add(clear_btn)

        # Scope checkbox
        scope_panel = JPanel(FlowLayout(FlowLayout.LEFT))
        from javax.swing import JCheckBox
        self._scope_only = JCheckBox("Apply to in-scope requests only", True)
        scope_panel.add(self._scope_only)

        bottom = JPanel()
        bottom.setLayout(BoxLayout(bottom, BoxLayout.Y_AXIS))
        bottom.add(scope_panel)
        bottom.add(input_panel)

        self._panel.add(scroll, BorderLayout.CENTER)
        self._panel.add(bottom, BorderLayout.SOUTH)

    def _add_header(self, event):
        name = self._name_field.getText().strip()
        value = self._value_field.getText().strip()
        if name:
            self._model.addRow([name, value])
            self._name_field.setText("")
            self._value_field.setText("")

    def _remove_header(self, event):
        selected = self._table.getSelectedRows()
        for row in reversed(selected):
            self._model.removeRow(row)

    def _clear_headers(self, event):
        self._model.setRowCount(0)

    # ------------------------------------------------------------------ ITab

    def getTabCaption(self):
        return EXTENSION_NAME

    def getUiComponent(self):
        return self._panel

    # ------------------------------------------------------------------ IHttpListener

    def processHttpMessage(self, toolFlag, messageIsRequest, messageInfo):
        if not messageIsRequest:
            return
        if self._scope_only.isSelected():
            url = self._helpers.analyzeRequest(messageInfo).getUrl()
            if not self._callbacks.isInScope(url):
                return
        self._inject_headers(messageInfo)

    # ------------------------------------------------------------------ shared

    def _inject_headers(self, messageInfo):
        if self._model.getRowCount() == 0:
            return

        request = messageInfo.getRequest()
        analyzed = self._helpers.analyzeRequest(request)
        headers = list(analyzed.getHeaders())
        body = request[analyzed.getBodyOffset():]

        for i in range(self._model.getRowCount()):
            name = str(self._model.getValueAt(i, 0)).strip()
            value = str(self._model.getValueAt(i, 1)).strip()
            if not name:
                continue
            header_line = "{}: {}".format(name, value)
            replaced = False
            for j, h in enumerate(headers[1:], start=1):
                if h.lower().startswith(name.lower() + ":"):
                    headers[j] = header_line
                    replaced = True
                    break
            if not replaced:
                headers.append(header_line)

        new_request = self._helpers.buildHttpMessage(headers, body)
        messageInfo.setRequest(new_request)
