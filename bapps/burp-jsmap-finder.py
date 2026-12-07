from burp import IBurpExtender, IScannerCheck, IScanIssue, IHttpRequestResponse, IProxyListener
from java.io import PrintWriter
from java.net import URL
import re


class BurpExtender(IBurpExtender, IScannerCheck, IProxyListener):

    def registerExtenderCallbacks(self, callbacks):
        self._callbacks = callbacks
        self._helpers = callbacks.getHelpers()
        self._stdout = PrintWriter(callbacks.getStdout(), True)

        callbacks.setExtensionName("JS Map File Scanner")
        callbacks.registerScannerCheck(self)
        callbacks.registerProxyListener(self)

        self._stdout.println("[*] JS Map File Scanner loaded")

    # ------------------------------------------------------------------ #
    # Proxy listener: runs passive scan on all proxied responses
    # ------------------------------------------------------------------ #
    def processProxyMessage(self, messageIsRequest, message):
        if messageIsRequest:
            return
        self._stdout.println("[DEBUG] processProxyMessage response for: " + str(
            self._helpers.analyzeRequest(message.getMessageInfo()).getUrl()))
        self._run_passive(message.getMessageInfo())

    # ------------------------------------------------------------------ #
    # Passive scan: look for .js.map references in JS responses
    # ------------------------------------------------------------------ #
    def doPassiveScan(self, baseRequestResponse):
        return self._run_passive(baseRequestResponse)

    def _run_passive(self, baseRequestResponse):
        issues = []

        response = baseRequestResponse.getResponse()
        if not response:
            return issues

        request_info = self._helpers.analyzeRequest(baseRequestResponse)
        self._stdout.println("[DEBUG] _run_passive called for: " + str(request_info.getUrl()))

        analyzedResponse = self._helpers.analyzeResponse(response)
        body_offset = analyzedResponse.getBodyOffset()
        body = self._helpers.bytesToString(response[body_offset:])

        patterns = [
            r'//[#@]\s*sourceMappingURL=([^\s]+\.map)',
            r'["\']([^"\']+\.js\.map)["\']',
            r'(https?://[^\s"\'<>]+\.js\.map)',
        ]

        found_maps = set()
        for pattern in patterns:
            for match in re.finditer(pattern, body):
                found_maps.add(match.group(1))

        if not found_maps:
            return issues

        base_url = request_info.getUrl()

        for map_ref in found_maps:
            if map_ref.startswith("http"):
                map_url = map_ref
            else:
                map_url = self._resolve_url(str(base_url), map_ref)

            self._stdout.println("[+] Found map reference: " + map_url)

            fetched = self._fetch_map(map_url, baseRequestResponse)
            accessible = fetched is not None and self._get_status(fetched) == 200

            detail = (
                "<b>Source map reference found:</b> <code>{}</code><br>"
                "<b>Accessible:</b> {}"
            ).format(map_url, "Yes - source map is publicly accessible!" if accessible else "No (reference exists but file not reachable)")

            issue = _MapIssue(
                httpService=baseRequestResponse.getHttpService(),
                url=base_url,
                httpMessages=[baseRequestResponse] + ([fetched] if fetched else []),
                name="JavaScript Source Map Exposed" if accessible else "JavaScript Source Map Reference Found",
                detail=detail,
                severity="High" if accessible else "Information",
                confidence="Certain" if accessible else "Firm",
                helpers=self._helpers,
            )
            issues.append(issue)
            # Report directly to Scanner when called from proxy listener
            self._callbacks.addScanIssue(issue)

        return issues

    # ------------------------------------------------------------------ #
    # Active scan: append .map to any .js requests and check response
    # ------------------------------------------------------------------ #
    def doActiveScan(self, baseRequestResponse, insertionPoint):
        issues = []

        request_info = self._helpers.analyzeRequest(baseRequestResponse)
        url = str(request_info.getUrl())

        # Only probe JS files
        if not re.search(r'\.js(\?|$)', url):
            return issues

        map_url = re.sub(r'\.js(\?.*)?$', '.js.map', url)

        if map_url == url:
            return issues

        fetched = self._fetch_map(map_url, baseRequestResponse)
        if fetched and self._get_status(fetched) == 200:
            self._stdout.println("[+] Active scan found accessible map: " + map_url)
            issues.append(
                _MapIssue(
                    httpService=baseRequestResponse.getHttpService(),
                    url=request_info.getUrl(),
                    httpMessages=[fetched],
                    name="JavaScript Source Map Exposed (Active)",
                    detail="Active scan confirmed <code>{}</code> is publicly accessible.".format(map_url),
                    severity="High",
                    confidence="Certain",
                    helpers=self._helpers,
                )
            )

        return issues

    def consolidateDuplicateIssues(self, existingIssue, newIssue):
        if existingIssue.getIssueName() == newIssue.getIssueName() and \
                str(existingIssue.getUrl()) == str(newIssue.getUrl()):
            return -1  # keep existing
        return 0

    # ------------------------------------------------------------------ #
    # Helpers
    # ------------------------------------------------------------------ #
    def _fetch_map(self, map_url, baseRequestResponse):
        try:
            url_obj = URL(map_url)
            service = self._helpers.buildHttpService(
                url_obj.getHost(),
                url_obj.getPort() if url_obj.getPort() != -1 else (443 if url_obj.getProtocol() == "https" else 80),
                url_obj.getProtocol() == "https"
            )
            path = url_obj.getFile() or "/"
            request = self._helpers.buildHttpRequest(URL(map_url))
            return self._callbacks.makeHttpRequest(service, request)
        except Exception as e:
            self._stdout.println("[-] Failed to fetch {}: {}".format(map_url, str(e)))
            return None

    def _get_status(self, requestResponse):
        try:
            return self._helpers.analyzeResponse(requestResponse.getResponse()).getStatusCode()
        except Exception:
            return 0

    def _resolve_url(self, base, ref):
        # Simple relative URL resolver
        if ref.startswith("/"):
            # Absolute path
            m = re.match(r'(https?://[^/]+)', base)
            return m.group(1) + ref if m else ref
        else:
            # Relative to current directory
            base_dir = re.sub(r'[^/]+$', '', base.split('?')[0])
            return base_dir + ref


# ------------------------------------------------------------------ #
# IScanIssue implementation
# ------------------------------------------------------------------ #
class _MapIssue(IScanIssue):

    def __init__(self, httpService, url, httpMessages, name, detail, severity, confidence, helpers):
        self._httpService = httpService
        self._url = url
        self._httpMessages = httpMessages
        self._name = name
        self._detail = detail
        self._severity = severity
        self._confidence = confidence

    def getUrl(self):               return self._url
    def getIssueName(self):         return self._name
    def getIssueType(self):         return 0
    def getSeverity(self):          return self._severity
    def getConfidence(self):        return self._confidence
    def getIssueBackground(self):
        return ("Source map files (.js.map) contain the original pre-minified JavaScript source code. "
                "Exposing these files can reveal application logic, internal API endpoints, secrets "
                "hardcoded in JS, and significantly reduces the effort required to reverse-engineer the application.")
    def getRemediationBackground(self): return "Remove source map files from production deployments or restrict access via server configuration."
    def getIssueDetail(self):       return self._detail
    def getRemediationDetail(self): return None
    def getHttpMessages(self):      return self._httpMessages
    def getHttpService(self):       return self._httpService
