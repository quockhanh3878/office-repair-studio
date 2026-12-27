"""Bounded, read-only advisor for explicitly supplied *synthetic/redacted* logs.

Learned from Excel Optimizer v0.6's described Repair Log Analyzer. Recognises a
conservative Excel recoveryLog XML subset (SpreadsheetML transitional namespace).
Microsoft Support documents File Recovery, not a normative recovery-log grammar:
https://support.microsoft.com/en-us/excel/repairing-a-corrupted-workbook
No actual Office recovery log/native Word, Excel or PowerPoint was tested here.
No raw log text, paths, workbook names, cell/sheet indices or identities leave
this module. This parser never opens files, follows links or attempts repair.
"""
from __future__ import annotations

from dataclasses import asdict, dataclass, fields
import re
import unicodedata
from xml.parsers import expat

EXCEL_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
_XML_NS = 'http://www.w3.org/XML/1998/namespace'
_RULE_REF = 'Excel Optimizer v0.6: Repair Log Analyzer (synthetic subset)'
SUPPORT_REF = 'https://support.microsoft.com/en-us/excel/repairing-a-corrupted-workbook'


@dataclass(frozen=True)
class RepairLogLimits:
    max_bytes: int = 262144
    max_nodes: int = 2048
    max_depth: int = 12
    max_records: int = 512
    max_node_chars: int = 4096
    max_total_chars: int = 131072
    max_attributes: int = 8

    def __post_init__(self):
        # Caller can lower, not raise, the audited MVP ceilings.
        for f in fields(self):
            value = getattr(self, f.name)
            if type(value) is not int or not 1 <= value <= f.default:
                raise ValueError('Giới hạn nhật ký phải là số nguyên dương trong trần MVP.')


_CATEGORIES = {
    'removed_record': ('RLOG-001', 'high', 'Nhật ký nêu bản ghi bị loại bỏ.'),
    'repaired_record': ('RLOG-002', 'warning', 'Nhật ký nêu bản ghi được sửa.'),
    'removed_feature': ('RLOG-003', 'high', 'Nhật ký nêu tính năng bị loại bỏ.'),
    'repaired_feature': ('RLOG-004', 'warning', 'Nhật ký nêu tính năng được sửa.'),
    'removed_part': ('RLOG-005', 'high', 'Nhật ký nêu thành phần gói bị loại bỏ.'),
    'replaced_part': ('RLOG-006', 'high', 'Nhật ký nêu thành phần gói bị thay thế.'),
    'repaired_part': ('RLOG-007', 'warning', 'Nhật ký nêu thành phần gói được sửa.'),
}
_CONTAINER = {
    'removedRecords': ('removedRecord', 'removed_record'),
    'repairedRecords': ('repairedRecord', 'repaired_record'),
    'removedFeatures': ('removedFeature', 'removed_feature'),
    'repairedFeatures': ('repairedFeature', 'repaired_feature'),
    'removedParts': ('removedPart', 'removed_part'),
    'repairedParts': ('repairedPart', 'repaired_part'),
    'replacedParts': ('replacedPart', 'replaced_part'),
}
_PREFIX = {
    'removed records': 'removed_record', 'removed record': 'removed_record',
    'repaired records': 'repaired_record', 'repaired record': 'repaired_record',
    'removed feature': 'removed_feature', 'repaired feature': 'repaired_feature',
    'removed part': 'removed_part', 'replaced part': 'replaced_part', 'repaired part': 'repaired_part',
}
_PREFIX_RE = re.compile(r'^\s*(' + '|'.join(re.escape(x) for x in sorted(_PREFIX, key=len, reverse=True)) + r')\s*:', re.I)

# Package references are *descriptors only*. Do not open, emit or reconstruct them.
# Known structural names with bounded numeric suffixes, not arbitrary filenames.
_N = r'[0-9]{1,8}'
_PART_RULES = tuple((re.compile(r'/?' + p + r'\Z', re.I), k) for p, k in (
    (r'xl/workbook\.(?:xml|bin)', 'workbook'),
    (r'xl/worksheets/sheet' + _N + r'\.(?:xml|bin)', 'worksheet'),
    (r'xl/styles\.(?:xml|bin)', 'styles'),
    (r'xl/sharedStrings\.(?:xml|bin)', 'shared_strings'),
    (r'xl/calcChain\.(?:xml|bin)', 'calculation_chain'),
    (r'xl/tables/table' + _N + r'\.(?:xml|bin)', 'table'),
    (r'xl/drawings/drawing' + _N + r'\.(?:xml|bin)', 'drawing'),
    (r'xl/charts/chart' + _N + r'\.(?:xml|bin)', 'chart'),
    (r'xl/pivotTables/pivotTable' + _N + r'\.(?:xml|bin)', 'pivot_table'),
    (r'xl/pivotCache/pivotCache(?:Definition|Records)' + _N + r'\.(?:xml|bin)', 'pivot_cache'),
    (r'xl/comments' + _N + r'\.(?:xml|bin)', 'comments'),
    (r'xl/threadedComments/threadedComment' + _N + r'\.(?:xml|bin)', 'comments'),
    (r'xl/externalLinks/externalLink' + _N + r'\.(?:xml|bin)', 'external_link'),
    (r'xl/connections\.(?:xml|bin)', 'connections'),
    (r'xl/queryTables/queryTable' + _N + r'\.(?:xml|bin)', 'query_table'),
    (r'xl/theme/theme' + _N + r'\.xml', 'theme'),
    (r'xl/vbaProject\.bin', 'vba_project'),
    (r'xl/metadata\.(?:xml|bin)', 'metadata'),
    (r'xl/_rels/workbook\.(?:xml|bin)\.rels', 'relationships'),
    (r'xl/worksheets/_rels/sheet' + _N + r'\.(?:xml|bin)\.rels', 'relationships'),
    (r'_rels/\.rels', 'relationships'),
    (r'\[Content_Types\]\.xml', 'content_types'),
    (r'docProps/(?:core|app|custom)\.xml', 'document_properties'),
))
# Delimiters exclude external URL or nested path prefix; token includes suspect
# traversal/encoded characters so the structural allowlist cannot be shortened.
_PART_TOKEN = re.compile(r'(?<![\w/\\:])/?(?:(?:xl|docProps|_rels)/[^\s,;()<>\'\"]+|\[Content_Types\]\.xml)(?=$|[\s,;()<>\'\"])', re.I)

# Exact, finite vocabulary. Unknown text never becomes a finding string.
_COMPONENT_LABELS = {
    'formula': 'formula', 'formulas': 'formula', 'cell information': 'cell_data',
    'cell data': 'cell_data', 'cells': 'cell_data', 'named range': 'defined_name',
    'named ranges': 'defined_name', 'defined name': 'defined_name', 'defined names': 'defined_name',
    'format': 'formatting', 'formatting': 'formatting', 'styles': 'formatting',
    'conditional formatting': 'conditional_formatting', 'data validation': 'data_validation',
    'merge cells': 'merged_cells', 'merged cells': 'merged_cells', 'hyperlinks': 'hyperlinks',
    'hyperlink': 'hyperlinks', 'worksheet properties': 'worksheet_properties',
    'workbook properties': 'workbook_properties', 'view': 'view', 'worksheet view': 'view',
    'table': 'table', 'table report': 'table', 'autofilter': 'filter', 'auto filter': 'filter',
    'pivottable': 'pivot_table', 'pivot table': 'pivot_table', 'pivottable report': 'pivot_table',
    'pivottable view': 'pivot_table', 'pivot cache': 'pivot_cache', 'drawing': 'drawing',
    'drawing shape': 'drawing', 'shape': 'drawing', 'chart': 'chart', 'comments': 'comments',
    'comment': 'comments', 'external link': 'external_link', 'external links': 'external_link',
    'connections': 'connections', 'query table': 'query_table', 'calculation chain': 'calculation_chain',
    'calculation properties': 'calculation_chain', 'document theme': 'theme', 'theme': 'theme',
    'vba project': 'vba_project', 'macro': 'vba_project', 'metadata': 'metadata',
    'relationships': 'relationships', 'shared strings': 'shared_strings',
}
_SENSITIVE_COMPONENTS = {'formula', 'cell_data', 'defined_name', 'data_validation', 'table',
                         'pivot_table', 'pivot_cache', 'vba_project', 'external_link',
                         'connections', 'shared_strings', 'calculation_chain', 'query_table'}
_COMPONENT_ADVICE = {
    'formula': 'Đối chiếu công thức, ô và kết quả trên hai bản sao; không suy ra công thức bị mất từ nhật ký.',
    'cell_data': 'Đối chiếu dữ liệu theo nguồn đáng tin cậy; nhật ký không cho biết từng ô bị mất.',
    'formatting': 'Kiểm tra style/định dạng và ý nghĩa số/ngày trên bản sao; không gộp style tự động.',
    'conditional_formatting': 'So sánh quy tắc, phạm vi và kết quả hiển thị; không xóa quy tắc tự động.',
    'data_validation': 'Đối chiếu quy tắc, phạm vi, giá trị hợp lệ; không nới validation tự động.',
    'merged_cells': 'Đối chiếu vùng gộp và dữ liệu trong vùng; không gộp ô tự động.',
    'defined_name': 'Kiểm tra tên vùng và các công thức phụ thuộc trên bản sao.',
    'calculation_chain': 'Kiểm tra cấu trúc tính toán và công thức; chưa tính lại hoặc xác minh số liệu.',
    'table': 'Đối chiếu phạm vi, công thức bảng, bộ lọc và hàng dữ liệu.',
    'pivot_table': 'Đối chiếu cấu hình tổng hợp, nguồn và kết quả; không Refresh nguồn ngoài tự động.',
    'pivot_cache': 'Đối chiếu dữ liệu nguồn và cấu trúc cache; không xóa hoặc refresh tự động.',
    'external_link': 'Kiểm tra tham chiếu trên bản sao offline; không mở liên kết hoặc tải nguồn.',
    'connections': 'Đối chiếu cấu hình truy vấn đã khử dữ liệu; không kết nối nguồn.',
    'query_table': 'Đối chiếu cấu hình bảng truy vấn; không Refresh nguồn.',
    'vba_project': 'Giữ nguyên bản gốc; không chạy hoặc sửa macro, không thay đổi bảo mật.',
    'shared_strings': 'Đối chiếu giá trị văn bản và chỉ số tham chiếu trên bản sao.',
    'hyperlinks': 'Đối chiếu liên kết từ nguồn đã biết; không truy cập đích liên kết.',
    'drawing': 'Đối chiếu đối tượng, vị trí và nội dung hiển thị trên bản sao.',
    'chart': 'Đối chiếu series, nguồn, nhãn và hình thức biểu đồ trên bản sao.',
}
_PRIVACY_RE = re.compile(
    r'(?:[a-z]:[\\/]|\\|\b(?:[a-z][a-z0-9+.-]*://|file:|mailto:|smb:)|'
    r'(?<![\w])/[^\s]|(?<![\w])[a-z0-9_.-]+/[a-z0-9_.-]+|'
    r'\.{1,2}[/\\]|%(?:2e|2f|5c)|'
    r'[\w.+-]+@[\w.-]+\.[a-z]{2,}|'
    r'(?<!\d)\d{9,}(?!\d)|(?<!\d)\+?\d{2,4}[ ().-]+\d{2,4}[ ().-]+\d{3,5}(?!\d)|'
    r'\b\d{1,3}(?:\.\d{1,3}){3}\b|'
    r'\b[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\b|'
    r'\b(?:password|passwd|secret|credential|access[_ -]?token|api[_ -]?key|authorization|cookie|ssn|passport)\s*[:=]\s*\S+)',
    re.I,
)
_PROTECTED_RE = re.compile(r'\b(?:encrypted|encryption|password[- ]protected|protected\s+(?:workbook|view|sheet|file)|information rights management|IRM|DRM)\b|mật khẩu|mã hóa|được bảo vệ', re.I)
_SAFE_LOG_NAME = re.compile(r'(?:error[0-9]{1,10}(?:_[0-9]{1,4})?|(?:synthetic|fixture|recovery|redacted)(?:[-_][0-9]{1,4})?)\.xml\Z', re.I)
_SAFE_DOC_NAME = re.compile(r'(?:synthetic|fixture|redacted)(?:[-_][0-9]{1,4})?\.(?:xlsx|xlsm|xlsb|xls|docx|pptx)\Z', re.I)
_DOC_TOKEN = re.compile(r'[^\s\'\"<>]+\.(?:xlsx|xlsm|xlsb|xls|docx|docm|doc|pptx|pptm|ppt)(?=$|[\s\'\"<>.,;:)])', re.I)


class _Stop(Exception):
    def __init__(self, code: str):
        self.code = code
        super().__init__(code)


_ISSUES = {
    'RLOG-008': ('warning', 'Chỉ nhận diện được một phần nhật ký hoặc chưa xác định được nhóm thành phần.', 'Đối chiếu bản sao và mã quy tắc; không suy đoán dữ liệu bị mất.'),
    'RLOG-009': ('warning', 'Nhật ký nhận diện được nhưng không có bản ghi sửa/xóa đủ để kết luận.', 'Kiểm tra nhật ký tổng hợp khác và so sánh bản sao; không coi đây là tệp sạch.'),
    'RLOG-010': ('high', 'XML không hoàn chỉnh hoặc không hợp lệ; không sử dụng kết quả từng phần.', 'Cung cấp bản nhật ký XML tổng hợp/đã khử dữ liệu còn nguyên vẹn.'),
    'RLOG-011': ('high', 'Cấu trúc XML không được phép trong phạm vi khảo sát an toàn.', 'Không dùng DTD, entity tùy chỉnh, external reference hay chỉ thị xử lý.'),
    'RLOG-012': ('high', 'Đầu vào không đạt bộ lọc đường dẫn, định danh hoặc dữ liệu nhạy cảm.', 'Chỉ cung cấp nhật ký tổng hợp đã bỏ đường dẫn, tên tệp cá nhân và dữ liệu nhạy cảm; không gửi bản gốc.'),
    'RLOG-013': ('high', 'Vượt giới hạn tài nguyên của bộ phân tích; chưa có kết quả đáng tin cậy.', 'Dùng fixture nhỏ đúng giới hạn; không nới bảo vệ hoặc coi số liệu thiếu là sạch.'),
    'RLOG-014': ('high', 'Có dấu hiệu nội dung được bảo vệ/mã hóa trong đầu vào.', 'Dừng xử lý tự động; giữ bản gốc và xác minh quyền, không bỏ bảo vệ/mật khẩu.'),
    'RLOG-015': ('info', 'Định dạng nhật ký chưa được nhận diện trong phạm vi MVP.', 'Word/PowerPoint và định dạng khác chưa được xác nhận; dùng fixture Excel recoveryLog XML đã khử dữ liệu.'),
    'RLOG-016': ('high', 'Đầu vào hoặc mã hóa không được hỗ trợ.', 'Chỉ dùng dữ liệu XML tổng hợp UTF-8/UTF-16 hợp lệ, trong giới hạn cho phép.'),
}
_LIMITATIONS = [
    'Chỉ nhận diện một tập con cấu trúc nhật ký Excel recoveryLog trên fixture tổng hợp/đã khử dữ liệu; chưa xác minh schema theo phiên bản Office hoặc mọi ngôn ngữ.',
    'Nhật ký tự khai báo thao tác; không xác minh Excel thực sự sửa được workbook, từng ô bị ảnh hưởng, dữ liệu/logic/công thức còn đúng hay chưa.',
    'Không đọc workbook, không mở đường dẫn, không chạy Office/macro, không sửa hoặc ghi đè tệp. Native validation NOT_RUN.',
    'Bộ lọc riêng tư bảo thủ cho đường dẫn/định danh thường gặp không chứng minh phát hiện mọi PII; chỉ dùng fixture tổng hợp và không xuất văn bản thô.',
]


def _finding(code: str, severity: str, message: str, recommendation: str, evidence: dict | None = None) -> dict:
    return {'code': code, 'severity': severity, 'message': message,
            'recommendation': recommendation, 'evidence': evidence or {}}


def _issue(code: str) -> dict:
    severity, message, recommendation = _ISSUES[code]
    return _finding(code, severity, message, recommendation, {'rule_ref': _RULE_REF})


def _result(status: str, limits: RepairLogLimits, *, app: str = 'unknown',
            size_bytes: int | None = None, findings: list[dict] | None = None,
            counted: bool = False, categories: dict[str, int] | None = None,
            components: dict[str, int] | None = None, parts: dict[str, int] | None = None,
            unknown_entries: int | None = None, reason_code: str | None = None) -> dict:
    return {
        'schema_version': 'repair-log-advisor/1', 'app': app,
        'format': 'excel_recovery_log_xml' if app == 'excel' else 'unknown',
        'status': status, 'evidence_kind': 'synthetic_recovery_log',
        'native_validation': 'NOT_RUN', 'auto_repair': False, 'modified_files': 0,
        'source_bytes': size_bytes, 'counts_available': counted,
        # Null means not classified. Do not interpret blocked input as zero issues.
        'categories': {k: categories.get(k, 0) for k in _CATEGORIES} if counted and categories is not None else None,
        'components': dict(sorted(components.items())) if counted and components is not None else None,
        'part_kinds': dict(sorted(parts.items())) if counted and parts is not None else None,
        'unknown_entries': unknown_entries if counted else None,
        'findings': findings or [], 'reason_code': reason_code,
        'limits': asdict(limits), 'limitations': list(_LIMITATIONS),
        'rule_refs': [_RULE_REF, SUPPORT_REF],
    }


def _name(value: str) -> tuple[str, str]:
    if '|' not in value:
        return '', value
    return tuple(value.split('|', 1))  # type: ignore[return-value]


def _part_kind(path: str) -> tuple[str, str] | None:
    for pattern, kind in _PART_RULES:
        if pattern.fullmatch(path):
            suffix = path.rsplit('.', 1)[-1].lower()
            return kind, suffix
    return None


def _text_parts(text: str, *, metadata_name: str = '') -> tuple[tuple[str, str], ...]:
    """Privacy gate and safe package-kind recognition, never returns raw text."""
    # Reject invisible format/bidi/control characters, since they can disguise
    # path/identity markers. Do not normalise the source itself: only the guard.
    if any(unicodedata.category(c) in ('Cf', 'Cc') and c not in '\t\n\r' for c in text):
        raise _Stop('RLOG-012')
    if metadata_name == 'logFileName' and text.strip():
        name = text.strip()
        if _SAFE_LOG_NAME.fullmatch(name) or name.casefold() in ('[redacted]', 'redacted'):
            return ()
        raise _Stop('RLOG-012')
    parts = []
    def redact_part(match: re.Match) -> str:
        candidate = match.group(0)
        kind = _part_kind(candidate)
        if kind is None:
            # Some package part names can contain identities or external/traversal
            # paths; only the tested structural subset is accepted by this MVP.
            raise _Stop('RLOG-012')
        parts.append(kind)
        return '[package-part]'
    reduced = _PART_TOKEN.sub(redact_part, text)
    guarded = unicodedata.normalize('NFKC', reduced)
    for match in _DOC_TOKEN.finditer(guarded):
        if not _SAFE_DOC_NAME.fullmatch(match.group(0)):
            raise _Stop('RLOG-012')
    if _PRIVACY_RE.search(guarded):
        raise _Stop('RLOG-012')
    if _PROTECTED_RE.search(guarded):
        raise _Stop('RLOG-014')
    return tuple(parts)


def _record_component(text: str, parts: tuple[tuple[str, str], ...], category: str) -> tuple[str, str] | None:
    """Return recognised component and possibly revised category; None = conflict."""
    prefix = _PREFIX_RE.match(text)
    if prefix:
        declared = _PREFIX[prefix.group(1).casefold()]
        if declared != category:
            if category == 'removed_part' and declared == 'replaced_part':
                category = declared
            else:
                return None
        body = text[prefix.end():]
    else:
        # Localised text can still be counted by structural tag; don't pretend
        # the actual descriptive phrase was understood.
        return 'unknown', category
    first_part = _PART_TOKEN.search(body)
    description = body[:first_part.start()] if first_part else body
    description = re.sub(r'\s+from\s*$', '', description, flags=re.I)
    description = re.sub(r'\s+', ' ', description.strip(' \t\r\n.:;,()')).casefold()
    component = _COMPONENT_LABELS.get(description, 'unknown')
    if not description and category.endswith('_part') and len(parts) == 1:
        component = parts[0][0]
    return component, category


class _Reader:
    def __init__(self, limits: RepairLogLimits):
        self.limits = limits
        self.nodes = 0
        self.total_chars = 0
        self.stack: list[dict] = []
        self.root: tuple[str, str] | None = None
        self.records = 0
        self.partial = False
        self.unknown_entries = 0
        self.categories = {k: 0 for k in _CATEGORIES}
        self.components: dict[str, int] = {}
        self.parts: dict[str, int] = {}
        self.groups: dict[tuple[str, str, str], int] = {}
        self.formats: dict[tuple[str, str, str], set[str]] = {}

    @property
    def excel(self) -> bool:
        return self.root == (EXCEL_NS, 'recoveryLog')

    def bump_chars(self, count: int) -> None:
        self.total_chars += count
        if self.total_chars > self.limits.max_total_chars:
            raise _Stop('RLOG-013')

    def validate_attr(self, attr: str, value: str) -> None:
        ns, local = _name(attr)
        if len(attr) > 512 or len(value) > self.limits.max_node_chars:
            raise _Stop('RLOG-013')
        self.bump_chars(len(value))
        if local.casefold() in ('href', 'src', 'base', 'path', 'target', 'system', 'public', 'schemaLocation'.casefold(), 'noNamespaceSchemaLocation'.casefold()):
            raise _Stop('RLOG-011')
        _text_parts(value)
        if self.excel and not (ns == _XML_NS and local == 'space' and value in ('default', 'preserve')) and not (not ns and local == 'summary'):
            self.partial = True

    def start(self, raw_name: str, attrs: dict) -> None:
        self.nodes += 1
        if self.nodes > self.limits.max_nodes or len(self.stack) + 1 > self.limits.max_depth or len(attrs) > self.limits.max_attributes or len(raw_name) > 512:
            raise _Stop('RLOG-013')
        name = _name(raw_name)
        if not self.stack:
            self.root = name
        else:
            self.stack[-1]['children'] += 1
        for attr, value in attrs.items():
            self.validate_attr(attr, value)
        self.stack.append({'name': name, 'text': [], 'chars': 0, 'children': 0})
        if self.excel:
            locals_ = [x['name'][1] for x in self.stack]
            valid_ns = all(x['name'][0] == EXCEL_NS for x in self.stack)
            if len(locals_) == 1:
                return
            valid = (len(locals_) == 2 and locals_[1] in ('logFileName', 'summary', 'additionalInfo', *_CONTAINER))
            if len(locals_) == 3:
                valid = (locals_[1] == 'additionalInfo' and locals_[2] == 'info') or (locals_[1] in _CONTAINER and locals_[2] == _CONTAINER[locals_[1]][0])
                if locals_[1] in _CONTAINER and self.stack[1]['name'][0] == EXCEL_NS:
                    self.records += 1
                    if self.records > self.limits.max_records:
                        raise _Stop('RLOG-013')
                    if not valid_ns or locals_[2] != _CONTAINER[locals_[1]][0]:
                        self.unknown_entries += 1
            if not valid_ns or not valid:
                self.partial = True

    def char(self, text: str) -> None:
        self.bump_chars(len(text))
        if self.stack:
            frame = self.stack[-1]
            frame['chars'] += len(text)
            if frame['chars'] > self.limits.max_node_chars:
                raise _Stop('RLOG-013')
            frame['text'].append(text)
        elif text.strip():
            raise _Stop('RLOG-010')

    def end(self, raw_name: str) -> None:
        frame = self.stack.pop()
        name = frame['name']
        text = ''.join(frame['text']).strip()
        locals_ = [x['name'][1] for x in self.stack] + [name[1]]
        valid_ns = name[0] == EXCEL_NS and all(x['name'][0] == EXCEL_NS for x in self.stack)
        metadata_name = 'logFileName' if valid_ns and locals_ == ['recoveryLog', 'logFileName'] else ''
        parts = _text_parts(text, metadata_name=metadata_name)
        if not self.excel:
            return
        if (valid_ns and len(locals_) == 3 and locals_[1] in _CONTAINER
                and locals_[2] == _CONTAINER[locals_[1]][0]):
            # Nested/mixed content is not a trusted repair entry.
            if frame['children']:
                # Recovery entries are leaves in this subset. Reject mixed
                # content rather than joining potentially split private markers.
                raise _Stop('RLOG-011')
            if not text:
                self.unknown_entries += 1
                self.partial = True
                return
            original_category = _CONTAINER[locals_[1]][1]
            answer = _record_component(text, parts, original_category)
            if answer is None:
                self.partial = True
                self.unknown_entries += 1
                return
            component, category = answer
            if component == 'unknown' or len(parts) != 1:
                self.partial = True
            kind, fmt = parts[0] if len(parts) == 1 else ('unknown', 'unknown')
            self.categories[category] += 1
            self.components[component] = self.components.get(component, 0) + 1
            self.parts[kind] = self.parts.get(kind, 0) + 1
            key = category, component, kind
            self.groups[key] = self.groups.get(key, 0) + 1
            self.formats.setdefault(key, set()).add(fmt)
        elif valid_ns and len(locals_) == 2 and name[1] in ('logFileName', 'summary'):
            if frame['children']:
                raise _Stop('RLOG-011')
        elif valid_ns and locals_ == ['recoveryLog', 'additionalInfo', 'info'] and frame['children']:
            raise _Stop('RLOG-011')
        elif text and (len(locals_) == 1 or name[1] in _CONTAINER or name[1] == 'additionalInfo'):
            self.partial = True

    def namespace(self, prefix: str | None, uri: str | None) -> None:
        # Namespace URI is an identifier, not a URL to retrieve. Only its size
        # matters here; a foreign namespace never qualifies as an Excel entry.
        if len(prefix or '') > 128 or len(uri or '') > 512:
            raise _Stop('RLOG-013')
        self.bump_chars(len(prefix or '') + len(uri or ''))
        if uri and uri not in (EXCEL_NS, _XML_NS):
            # A foreign namespace URL itself may embed a secret. Never report it.
            # An unknown root remains unrecognized; suspicious credential/path
            # attributes or text still face normal privacy/structure checks.
            protected_uri = unicodedata.normalize('NFKC', uri)
            if (re.search(r'[?#@]|/(?:users|home|documents)/|^(?:file|smb|ftp|mailto):|\\|\.\./', protected_uri, re.I)
                    or any(unicodedata.category(c) in ('Cf', 'Cc') for c in protected_uri)):
                raise _Stop('RLOG-012')

    def xml_decl(self, version: str, encoding: str | None, standalone: int) -> None:
        if version != '1.0' or (encoding and encoding.upper().replace('_', '-') not in ('UTF-8', 'UTF8', 'UTF-16', 'UTF16', 'UTF-16LE', 'UTF-16BE')):
            raise _Stop('RLOG-016')

    def comment(self, text: str) -> None:
        self.bump_chars(len(text))
        if len(text) > self.limits.max_node_chars:
            raise _Stop('RLOG-013')
        _text_parts(text)
        # Comments are unnecessary for a synthetic recovery log and may hide
        # arbitrary content; nonempty comments are not interpreted as evidence.
        if text.strip():
            raise _Stop('RLOG-011')

    def forbidden(self, *unused):
        raise _Stop('RLOG-011')

    def parse(self, raw: bytes) -> None:
        p = expat.ParserCreate(namespace_separator='|')
        p.StartElementHandler = self.start
        p.EndElementHandler = self.end
        p.CharacterDataHandler = self.char
        p.StartNamespaceDeclHandler = self.namespace
        p.XmlDeclHandler = self.xml_decl
        p.CommentHandler = self.comment
        p.StartDoctypeDeclHandler = self.forbidden
        p.EntityDeclHandler = self.forbidden
        p.UnparsedEntityDeclHandler = self.forbidden
        p.ExternalEntityRefHandler = self.forbidden
        p.SkippedEntityHandler = self.forbidden
        p.NotationDeclHandler = self.forbidden
        p.ProcessingInstructionHandler = self.forbidden
        p.SetParamEntityParsing(expat.XML_PARAM_ENTITY_PARSING_NEVER)
        # Explicit chunks; never build an unbounded XML tree or open external paths.
        for offset in range(0, len(raw), 8192):
            p.Parse(raw[offset:offset + 8192], False)
        p.Parse(b'', True)

    def complete(self, size: int) -> dict:
        if not self.excel:
            return _result('unrecognized', self.limits, size_bytes=size,
                           findings=[_issue('RLOG-015')], reason_code='RLOG-015')
        if not self.groups:
            return _result('unknown', self.limits, app='excel', size_bytes=size,
                           counted=True, categories=self.categories, components=self.components,
                           parts=self.parts, unknown_entries=self.unknown_entries,
                           findings=[_issue('RLOG-009')], reason_code='RLOG-009')
        findings = []
        for key, count in sorted(self.groups.items()):
            category, component, kind = key
            code, severity, message = _CATEGORIES[category]
            if component in _SENSITIVE_COMPONENTS and category.startswith('repaired'):
                severity = 'high'  # impact could include business data/logic
            recommendation = _COMPONENT_ADVICE.get(component, 'Đối chiếu cấu trúc và nội dung liên quan trên bản sao; giữ nhật ký gốc cục bộ.')
            findings.append(_finding(code, severity, message, recommendation,
                {'category': category, 'component': component, 'part_kind': kind,
                 'part_formats': sorted(self.formats[key]), 'entry_count': count,
                 'rule_ref': _RULE_REF, 'native_validation': 'NOT_RUN'}))
        if self.partial:
            findings.append(_issue('RLOG-008'))
        return _result('partial' if self.partial else 'detected', self.limits, app='excel',
                       size_bytes=size, counted=True, categories=self.categories,
                       components=self.components, parts=self.parts,
                       unknown_entries=self.unknown_entries, findings=findings,
                       reason_code='RLOG-008' if self.partial else None)


def analyze_repair_log(data: bytes | str, limits: RepairLogLimits | None = None) -> dict:
    """Classify a bounded synthetic/redacted log, not Office or workbook contents.

    detected = recognised evidence records; partial = some known/unknown mixed;
    unknown = empty/malformed/no actionable records; blocked = unsafe/private/
    protected/limit/encoding; unrecognized = other format. None is a repair pass.
    External or personal data markers cause complete refusal, not partial counts.
    """
    if limits is not None and not isinstance(limits, RepairLogLimits):
        return _result('blocked', RepairLogLimits(), findings=[_issue('RLOG-016')], reason_code='RLOG-016')
    limits = limits or RepairLogLimits()
    reader = _Reader(limits)
    size = None
    try:
        if isinstance(data, str):
            if len(data) > limits.max_bytes:
                raise _Stop('RLOG-013')
            try:
                raw = data.encode('utf-8', errors='strict')
            except UnicodeError:
                raise _Stop('RLOG-016') from None
        elif isinstance(data, bytes):
            raw = data
        else:
            raise _Stop('RLOG-016')
        size = len(raw)
        if size > limits.max_bytes:
            raise _Stop('RLOG-013')
        if not raw.strip():
            raise _Stop('RLOG-010')
        # Supplied ZIP/OLE/binary is not a log. Do not decompress, open or guess
        # whether it is an encrypted Office package.
        if raw.startswith((b'PK\x03\x04', b'PK\x05\x06', b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1', b'\x1f\x8b')):
            return _result('unrecognized', limits, size_bytes=size,
                           findings=[_issue('RLOG-015')], reason_code='RLOG-015')
        starter = raw.lstrip(b' \t\r\n')
        utf16 = starter.startswith((b'\xff\xfe', b'\xfe\xff', b'<\x00', b'\x00<'))
        if not (starter.startswith((b'<', b'\xef\xbb\xbf')) or utf16):
            # Plain text is unsupported; still apply privacy/protection guard.
            try:
                decoded = raw.decode('utf-8', errors='strict')
                if len(decoded) > limits.max_node_chars or len(decoded) > limits.max_total_chars:
                    raise _Stop('RLOG-013')
                _text_parts(decoded)
            except UnicodeError:
                raise _Stop('RLOG-016') from None
            return _result('unrecognized', limits, size_bytes=size,
                           findings=[_issue('RLOG-015')], reason_code='RLOG-015')
        reader.parse(raw)
        return reader.complete(size)
    except _Stop as stop:
        status = 'unknown' if stop.code == 'RLOG-010' else 'blocked'
        return _result(status, limits, app='excel' if reader.excel else 'unknown', size_bytes=size,
                       findings=[_issue(stop.code)], reason_code=stop.code)
    except expat.ExpatError as exc:
        # The numeric error code is safe; never return the exception's string.
        entity_codes = {expat.errors.codes[getattr(expat.errors, name)] for name in
                        ('XML_ERROR_UNDEFINED_ENTITY', 'XML_ERROR_RECURSIVE_ENTITY_REF',
                         'XML_ERROR_EXTERNAL_ENTITY_HANDLING', 'XML_ERROR_PARAM_ENTITY_REF')
                        if hasattr(expat.errors, name)}
        if exc.code in entity_codes:
            return _result('blocked', limits, app='excel' if reader.excel else 'unknown', size_bytes=size,
                           findings=[_issue('RLOG-011')], reason_code='RLOG-011')
        return _result('unknown', limits, app='excel' if reader.excel else 'unknown', size_bytes=size,
                       findings=[_issue('RLOG-010')], reason_code='RLOG-010')
    except (UnicodeError, ValueError, LookupError):
        return _result('unknown', limits, app='excel' if reader.excel else 'unknown', size_bytes=size,
                       findings=[_issue('RLOG-010')], reason_code='RLOG-010')
