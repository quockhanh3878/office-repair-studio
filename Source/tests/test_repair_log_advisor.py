"""Synthetic-only recovery log advisor tests; no Office/workbook/file reads."""
from __future__ import annotations

import json
import unittest
from unittest import mock

from repair_log_advisor import EXCEL_NS, RepairLogLimits, analyze_repair_log


def xml(*contents: str, namespace: str = EXCEL_NS) -> bytes:
    ns = f' xmlns="{namespace}"' if namespace else ''
    return ('<?xml version="1.0" encoding="UTF-8"?>'
            f'<recoveryLog{ns}>' + ''.join(contents) + '</recoveryLog>').encode()


def container(group: str, item: str, *entries: str) -> str:
    return f'<{group} summary="Synthetic repair list">' + ''.join(f'<{item}>{x}</{item}>' for x in entries) + f'</{group}>'


class AdvisorTests(unittest.TestCase):
    def assert_safe(self, result, forbidden=()):
        self.assertEqual(result['native_validation'], 'NOT_RUN')
        self.assertFalse(result['auto_repair'])
        self.assertEqual(result['modified_files'], 0)
        rendered = json.dumps(result, ensure_ascii=False, allow_nan=False)
        for value in forbidden:
            self.assertNotIn(value, rendered)
        return rendered

    def test_known_removed_record_formula_and_component_counts(self):
        data = xml('<logFileName>error001234_01.xml</logFileName>',
                   '<summary>Errors were detected in file \'fixture.xlsx\'</summary>',
                   container('removedRecords','removedRecord',
                             'Removed Records: Formula from /xl/worksheets/sheet123.xml part',
                             'Removed Records: Formula from /xl/worksheets/sheet456.xml part'))
        result = analyze_repair_log(data)
        self.assertEqual(result['app'],'excel')
        self.assertEqual(result['status'],'detected',result)
        self.assertEqual(result['categories']['removed_record'],2)
        self.assertEqual(result['components'],{'formula':2})
        self.assertEqual(result['part_kinds'],{'worksheet':2})
        self.assertEqual(result['findings'][0]['code'],'RLOG-001')
        self.assertEqual(result['findings'][0]['evidence']['entry_count'],2)
        self.assert_safe(result,('/xl/worksheets','sheet123','sheet456','error001234','fixture.xlsx', 'Errors were detected'))

    def test_all_action_categories_and_replaced_part_from_removed_container(self):
        data = xml(container('removedRecords','removedRecord','Removed Records: Cell information from /xl/worksheets/sheet1.bin part'),
                   container('repairedRecords','repairedRecord','Repaired Records: Format from /xl/styles.xml part'),
                   container('removedFeatures','removedFeature','Removed Feature: Hyperlinks from /xl/worksheets/sheet2.xml part'),
                   container('repairedFeatures','repairedFeature','Repaired Feature: Data Validation from /xl/worksheets/sheet3.xml part'),
                   container('removedParts','removedPart','Removed Part: /xl/charts/chart1.xml part','Replaced Part: /xl/worksheets/sheet4.bin part'),
                   container('repairedParts','repairedPart','Repaired Part: /xl/styles.xml part'))
        result=analyze_repair_log(data)
        self.assertEqual(result['status'],'detected',result)
        self.assertEqual(sum(result['categories'].values()),7)
        self.assertTrue(all(v==1 for v in result['categories'].values()))
        self.assertEqual({x['code'] for x in result['findings']},{f'RLOG-00{i}' for i in range(1,8)})
        self.assert_safe(result,('/xl/','sheet4.bin','chart1.xml','Removed Feature:'))

    def test_reported_repaired_formula_high_impact_not_repair_pass(self):
        r=analyze_repair_log(xml(container('repairedRecords','repairedRecord','Repaired Records: Formula from /xl/calcChain.bin part')))
        self.assertEqual(r['status'],'detected')
        self.assertEqual(r['findings'][0]['severity'],'high')
        self.assertEqual(r['findings'][0]['evidence']['part_formats'],['bin'])
        self.assert_safe(r,('/xl/calcChain.bin',))

    def test_replaced_part_container_synthetic_extension(self):
        r=analyze_repair_log(xml(container('replacedParts','replacedPart','Replaced Part: /xl/workbook.xml part')))
        self.assertEqual(r['categories']['replaced_part'],1)
        self.assertEqual(r['status'],'detected')
        self.assertEqual(r['findings'][0]['evidence']['part_kind'],'workbook')

    def test_localized_text_structural_category_partial_component_unknown(self):
        r=analyze_repair_log(xml(container('repairedRecords','repairedRecord','Bản ghi đã sửa: Bảng từ /xl/tables/table1.xml part')))
        self.assertEqual(r['status'],'partial',r)
        self.assertEqual(r['categories']['repaired_record'],1)
        self.assertEqual(r['components'],{'unknown':1})
        self.assertEqual(r['part_kinds'],{'table':1})
        self.assert_safe(r,('Bản ghi đã sửa: Bảng','table1.xml'))

    def test_missing_internal_reference_partial(self):
        r=analyze_repair_log(xml(container('removedParts','removedPart','Removed Part: Drawing shape.')))
        self.assertEqual(r['status'],'partial')
        self.assertEqual(r['categories']['removed_part'],1)
        self.assertEqual(r['components'],{'drawing':1})
        self.assertEqual(r['part_kinds'],{'unknown':1})

    def test_conflicting_explicit_prefix_not_counted(self):
        r=analyze_repair_log(xml(container('removedRecords','removedRecord',
                                        'Repaired Records: Formula from /xl/worksheets/sheet1.xml part',
                                        'Removed Records: Formula from /xl/worksheets/sheet2.xml part')))
        self.assertEqual(r['status'],'partial')
        self.assertEqual(r['categories']['removed_record'],1)
        self.assertEqual(r['categories']['repaired_record'],0)
        self.assertEqual(r['unknown_entries'],1)

    def test_wrong_nested_tag_and_foreign_namespace_no_false_detection(self):
        r=analyze_repair_log(xml('<removedRecords><repairedRecord>Removed Records: Formula from /xl/worksheets/sheet1.xml part</repairedRecord></removedRecords>',
                               '<removedRecords><x:removedRecord xmlns:x="urn:synthetic:other">Removed Records: Formula from /xl/worksheets/sheet1.xml part</x:removedRecord></removedRecords>'))
        self.assertEqual(r['status'],'unknown')
        self.assertEqual(sum(r['categories'].values()),0)
        self.assertEqual(r['unknown_entries'],2)

    def test_recognized_empty_log_unknown_not_clean(self):
        r=analyze_repair_log(xml('<summary>Workbook validation reported.</summary>'))
        self.assertEqual(r['status'],'unknown')
        self.assertEqual(r['reason_code'],'RLOG-009')
        self.assertTrue(r['counts_available'])
        self.assertEqual(sum(r['categories'].values()),0)

    def test_empty_entry_unknown_count(self):
        r=analyze_repair_log(xml(container('removedRecords','removedRecord','  ')))
        self.assertEqual(r['status'],'unknown')
        self.assertEqual(r['unknown_entries'],1)

    def test_word_ppt_and_namespace_less_are_unrecognized(self):
        for data in (xml(namespace='http://schemas.openxmlformats.org/wordprocessingml/2006/main'),
                     xml(namespace='http://schemas.openxmlformats.org/presentationml/2006/main'),
                     xml(namespace=''), b'<repairLog/>', b'Synthetic unsupported plain text'):
            with self.subTest(data=data[:30]):
                r=analyze_repair_log(data)
                self.assertEqual(r['status'],'unrecognized',r)
                self.assertEqual(r['reason_code'],'RLOG-015')
                self.assertIsNone(r['categories'])
                self.assert_safe(r)

    def test_binary_not_opened_or_claimed_encrypted(self):
        for data in (b'PK\x03\x04synthetic',b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1synthetic'):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'unrecognized')
            self.assertIsNone(r['categories'])

    def test_truncated_after_valid_record_discards_partial_results(self):
        good=xml(container('removedRecords','removedRecord','Removed Records: Formula from /xl/worksheets/sheet1.xml part'))
        r=analyze_repair_log(good[:-10])
        self.assertEqual(r['status'],'unknown')
        self.assertEqual(r['reason_code'],'RLOG-010')
        self.assertIsNone(r['categories'])
        self.assertFalse(r['counts_available'])
        self.assertEqual([x['code'] for x in r['findings']],['RLOG-010'])

    def test_malformed_and_empty(self):
        for data in (b'',b'<recoveryLog>',b'<recoveryLog><x></recoveryLog>',b'<a/><b/>'):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'unknown')
            self.assertEqual(r['reason_code'],'RLOG-010')
            self.assertIsNone(r['categories'])

    def test_xxe_doctype_entity_including_utf16_blocked(self):
        evil=f'<!DOCTYPE recoveryLog [<!ENTITY xxe SYSTEM "file:///synthetic-do-not-open">]><recoveryLog xmlns="{EXCEL_NS}"><summary>&xxe;</summary></recoveryLog>'
        for data in (evil.encode(),evil.encode('utf-16')):
            with mock.patch('builtins.open', side_effect=AssertionError('must not open files')):
                r=analyze_repair_log(data)
            self.assertEqual(r['status'],'blocked',r)
            self.assertEqual(r['reason_code'],'RLOG-011')
            self.assert_safe(r,('synthetic-do-not-open',))

    def test_entity_expansion_and_undefined_entity_blocked(self):
        for data in (f'<!DOCTYPE recoveryLog [<!ENTITY sample "synthetic">]><recoveryLog xmlns="{EXCEL_NS}"><summary>&sample;</summary></recoveryLog>'.encode(),
                     xml('<summary>&unknownEntity;</summary>')):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'blocked')
            self.assertEqual(r['reason_code'],'RLOG-011')
            self.assertIsNone(r['categories'])

    def test_external_processing_instruction_xinclude_and_base_rejected(self):
        for data in (b'<?xml-stylesheet href="file:///synthetic-external"?><recoveryLog/>',
                     xml('<additionalInfo><xi:include xmlns:xi="http://www.w3.org/2001/XInclude" href="file:///synthetic-external"/></additionalInfo>'),
                     xml('<summary xml:base="file:///synthetic-external">Synthetic</summary>')):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'blocked')
            self.assertEqual(r['reason_code'],'RLOG-011')
            self.assert_safe(r,('synthetic-external',))

    def test_pii_paths_emails_identifiers_and_other_package_paths_blocked(self):
        for value in (r'C:\Users\SyntheticSecret\private.xlsx',r'\\fixture-server\private\file.xlsx',
                      '/home/synthetic-private/document.xlsx','https://fixture.invalid/private.xlsx',
                      'synthetic-private@example.invalid','12345678901234567890123',
                      'Password=synthetic-secret','+84 999 999 999','/xl/worksheets/../../private.xml',
                      '/xl/worksheets/synthetic-private.xml','../private.xml','%2e%2e%2fprivate.xml',
                      'file:///private.xml'):
            r=analyze_repair_log(xml('<summary>'+value+'</summary>'))
            self.assertEqual(r['status'],'blocked',(value,r))
            self.assertEqual(r['reason_code'],'RLOG-012',(value,r))
            self.assertIsNone(r['categories'])
            self.assert_safe(r,(value,))

    def test_raw_log_filename_refused_and_no_path_echo(self):
        r=analyze_repair_log(xml('<logFileName>Private Person workbook.xml</logFileName>'))
        self.assertEqual(r['reason_code'],'RLOG-012')
        self.assert_safe(r,('Private Person',))

    def test_metadata_path_rejected_even_after_valid_record(self):
        r=analyze_repair_log(xml(container('removedRecords','removedRecord','Removed Records: Formula from /xl/worksheets/sheet1.xml part'),'<summary>/Users/synthetic-secret/private.xlsx</summary>'))
        self.assertEqual(r['status'],'blocked')
        self.assertIsNone(r['categories'])
        self.assertEqual([x['code'] for x in r['findings']],['RLOG-012'])
        self.assert_safe(r,('synthetic-secret','sheet1.xml'))

    def test_privacy_after_xml_character_reference_decoding(self):
        r=analyze_repair_log(xml('<summary>fixture&#64;example.invalid</summary>'))
        self.assertEqual(r['reason_code'],'RLOG-012')
        self.assert_safe(r,('fixture@example.invalid',))

    def test_disguised_path_and_invisible_controls_refused(self):
        for text in ('Ｃ：／Users／synthetic-private.xlsx', 'fixture\u200b@example.invalid', 'file：／／／private.xml'):
            r=analyze_repair_log(xml('<summary>'+text+'</summary>'))
            self.assertEqual(r['reason_code'],'RLOG-012',r)
            self.assertIsNone(r['categories'])
            self.assert_safe(r,(text,))

    def test_foreign_file_namespace_not_followed(self):
        r=analyze_repair_log(b'<x:root xmlns:x="file:///synthetic-private"/>')
        self.assertEqual(r['reason_code'],'RLOG-012')
        self.assertIsNone(r['categories'])
        self.assert_safe(r,('synthetic-private',))

    def test_safe_xml_escaped_text_and_utf16(self):
        text=f'<?xml version="1.0" encoding="UTF-16"?><recoveryLog xmlns="{EXCEL_NS}"><summary>Fixture &amp; test</summary>{container("repairedRecords","repairedRecord","Repaired Records: Format from /xl/styles.xml part")}</recoveryLog>'
        r=analyze_repair_log(text.encode('utf-16'))
        self.assertEqual(r['status'],'detected',r)
        self.assertEqual(r['categories']['repaired_record'],1)
        self.assert_safe(r,('Fixture & test',))

    def test_protection_hint_not_bypassed(self):
        for data in (xml('<summary>Password protected workbook.</summary>'), b'Encrypted log'):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'blocked')
            self.assertEqual(r['reason_code'],'RLOG-014')
            self.assertIsNone(r['categories'])
            self.assert_safe(r)

    def test_max_bytes_and_invalid_input_encoding(self):
        r=analyze_repair_log(xml('<summary>synthetic</summary>'),RepairLogLimits(max_bytes=10))
        self.assertEqual(r['reason_code'],'RLOG-013')
        self.assertIsNone(r['categories'])
        self.assertEqual(analyze_repair_log(123)['reason_code'],'RLOG-016')
        self.assertEqual(analyze_repair_log(xml(),limits={})['reason_code'],'RLOG-016')
        self.assertEqual(analyze_repair_log('\ud800')['reason_code'],'RLOG-016')
        with self.assertRaises(ValueError): RepairLogLimits(max_bytes=99999999)
        with self.assertRaises(ValueError): RepairLogLimits(max_nodes=True)

    def test_max_nodes_depth_attributes_text_and_record_count(self):
        records=container('removedRecords','removedRecord',*['Removed Records: Formula from /xl/worksheets/sheet1.xml part']*3)
        for data, limits in ((xml('<a/><b/><c/>'),RepairLogLimits(max_nodes=3)),
                             (xml('<a><b><c/></b></a>'),RepairLogLimits(max_depth=3)),
                             (xml('<summary a="x" b="y">text</summary>'),RepairLogLimits(max_attributes=1)),
                             (xml('<summary>'+'a'*25+'</summary>'),RepairLogLimits(max_node_chars=20)),
                             (xml('<summary>'+'a'*100+'</summary>'),RepairLogLimits(max_total_chars=90)),
                             (xml(records),RepairLogLimits(max_records=2))):
            r=analyze_repair_log(data,limits)
            self.assertEqual(r['status'],'blocked',r)
            self.assertEqual(r['reason_code'],'RLOG-013',r)
            self.assertIsNone(r['categories'])

    def test_nonempty_comment_and_mixed_entry_rejected(self):
        for data in (xml('<!--synthetic arbitrary note-->'),
                     xml('<removedRecords><removedRecord>Removed Records: <b>Formula</b> from /xl/worksheets/sheet1.xml part</removedRecord></removedRecords>')):
            r=analyze_repair_log(data)
            self.assertEqual(r['status'],'blocked')
            self.assertEqual(r['reason_code'],'RLOG-011')
            self.assertIsNone(r['categories'])

    def test_pure_parser_never_opens_referenced_path(self):
        data=xml(container('removedRecords','removedRecord','Removed Records: Formula from /xl/worksheets/sheet1.xml part'))
        with mock.patch('builtins.open',side_effect=AssertionError('no file reads')):
            r=analyze_repair_log(data)
            path_input=analyze_repair_log('/synthetic/private.xlsx')
        self.assertEqual(r['status'],'detected')
        self.assertEqual(path_input['status'],'blocked')
        self.assertEqual(path_input['reason_code'],'RLOG-012')

    def test_deterministic_json_and_sanitized_findings_shape(self):
        data=xml(container('removedRecords','removedRecord','Removed Records: Formula from /xl/worksheets/sheet1.xml part'))
        a=analyze_repair_log(data); b=analyze_repair_log(data)
        self.assertEqual(a,b)
        self.assertEqual(set(a['findings'][0]),{'code','severity','message','recommendation','evidence'})
        self.assert_safe(a,('sheet1.xml','/xl/'))


if __name__ == '__main__':
    unittest.main()
