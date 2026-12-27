import io
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'ob-reference-check/scripts'))
import refcheck as r


def cites(text):
    return r.extract_citations([dict(text=text, heading=None)])


def entry():
    return r.parse_entry("Li, J., & Chen, X. (2020). Voice and leadership. Test Journal, 10(2), 33–40. https://doi.org/10.1234/test", 1)


class Matching(unittest.TestCase):
    def test_wrong_second(self):
        for text in ['Li and Wang (2020)', 'Li et al. (2020)', 'Li (2020)']:
            cs = cites(text)
            corr = r.check_correspondence([entry()], cs)
            self.assertFalse(cs[0]['ref_ids'])
            self.assertTrue(corr['ambiguous_citations'] or corr['cited_but_missing_in_list'])

    def test_pair_ok(self):
        cs = cites('Li and Chen (2020)')
        r.check_correspondence([entry()], cs)
        self.assertEqual(cs[0]['ref_ids'], ['R1'])

    def test_missing_suffix(self):
        cs = cites('Li and Chen (2020)')
        self.assertTrue(r.check_correspondence([dict(entry(),year_suffix='a')],cs)['ambiguous_citations'])

    def test_years(self):
        self.assertEqual([c['year'] for c in cites('Smith (2020a, 2020b) and Li et al. (2021, 2022).')],
                         ['2020a','2020b','2021','2022'])

    def test_possessive(self):
        self.assertEqual(cites('We used Li et al.’s (2020) scale.')[0]['authors'], ['Li'])

    def test_see(self):
        self.assertEqual(cites('See et al. (2020) report effects.')[0]['authors'], ['See'])

    def test_order(self):
        self.assertEqual([c['year'] for c in cites('Li (2021) disagrees (Wu, 2020).')],['2021','2020'])

    def test_non_citations(self):
        self.assertEqual(cites('SPSS (Version 2020) in Study (2021) (N = 1200).'), [])

    def test_ambiguous_evidence(self):
        cs = cites('Li (2020)')
        cs[0].update(ref_ids=[],candidate_ref_ids=['R2','R3'])
        with self.assertRaises(SystemExit):
            r._validate_verdicts([entry()],{},[dict(id='C1',category='appropriateness',ref_id='R1',
                final_status='ok',evidence='Reported in the results',evidence_level='full_text',
                source_url='https://example.org/paper',source_locator='p. 2')],cs)

    def test_fake_fulltext(self):
        with self.assertRaises(SystemExit):
            r._validate_verdicts([entry()],{},[dict(id='C1',category='appropriateness',ref_id='R1',
                final_status='ok',evidence='支持',evidence_level='full_text')],cites('Li & Chen (2020)'))

    def test_empty_clearance(self):
        with self.assertRaises(SystemExit):
            r._validate_verdicts([entry()],{'R1':{'status':'unverified'}},[dict(id='R1',check='existence',final_status='ok')])

    def test_vague_check(self):
        with self.assertRaises(SystemExit):
            r._validate_checks({'entries':[entry()]},[],{'format':dict(status='completed',reviewed=1,note='已检查')})

    def test_offline_doi(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'example.txt'
            path.write_text('Test.\nReferences\n'+entry()['raw'])
            with patch.object(r.Verifier,'_get',return_value={}) as get, patch.object(sys,'argv',['check','--offline','--verify-doi','R1',str(path)]), redirect_stdout(io.StringIO()):
                r.main()
                get.assert_not_called()

    def test_doi_not_verified(self):
        with tempfile.TemporaryDirectory() as d:
            v = r.Verifier(cache_dir=d)
            with patch.object(v,'_search_openalex',return_value=dict(entry(),doi=None)), patch.object(v,'_crossref_doi_lookup',return_value=None) as lookup:
                for _ in range(2):
                    result = v.verify(entry())
                    self.assertEqual(result['doi_status'],'unverified')
                    self.assertNotEqual(result['confidence'],'high')
                    self.assertIn('doi',[m['field'] for m in result['mismatches']])
                lookup.assert_called_once()

    def test_final_counts(self):
        cs = cites('We propose a link (Li & Chen, 2020).')
        r.check_correspondence([entry()],cs)
        html = r.build_final_report(dict(paper={'path':'demo'},entries=[entry()],citations=cs),
            [dict(id='C1',ref_id='R1',category='appropriateness',final_status='ok',evidence='as reported')])
        self.assertIn('A 类待覆盖 0',html)
        self.assertNotIn('自动初筛底稿',html)
