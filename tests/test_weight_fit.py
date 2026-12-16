"""Exact local fitting for already selected monetary series."""

from decimal import Decimal, localcontext
from random import Random
from time import perf_counter
import unittest
from unittest.mock import patch

from core.weight_fit import ambiguous_weights, fit_weights, has_alternative


def amounts(*values):
    return tuple(map(Decimal, values))


class WeightFitTests(unittest.TestCase):
    def test_independent_weights_preserve_order_and_skip_singular_periods(self):
        x = amounts(100, 200, 300, 400)
        z = amounts(200, 400, 100, 300)
        y = amounts(125, 250, 125, 250)
        self.assertEqual(fit_weights((x, z), y), amounts('0.25', '0.5'))
        self.assertEqual(fit_weights((z, x), y), amounts('0.5', '0.25'))

    def test_single_column_zero_period_signed_amounts_and_upper_boundary(self):
        x = amounts(0, '-2.50', '3.2500', '4.75')
        self.assertEqual(fit_weights((x,), amounts(0, '-1.00', '1.30', '1.90')), amounts('0.4'))
        year = tuple(map(Decimal, range(12)))
        self.assertEqual(fit_weights((year,), year), (Decimal(1),))

    def test_exact_six_places_independent_of_decimal_context(self):
        x = amounts(10000, 20000, 30000, 40000)
        z = amounts(30000, 10000, 20000, 50000)
        with localcontext() as context:
            context.prec = 3
            weights = fit_weights((x, z), amounts('3703.69', '1234.58', '2469.15', '6172.84'))
        self.assertEqual(weights, amounts('0.000001', '0.123456'))
        self.assertTrue(all(isinstance(weight, Decimal) for weight in weights))

    def test_nearly_proportional_columns_with_exact_cent_totals(self):
        x = amounts(900000000000, 900000000001, 900000000002, 900000000003)
        z = amounts('900000000000.02', '900000000001.02', '900000000002.02', '900000000003.02')
        y = amounts('900000000000.01', '900000000001.01', '900000000002.01', '900000000003.01')
        self.assertEqual(fit_weights((x, z), y), amounts('0.5', '0.5'))

    def test_rank_deficient_even_if_only_after_holding_out_one_period(self):
        x = amounts(10, 20, 30, 40)
        self.assertIsNone(fit_weights((x, amounts(20, 40, 60, 80)), amounts(15, 30, 45, 60)))
        self.assertIsNone(fit_weights((x, amounts(20, 40, 60, 90)), amounts(15, 30, 45, 65)))
        self.assertIsNone(fit_weights((amounts(0, 0, 1, 0),), amounts(0, 0, 1, 0)))

    def test_constant_series_are_insufficient(self):
        x = amounts(1, 2, 3, 4)
        flat = amounts(5, 5, 5, 5)
        self.assertIsNone(fit_weights((flat,), flat))
        self.assertIsNone(fit_weights((x, flat), amounts(6, 7, 8, 9)))
        self.assertIsNone(fit_weights((x, x[::-1]), flat))

    def test_each_weight_must_be_positive_at_most_one_and_exact(self):
        x = amounts(100000, 200000, 300000, 400000)
        z = amounts(10, 20, 40, 80)
        for factor in ('0', '-0.1', '1.000001', '0.0000001'):
            with self.subTest(factor=factor):
                y = tuple(a * Decimal(factor) + b for a, b in zip(x, z))
                self.assertIsNone(fit_weights((x, z), y))
        self.assertIsNone(fit_weights((amounts(3, 6, 9, 12),), amounts(1, 2, 3, 4)))

    def test_no_cent_tolerance_or_rounding_only_solutions(self):
        x = amounts(1, 2, 3, 4)
        z = amounts(2, 4, 8, 16)
        for i in range(4):
            y = list(amounts(2, 4, 7, 12))
            y[i] += Decimal('0.01')
            self.assertIsNone(fit_weights((x, z), tuple(y)))
        self.assertIsNone(fit_weights((x,), amounts('0.33', '0.67', '1.00', '1.33')))

    def test_malformed_or_out_of_range_inputs_are_rejected(self):
        x = amounts(1, 2, 3, 4)
        long = tuple(map(Decimal, range(13)))
        for columns, targets in (((), x), ((x, x, x), x), ((x[:-1],), x), ((x[:-1],), x[:-1]),
                                 ((long,), long), (None, x), ((None,), x), ((x,), None)):
            with self.subTest(columns=columns, targets=targets):
                self.assertIsNone(fit_weights(columns, targets))
        for bad in (None, True, 1, 1.0, '1', Decimal('NaN'), Decimal('sNaN'), Decimal('Infinity'),
                    Decimal('1.001'), Decimal('1000000000000.01')):
            with self.subTest(bad=bad):
                dirty = (bad,) + x[1:]
                self.assertIsNone(fit_weights((dirty,), x))
                self.assertIsNone(fit_weights((x,), dirty))
                self.assertIsNone(fit_weights((dirty,), dirty))


class FormulaAmbiguityTests(unittest.TestCase):
    def test_single_source_can_be_replaced_by_one_or_two_other_sources(self):
        y = amounts(125, 250, 125, 250)
        columns = {'base': amounts(250, 500, 250, 500)}
        selected = {'base': Decimal('0.5')}
        self.assertFalse(ambiguous_weights(columns, y, selected))
        self.assertTrue(ambiguous_weights(dict(columns, direct=y), y, selected))
        columns.update(x=amounts(100, 200, 300, 400), z=amounts(200, 400, 100, 300))
        self.assertTrue(ambiguous_weights(columns, y, selected))

    def test_exact_explicit_pair_with_and_without_alternative(self):
        y = amounts(125, 250, 125, 250)
        columns = {'x': amounts(100, 200, 300, 400), 'z': amounts(200, 400, 100, 300)}
        selected = {'z': Decimal('0.5'), 'x': Decimal('0.25')}
        self.assertFalse(ambiguous_weights(columns, y, selected))
        self.assertTrue(ambiguous_weights(dict(columns, direct=y), y, selected))

    def test_dependent_explicit_sources_need_no_estimation(self):
        columns = {'x': amounts(1, 2, 3, 4), 'z': amounts(2, 4, 6, 8)}
        selected = {'x': Decimal(1), 'z': Decimal(1)}
        y = amounts(3, 6, 9, 12)
        self.assertFalse(ambiguous_weights(columns, y, selected))
        self.assertTrue(ambiguous_weights(dict(columns, direct=y), y, selected))

    def test_invalid_explicit_inputs_fail_closed_before_hash_or_comparison(self):
        y = amounts(1, 2, 3, 4)
        self.assertTrue(ambiguous_weights({'x': y}, y, {'x': Decimal('sNaN')}))
        self.assertTrue(ambiguous_weights({'x': y}, y, {'x': 1.0}))
        dirty = {'x': y, 'z': amounts(1, 2, 3, 'sNaN')}
        self.assertTrue(ambiguous_weights(dirty, y, {'x': Decimal(1)}))

    def test_rounded_signed_and_long_formulas_detect_only_unused_duplicates(self):
        x, z = amounts(1, 2, 3, 4), amounts(2, 4, 8, 16)
        cases = [
            ({'x': x}, amounts('0.33', '0.67', '1.00', '1.33'), {'x': Decimal('0.333333')}),
            ({'x': x, 'z': z}, amounts(1, 2, 5, 12), {'x': Decimal(-1), 'z': Decimal(1)}),
            ({'x': x, 'z': z, 'v': x}, amounts(4, 8, 14, 24), dict.fromkeys('xzv', Decimal(1))),
        ]
        for columns, y, selected in cases:
            with self.subTest(selected=selected):
                self.assertFalse(ambiguous_weights(columns, y, selected))
                self.assertFalse(ambiguous_weights(dict(columns, near=amounts(1, 2, 3, '4.01')), y, selected))
                self.assertTrue(ambiguous_weights(dict(columns, alias=x), y, selected))


class AlternativeTests(unittest.TestCase):
    def setUp(self):
        self.columns = {'x': amounts(100, 200, 300, 400), 'z': amounts(200, 400, 100, 300)}
        self.targets = amounts(125, 250, 125, 250)
        self.selected = {'z': Decimal('0.50'), 'x': Decimal('0.25')}

    def test_skip_only_same_sources_with_same_weights(self):
        self.assertFalse(has_alternative(self.columns, self.targets, self.selected))
        wrong = dict(self.selected, x=Decimal('0.2'))
        self.assertTrue(has_alternative(self.columns, self.targets, wrong))
        self.columns['alias'] = self.columns['x']
        self.assertTrue(has_alternative(self.columns, self.targets, self.selected))

    def test_alternative_single_must_have_an_exact_allowed_weight(self):
        self.columns['third'] = tuple(3 * y for y in self.targets)
        self.columns['negative'] = tuple(-y for y in self.targets)
        self.assertFalse(has_alternative(self.columns, self.targets, self.selected))
        self.columns['half'] = tuple(2 * y for y in self.targets)
        self.assertTrue(has_alternative(self.columns, self.targets, self.selected))

    def test_disjoint_pair_with_initial_zero_target_and_unequal_weights(self):
        columns = {'x': amounts(0, -2, 3, 5), 'z': amounts(0, -5, -2, 1)}
        targets = amounts(0, -7, 1, 6)
        selected = {'x': Decimal(1), 'z': Decimal(1)}
        columns['u'] = amounts(4, 2, 6, 8)
        self.assertFalse(has_alternative(columns, targets, selected))
        columns['v'] = amounts(-2, -29, 1, 20)
        self.assertTrue(has_alternative(columns, targets, selected))

    def test_ignore_singular_leave_one_out_and_near_matches(self):
        self.columns['a'] = amounts(10, 20, 10, 30)
        self.columns['b'] = amounts(115, 230, 115, 220)
        self.columns['near'] = amounts(125, 250, 125, '250.01')
        self.assertFalse(has_alternative(self.columns, self.targets, self.selected))

    def test_cannot_confirm_uniqueness_if_selected_fit_is_unstable_or_data_dirty(self):
        unstable = {'x': amounts(10, 20, 10, 30), 'z': amounts(115, 230, 115, 220)}
        self.assertTrue(has_alternative(unstable, self.targets, {'x': Decimal(1), 'z': Decimal(1)}))
        self.columns['dirty'] = amounts(10, 20, 10, 'NaN')
        self.assertTrue(has_alternative(self.columns, self.targets, self.selected))

    def test_fail_closed_when_candidate_budget_exhausted(self):
        # These opposite columns form only singular pairs.
        columns = {str(i): tuple((-1)**i * v for v in amounts(1, 3, 5, 7)) for i in range(100)}
        self.assertTrue(has_alternative(self.columns | columns, self.targets, self.selected))

    def test_benchmark_200_sources_12_periods(self):
        rng = Random(13)
        x = amounts(*range(1, 13))
        z = tuple(v * v for v in x)
        targets = tuple(a + b for a, b in zip(x, z))
        selected = {'x': Decimal(1), 'z': Decimal(1)}
        columns = {str(i): amounts(*(rng.randrange(100000) for _ in x)) for i in range(198)}
        columns.update(x=x, z=z)
        with patch('core.weight_fit.fit_weights', wraps=fit_weights) as replay:
            start = perf_counter()
            alternative = has_alternative(columns, targets, selected)
            elapsed = perf_counter() - start
        self.assertFalse(alternative)
        self.assertLessEqual(replay.call_count, 1)
        print(f'200 x 12 ambiguity check: {elapsed * 1000:.3f} ms, {replay.call_count} fits')
