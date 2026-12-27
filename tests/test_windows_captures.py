"""The Windows captures are what their jobs record (``capture/job.py``, ``CAPTURING.md``).

Each capture made by a job keeps the manifest beside it and the job's result header in its own
header. Writing the job again from the header's ``job_id`` gives the same manifest and the same
input files, checksum for checksum, and the capture's rows are the generator's cases in order.
"""

from __future__ import annotations

import ast
import hashlib
import json
from pathlib import Path

import pytest

from tests.captures import inputs as parse_inputs

WINDOWS = Path(__file__).parent / "captures" / "windows"
CAPTURES = sorted(WINDOWS.glob("*.tsv"))


def _header(path: Path) -> dict[str, object]:
    lines = path.read_text(encoding="utf-8").splitlines()
    start = lines.index("# header (the job's result, copied whole):") + 1
    body = []
    for line in lines[start:]:
        if not line.startswith("#   "):
            break
        body.append(line[4:])
    return json.loads("\n".join(body))


def test_there_is_a_windows_capture() -> None:
    assert [p.name for p in CAPTURES] == [
        "aggregate_family.tsv",
        "argentine_order.tsv",
        "argentine_spaces.tsv",
        "argument_counts.tsv",
        "argument_forms.tsv",
        "array_refs.tsv",
        "bahttext_family.tsv",
        "bare_names.tsv",
        "bessel_family.tsv",
        "bonds.tsv",
        "bonds_more.tsv",
        "cancellation.tsv",
        "case_equal.tsv",
        "case_maps.tsv",
        "cell_currency.tsv",
        "cell_format.tsv",
        "cell_width.tsv",
        "cf_cfvo.tsv",
        "cf_duplicate_ranges.tsv",
        "cf_duplicates.tsv",
        "cf_rule_types.tsv",
        "clean_controls.tsv",
        "clock_marks.tsv",
        "code_criteria.tsv",
        "codepage.tsv",
        "collate_chars.tsv",
        "collate_functions.tsv",
        "collate_latin.tsv",
        "collate_pairs.tsv",
        "collate_signs.tsv",
        "collate_texts.tsv",
        "collate_words.tsv",
        "colombian_spaces.tsv",
        "combin_limit.tsv",
        "compare.tsv",
        "complex_family.tsv",
        "continuous_family.tsv",
        "convert_family.tsv",
        "convert_odd.tsv",
        "convert_pairs.tsv",
        "crafted_files.tsv",
        "criteria.tsv",
        "cum_large.tsv",
        "currency_text.tsv",
        "database_family.tsv",
        "date_marks.tsv",
        "dates.tsv",
        "dates_1904.tsv",
        "dates_family.tsv",
        "distributions_family.tsv",
        "dyn_cancel.tsv",
        "dyn_groupby.tsv",
        "dyn_pivotby.tsv",
        "empty_args.tsv",
        "encodeurl.tsv",
        "engineering_family.tsv",
        "english_24_hours.tsv",
        "english_spaces.tsv",
        "english_spain_order.tsv",
        "error_pairs.tsv",
        "error_text.tsv",
        "errors_trusted.tsv",
        "errors_written.tsv",
        "euroconvert_family.tsv",
        "euroconvert_typed.tsv",
        "filter_codes.tsv",
        "filterxml_family.tsv",
        "final_sigma.tsv",
        "finance.tsv",
        "finance_family.tsv",
        "fold_functions.tsv",
        "fold_more.tsv",
        "formula_bar.tsv",
        "formula_bar_ranges.tsv",
        "formulatext_at.tsv",
        "formulatext_names.tsv",
        "function_names.tsv",
        "functions.tsv",
        "german_cells.tsv",
        "german_currency.tsv",
        "german_hour_marks.tsv",
        "german_kept_groups.tsv",
        "german_labels.tsv",
        "german_marks.tsv",
        "german_one_digit_hours.tsv",
        "german_pivot.tsv",
        "german_pivot_numbers.tsv",
        "german_text.tsv",
        "german_text_number.tsv",
        "hour_marks.tsv",
        "info_family.tsv",
        "info_types.tsv",
        "iso_dates.tsv",
        "iteration.tsv",
        "iteration_steps.tsv",
        "iterative.tsv",
        "linest_ill.tsv",
        "linest_multi.tsv",
        "linest_shift.tsv",
        "literals.tsv",
        "long_texts.tsv",
        "lookup_kinds.tsv",
        "mac_gaps.tsv",
        "math_integers.tsv",
        "math_trig.tsv",
        "matrix_family.tsv",
        "mexican_hours.tsv",
        "mexican_order.tsv",
        "mexican_pivot.tsv",
        "mexican_spaces.tsv",
        "mexican_text.tsv",
        "misc.tsv",
        "modern.tsv",
        "n_lookup.tsv",
        "note_fit.tsv",
        "number_text.tsv",
        "pivot_blank.tsv",
        "pivot_calc.tsv",
        "pivot_citem.tsv",
        "pivot_citem_build.tsv",
        "pivot_citem_dates.tsv",
        "pivot_count_totals.tsv",
        "pivot_discrete.tsv",
        "pivot_filter.tsv",
        "pivot_filter_axes.tsv",
        "pivot_gone.tsv",
        "pivot_grand_totals.tsv",
        "pivot_group_breaks.tsv",
        "pivot_group_filters.tsv",
        "pivot_group_kinds.tsv",
        "pivot_group_slicers.tsv",
        "pivot_groups.tsv",
        "pivot_keys.tsv",
        "pivot_moved.tsv",
        "pivot_new_items.tsv",
        "pivot_number_format.tsv",
        "pivot_numbers.tsv",
        "pivot_options.tsv",
        "pivot_rest.tsv",
        "pivot_same_items.tsv",
        "pivot_shapes.tsv",
        "pivot_show_all.tsv",
        "pivot_slicer.tsv",
        "pivot_unlisted.tsv",
        "pivot_values.tsv",
        "pivot_values_first.tsv",
        "pivot_whole_day.tsv",
        "precision.tsv",
        "rate_method.tsv",
        "reference_args.tsv",
        "regex_family.tsv",
        "regex_limit.tsv",
        "relative_names.tsv",
        "rounding.tsv",
        "row_heights.tsv",
        "sort_errors.tsv",
        "sort_order.tsv",
        "spanish_hours.tsv",
        "spanish_order.tsv",
        "spanish_pivot.tsv",
        "spanish_spaces.tsv",
        "spanish_text.tsv",
        "spill_blocks.tsv",
        "statistics.tsv",
        "statistics_family.tsv",
        "structure_controls.tsv",
        "structure_copy.tsv",
        "structure_edits.tsv",
        "structure_extras.tsv",
        "structure_more.tsv",
        "structure_names.tsv",
        "structure_notes.tsv",
        "structure_objects.tsv",
        "structure_paste.tsv",
        "structure_places.tsv",
        "structure_ranges.tsv",
        "structure_rows.tsv",
        "structure_rules.tsv",
        "structure_shared.tsv",
        "structure_sheet.tsv",
        "structure_sort.tsv",
        "structure_sparklines.tsv",
        "structure_spill.tsv",
        "structure_table_commands.tsv",
        "structure_table_names.tsv",
        "structure_tables.tsv",
        "structure_views.tsv",
        "structured_refs.tsv",
        "sums.tsv",
        "text_family.tsv",
        "text_forms.tsv",
        "text_number.tsv",
        "textfmt.tsv",
        "three_d.tsv",
        "three_d_snap.tsv",
        "ties_tiny.tsv",
        "typed_completion.tsv",
        "union_args.tsv",
        "union_spills.tsv",
        "unions.tsv",
        "unknown_names.tsv",
        "unqualified.tsv",
        "whole_columns.tsv",
        "workdays.tsv",
        "xirr_method.tsv",
        "xirr_nan.tsv",
        "xirr_sign_rules.tsv",
    ]


HOUR_GROUPS = ("spanish_hours", "mexican_hours", "german_one_digit_hours", "english_24_hours")
"""Captures of ``capture/pivot_numbers_probe.py``'s table grouped by hours."""


@pytest.mark.parametrize("path", CAPTURES, ids=lambda p: p.stem)
def test_the_job_beside_the_capture_is_the_one_that_ran(path: Path) -> None:
    header = _header(path)
    manifest = path.with_suffix(".job.json")
    assert hashlib.sha256(manifest.read_bytes()).hexdigest() == header["manifest_sha256"]
    assert json.loads(manifest.read_text(encoding="utf-8"))["job_id"] == header["job_id"]
    assert header["format"] == 1


TWO_PHASE = {
    "structure_edits": "its job is written by capture/structure_probe.py's own job(), from a base "
    "openpyxl builds with the time of building; the rows are checked against the probe's edits",
    "structure_objects": "as structure_edits, by capture/structure_objects_probe.py",
    "structure_more": "as structure_edits, by capture/structure_more_probe.py",
    "structure_names": "as structure_edits, by capture/structure_names_probe.py",
    "structure_places": "as structure_edits, by capture/structure_places_probe.py",
    "structure_rows": "as structure_edits, by capture/structure_rows_probe.py",
    "structure_sheet": "as structure_edits, by capture/structure_sheet_probe.py",
    "structure_copy": "as structure_edits, by capture/structure_copy_probe.py",
    "structure_notes": "as structure_edits, by capture/structure_notes_probe.py",
    "structure_ranges": "as structure_edits, by capture/structure_ranges_probe.py",
    "structure_extras": "as structure_edits, by capture/structure_extras_probe.py",
    "structure_sort": "as structure_edits, by capture/structure_sort_probe.py",
    "structure_tables": "as structure_edits, by capture/structure_tables_probe.py",
    "structure_table_commands": "by capture/structure_table_commands_probe.py's own job and read",
    "structure_table_names": "by capture/structure_table_names_probe.py's own job and read",
    "structure_views": "as structure_edits, by capture/structure_views_probe.py",
    "structure_paste": "by capture/structure_paste_probe.py's own job and read",
    "structure_rules": "as structure_paste, by capture/structure_rules_probe.py",
    "structure_shared": "by capture/structure_shared_probe.py's own job and read",
    "structure_sparklines": "as structure_paste, by capture/structure_sparklines_probe.py",
    "structure_spill": "as structure_paste, by capture/structure_spill_probe.py",
    "structure_controls": "by capture/structure_controls_probe.py's own job and read",
    "structured_refs": "by capture/structured_refs_probe.py's own job and read",
    "note_fit": "as structure_edits, by capture/note_fit_probe.py, on a base Excel saved",
    "formula_bar": "its job is written by capture/formula_bar_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the Mac capture's",
    "formula_bar_ranges": "as formula_bar",
    "typed_completion": "it has a job for each input, written by "
    "capture/typed_completion_probe.py's own job() with the time in each job's id; the rows are "
    "checked against the probe's steps and every job's manifest as sent",
    "reference_args": "its four jobs are written by capture/refusal_probe.py's own windows-jobs, "
    "from files openpyxl builds with the time of building; the rows are checked against the "
    "probe's formulas, and every job's manifest is beside it",
    "crafted_files": "its job is written by capture/crafted_probe.py's own job(), from files "
    "openpyxl builds with the time of building; the rows are checked against the probe's cases",
    "argument_counts": "its job is written by capture/formula_bar_probe.py's own job() (counts), "
    "from files openpyxl builds with the time of building; the rows are checked against the "
    "probe's files",
    "cell_format": "its job is written by capture/cell_format_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's formulas",
    "german_cells": "its job is written by capture/german_probe.py's own cells; the rows are "
    "checked in tests/test_regional.py",
    "german_pivot": "its job is written by capture/german_probe.py's own pivots; the rows are "
    "checked in tests/test_regional.py",
    "filter_codes": "its job is written by capture/filter_codes_probe.py's own job(), not by "
    "capture/job.py; the rows are checked in tests/test_filter_codes.py",
    "german_labels": "its job is written by capture/german_labels_probe.py's own job; the rows are "
    "checked in tests/test_pivot_labels_region.py",
    "german_pivot_numbers": "as pivot_numbers",
    "english_24_hours": "as pivot_numbers",
    "german_kept_groups": "as pivot_numbers",
    "german_one_digit_hours": "as pivot_numbers",
    "mexican_hours": "as pivot_numbers",
    "spanish_hours": "as pivot_numbers",
    "pivot_numbers": "its job is written by capture/pivot_numbers_probe.py's own job; the rows are "
    "checked in tests/test_pivot_numbers.py",
    "mexican_pivot": "its job is written by capture/spanish_probe.py's own pivots; the rows are "
    "checked in tests/test_regional.py",
    "spanish_pivot": "its job is written by capture/spanish_probe.py's own pivots; the rows are "
    "checked in tests/test_regional.py",
    "cell_currency": "its job is written by capture/cell_currency_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's formulas",
    "cell_width": "its job is written by capture/cell_width_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's books and formulas",
    "formulatext_names": "its job is written by capture/formulatext_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's formulas",
    "unqualified": "its job is written by capture/unqualified_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's books and cells",
    "spill_blocks": "its job is written by capture/spill_blocks_probe.py's own job(), not by "
    "capture/job.py; the input rows are checked against the probe's cases",
    "array_refs": "its job is written by capture/array_ref_probe.py's own job(), not by "
    "capture/job.py; the input rows are checked against the probe's layout",
    "pivot_citem": "its job is written by capture/pivot_citem_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_citem_build": "its job is written by capture/pivot_citem_build_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_citem_dates": "its job is written by capture/pivot_citem_dates_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_group_filters": "its job is written by capture/pivot_group_filters_probe.py's own "
    "job(), not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_group_slicers": "its job is written by capture/pivot_group_slicers_probe.py's own "
    "job(), not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_unlisted": "its job is written by capture/pivot_unlisted_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_group_breaks": "its job is written by capture/pivot_group_breaks_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_new_items": "its job is written by capture/pivot_new_items_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_count_totals": "its job is written by capture/pivot_count_totals_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_shapes": "its job is written by capture/pivot_shapes_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_moved": "its job is written by capture/pivot_moved_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_gone": "its job is written by capture/pivot_gone_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_values_first": "its job is written by capture/pivot_values_first_probe.py's own "
    "job(), not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_group_kinds": "its job is written by capture/pivot_group_kinds_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_rest": "its job is written by capture/pivot_rest_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_number_format": "its job is written by capture/pivot_number_format_probe.py's own "
    "job(), not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_calc": "its job is written by capture/pivot_calc_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_discrete": "its job is written by capture/pivot_discrete_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_groups": "its job is written by capture/pivot_groups_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_slicer": "its job is written by capture/pivot_slicer_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_filter": "its job is written by capture/pivot_filter_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_keys": "its job is written by capture/pivot_keys_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_show_all": "its job is written by capture/pivot_show_all_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_filter_axes": "its job is written by capture/pivot_filter_axes_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_whole_day": "its job is written by capture/pivot_whole_day_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "pivot_grand_totals": "its job is written by capture/pivot_grand_totals_probe.py's own job(), "
    "not by capture/job.py; the rows are checked against the probe's cases",
    "pivot_options": "its job is written by capture/pivot_options_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cases",
    "sort_order": "its job is written by capture/sort_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's cells",
    "precision": "its job is written by capture/precision_probe.py's own job(), not by "
    "capture/job.py; the rows are checked against the probe's books, variants and cells",
    "errors_trusted": "its workbooks are made from Excel for Windows' copy of a base (a first "
    "job), which the repository does not hold; the rows are checked against the probe's variants "
    "and cells",
    "errors_written": "its workbooks are made from Excel for Windows' copy of a base (a first "
    "job), which the repository does not hold; the rows are checked against the probe's variants "
    "and cells",
}
"""Windows captures whose job cannot be written again from the repository, and why."""


@pytest.mark.parametrize("path", CAPTURES, ids=lambda p: p.stem)
def test_writing_the_job_again_gives_the_same_files(path: Path, tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")  # the generator writes the workbooks with it
    if path.stem in TWO_PHASE:
        pytest.skip(TWO_PHASE[path.stem])
    from capture.job import write

    header = _header(path)
    committed = json.loads(path.with_suffix(".job.json").read_text(encoding="utf-8"))
    folder = write(path.stem, str(header["job_id"]), tmp_path, committed.get("requires"))
    assert (folder / "job.json").read_bytes() == path.with_suffix(".job.json").read_bytes()
    inputs = header["inputs"]
    assert isinstance(inputs, dict)
    for name, entry in inputs.items():
        data = (folder / "files" / name).read_bytes()
        assert (hashlib.sha256(data).hexdigest(), len(data)) == (entry["sha256"], entry["bytes"])


@pytest.mark.parametrize("path", CAPTURES, ids=lambda p: p.stem)
def test_the_rows_are_the_generator_s_cases(path: Path) -> None:
    pytest.importorskip("openpyxl")  # many probes build their workbooks with it
    from capture.job import DISPLAY, PROBES
    from capture.suites import SUITES

    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if r[0] and not r[0].startswith("#")]
    if path.stem in DISPLAY:  # what Excel displays: each case's value cells, in order
        from capture.cf_display_probe import SUITES as DISPLAYED
        from capture.cf_display_probe import TOP, value_cells

        cases = list(enumerate(DISPLAYED[path.stem]()))
        assert [(r[0], r[3]) for r in rows] == [
            (c.name, ref) for k, c in cases for ref in value_cells(c, TOP + k)
        ]
        return
    if path.stem.startswith("structure_") or path.stem == "note_fit":  # a probe's edits
        from importlib import import_module

        name = "structure_probe" if path.stem == "structure_edits" else f"{path.stem}_probe"
        probe = import_module(f"capture.{name}")
        results = [r[0] for r in rows if r[1] == "result"]
        assert results == [e.id for e in probe.EDITS]
        return
    if path.stem == "structured_refs":  # a probe of its own: one base saved in three copies
        from capture.structured_refs_probe import COPIES

        assert [r[0] for r in rows if r[1] == "result"] == list(COPIES)
        return
    if path.stem == "euroconvert_typed":  # a probe's: each case set, then the add-in's link
        from capture.euroconvert_probe import formulas

        import xlrecalc

        cells = [r for r in rows if r[0] == "cell"]
        assert [ast.literal_eval(r[2]) for r in cells] == [
            "[1]!" + xlrecalc.file_formula(f) for f in formulas()
        ]  # as Excel writes each (1E300 as 1E+300)
        return
    if path.stem == "pivot_blank":  # a probe's: the built copy's rows, then the refreshed one's
        copies = [r[0] for r in rows]
        assert copies == sorted(copies)
        assert set(copies) == {"built", "refreshed"}
        return
    if path.stem == "pivot_citem":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_citem_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_calc":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_calc_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_slicer":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_slicer_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_keys":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_keys_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_show_all":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_show_all_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_citem_dates":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_citem_dates_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_group_filters":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_group_filters_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_group_slicers":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_group_slicers_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_unlisted":  # a probe's: each case's two copies, in the probe's order
        from capture.pivot_unlisted_probe import CASES

        copies = [name for case in CASES for name in (case, f"{case}.next")]
        assert list(dict.fromkeys(r[0] for r in rows)) == copies
        return
    if path.stem == "pivot_group_breaks":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_group_breaks_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_number_format":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_number_format_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_new_items":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_new_items_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_shapes":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_shapes_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_count_totals":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_count_totals_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_moved":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_moved_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_gone":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_gone_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_values_first":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_values_first_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_group_kinds":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_group_kinds_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_rest":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_rest_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_citem_build":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_citem_build_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_filter_axes":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_filter_axes_probe import ATTEMPTS, CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == [*CASES, *ATTEMPTS]
        return
    if path.stem == "pivot_whole_day":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_whole_day_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_grand_totals":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_grand_totals_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_filter":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_filter_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_discrete":  # a probe's: each case's copies, in the probe's order
        from capture.pivot_discrete_probe import CASES, COPIES, REFRESHES

        found = list(dict.fromkeys((r[0], r[1]) for r in rows))
        expected = [(c, copy) for c in CASES for copy in COPIES]
        assert found == expected + [(c, "refreshed") for c in REFRESHES]
        return
    if path.stem == "pivot_groups":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_groups_probe import CASES

        cases = list(dict.fromkeys(r[0] for r in rows))
        assert cases == list(CASES)
        return
    if path.stem == "pivot_options":  # a probe's: each case's rows, in the probe's order
        from capture.pivot_options_probe import CASES

        assert list(dict.fromkeys(r[0] for r in rows)) == list(CASES)
        return
    if path.stem == "pivot_values":  # a probe's: the pivots' cells, then each cache's items
        from capture.pivot_probe import KEYS

        kinds = [r[0] for r in rows]
        assert kinds == sorted(kinds)  # every cell, then every item
        keys = [r for r in rows if r[0] == "item" and r[1].startswith("K[")]
        assert (len(keys), len(KEYS)) == (21, 36)  # 36 texts, 21 items
        return
    if path.stem == "clock_marks":  # a probe of its own: each marked cell, then the clock
        from capture.clock_marks_probe import MARKED

        assert [(r[0], r[1]) for r in rows] == [("marks", c) for c in MARKED] + [
            ("now", "probe!A1:A200 other!A1:A50")
        ]
        return
    if path.stem in ("errors_trusted", "errors_written"):  # a probe's: each variant, each cell
        from importlib import import_module

        probe = import_module(f"capture.{path.stem}_probe")
        assert [(r[0], r[1]) for r in rows] == [(v, c) for v in probe.VARIANTS for c in probe.CELLS]
        assert not any(r[2].startswith("refused") for r in rows)
        return
    if path.stem == "typed_completion":  # a probe's: each input typed, each in its job
        import hashlib

        from capture.typed_completion_probe import cases, steps

        manifests = json.loads(path.with_name("typed_completion.jobs.json").read_text("utf-8"))
        manifests[_header(path)["job_id"]] = path.with_suffix(".job.json").read_text("utf-8")
        typed = {key: text for key, _cell, text in cases()}
        assert len(rows) == len(manifests) == 62
        for key, text, _outcome, _stored, job_id, digest in rows:
            assert ast.literal_eval(text) == typed[key]
            sent = manifests[job_id]
            assert hashlib.sha256(sent.encode("utf-8")).hexdigest() == digest
            k = int(key[1:])
            assert json.loads(sent)["workbooks"][0]["steps"] == steps(None if k == 0 else k)
        return
    if path.stem == "reference_args":  # a probe's: each formula, in its job, every job beside
        from capture.refusal_probe import JOB_GROUPS, _formulas_of

        manifests = json.loads(path.with_name("reference_args.jobs.json").read_text("utf-8"))
        manifests[_header(path)["job_id"]] = path.with_suffix(".job.json").read_text("utf-8")
        assert len(manifests) == len(JOB_GROUPS)
        expected = [f for group in range(len(JOB_GROUPS)) for f in _formulas_of(group)]
        assert [r[0] for r in rows] == expected
        assert {r[1] for r in rows} <= {"opens", "refused"}
        for job_id, sent in manifests.items():
            assert len(json.loads(sent)["workbooks"]) == sum(r[2] == job_id for r in rows)
        return
    if path.stem == "crafted_files":  # a probe's: each case
        from capture.crafted_probe import CASES

        assert [r[0] for r in rows] == list(CASES)
        return
    if path.stem == "unknown_names":  # a probe's: each formula, in the probe's order
        from capture.unknown_names_probe import FORMULAS

        assert [ast.literal_eval(r[2]) for r in rows] == list(FORMULAS)
        return
    if path.stem == "relative_names":  # a probe's: each formula, in the probe's order
        from capture.relative_names_probe import FORMULAS

        assert [(r[1], ast.literal_eval(r[2])) for r in rows] == list(FORMULAS.items())
        return
    if path.stem == "iso_dates":  # a probe's: the refused texts, then each accepted one's row
        from capture.iso_dates_probe import ACCEPTED, REFUSED

        assert [ast.literal_eval(r[1]) for r in rows if r[0] == "refused"] == list(REFUSED)
        written = [ast.literal_eval(r[2]) for r in rows if r[0] == "cell" and r[1][0] == "A"]
        assert written == list(ACCEPTED)
        return
    if path.stem == "argument_counts":  # a probe's: each file
        from capture.formula_bar_probe import COUNT_FILES

        assert [(r[0], ast.literal_eval(r[1])) for r in rows] == list(COUNT_FILES.items())
        return
    if path.stem in ("formula_bar", "formula_bar_ranges"):  # the Mac capture's typed formulas
        from capture.formula_bar_probe import cases

        assert [(r[0], ast.literal_eval(r[1])) for r in rows] == cases(path.stem)
        return
    if path.stem == "cell_format":  # a probe's: each formula cell
        from capture.cell_format_probe import formulas

        assert [(r[0], r[1], r[2]) for r in rows] == formulas()
        return
    if path.stem == "cell_currency":  # a probe's: each formula cell, over its own rows
        from capture.cell_currency_probe import ROWS, WIDTHS
        from capture.cell_format_probe import formulas

        assert [(r[0], r[1], r[2]) for r in rows] == formulas(ROWS, WIDTHS)
        return
    if path.stem == "german_cells":  # a probe's: each formula cell, over its own rows
        from capture import german_probe
        from capture.cell_format_probe import formulas

        assert [(r[0], r[1], r[2]) for r in rows] == formulas(german_probe.ROWS, ())
        return
    if path.stem == "german_pivot":  # a probe's: each case's rows, in the probe's order
        from capture.german_probe import NAMES
        from capture.pivot_groups_probe import CASES as GROUPED

        assert list(dict.fromkeys(r[0] for r in rows)) == [*GROUPED, *NAMES]
        return
    if path.stem in ("pivot_numbers", "german_pivot_numbers"):  # a probe's: its tables, in order
        from capture.pivot_numbers_probe import FIELDS

        assert list(dict.fromkeys(r[0] for r in rows)) == list(FIELDS)
        return
    if path.stem in ("german_kept_groups", *HOUR_GROUPS):  # the same probe's
        from capture.pivot_numbers_probe import HOURS

        region = next(r for r in HOURS.values() if r.pivot == path.stem)
        assert list(dict.fromkeys(r[0] for r in rows)) == region.cases
        return
    if path.stem == "german_labels":  # a probe's: its cases, in order
        from capture.german_labels_probe import WINDOWS

        assert list(dict.fromkeys(r[0] for r in rows)) == WINDOWS.cases
        return
    if path.stem == "filter_codes":  # a probe's: its criteria, in order
        from capture.filter_codes_probe import CRITERIA

        assert [r[0] for r in rows] == list(CRITERIA)
        return
    if path.stem in ("spanish_pivot", "mexican_pivot"):  # a probe's, as german_pivot
        from capture.spanish_probe import REGIONS

        tag = "es-ES" if path.stem == "spanish_pivot" else "es-MX"
        assert list(dict.fromkeys(r[0] for r in rows)) == REGIONS[tag].cases
        return
    if path.stem == "cell_width":  # a probe's: each book's formula cells
        from capture.cell_width_probe import BOOKS
        from capture.cell_width_probe import formulas as width_formulas

        want = [(b, c, f) for b in BOOKS for c, f in width_formulas()]
        assert [(r[0], r[1], r[2]) for r in rows] == want
        return
    if path.stem == "spill_blocks":  # a probe's: its merges and input rows, then its cells
        from capture.spill_blocks_probe import CASES, MERGES

        assert [r[1] for r in rows if r[0] == "merge"] == MERGES
        inputs = [(r[2], ast.literal_eval(r[3]), r[4]) for r in rows if r[0] == "input"]
        assert inputs == CASES
        return
    if path.stem == "array_refs":  # a probe's: its input rows, then every cell of the copy
        from capture.array_ref_probe import layout

        inputs = [(r[1], r[2], ast.literal_eval(r[3])) for r in rows if r[0] == "input"]
        assert inputs == layout()
        return
    if path.stem == "unqualified":  # a probe's: each book's status, then its cells
        from capture.unqualified_probe import BOOKS as UQ_BOOKS
        from capture.unqualified_probe import FORMULAS as UQ_FORMULAS

        assert [(r[0], r[1]) for r in rows] == [
            (b, c) for b in UQ_BOOKS for c in ("-", *UQ_FORMULAS)
        ]
        return
    if path.stem == "sort_order":  # a probe's: each recorded cell
        from capture.sort_probe import cells as sort_cells

        assert [(r[0], r[1]) for r in rows] == sort_cells()
        return
    if path.stem == "formulatext_names":  # a probe's: each formula, in order
        from capture.formulatext_probe import FORMULAS

        assert [ast.literal_eval(r[1]) for r in rows] == FORMULAS
        return
    if path.stem == "precision":  # a probe's: each book, variant and cell
        from capture.precision_probe import BOOKS, COLUMNS, ROWS, VARIANTS

        assert [(r[0], r[1], r[2]) for r in rows] == [
            (b, v, f"{c}{k}")
            for b in BOOKS
            for v in VARIANTS
            for k in range(1, len(ROWS) + 1)
            for c in COLUMNS
        ]
        return
    if path.stem.startswith("dyn_"):  # capture/dynamic_suites.py: the layout, then every cell
        from capture.dynamic_probe import eval_constant
        from capture.dynamic_suites import layout

        def value(kind: str, text: str) -> object:  # a constant's repr, as a value
            return eval_constant(text) if kind in ("data", "way") else text

        inputs = [
            (r[1], r[2], value(r[1], ast.literal_eval(r[3]))) for r in rows if r[0] == "input"
        ]
        laid = [(k, w, value(k, t)) for k, w, t in layout(path.stem.removeprefix("dyn_"))]
        assert inputs == laid
        assert all(r[0] in ("input", "cell") for r in rows)
        return
    if path.stem in PROBES:  # a probe's capture: its formulas, in order
        import importlib

        probe = importlib.import_module(PROBES[path.stem])
        assert [ast.literal_eval(r[1]) for r in rows] == probe.FORMULAS
        assert all(r[2] != "none" for r in rows)
        return
    cases = SUITES[path.stem].cases()
    # inputs as values: a capture holds the generator's repr of its day (ErrorValue('#N/A') before
    # ErrorValue.NA)
    assert [(r[3], parse_inputs(r[4])) for r in rows] == [
        (c.formula, parse_inputs(repr(c.inputs))) for c in cases
    ]
    assert all(r[5] != "none" for r in rows)


COMPARED_ELSEWHERE = {
    "mac_gaps": "a record of which names Excel knows, compared on neither platform",
    "clock_marks": "a record of the marks Excel writes and of its clock, compared on neither "
    "platform",
    "errors_trusted": "a record of what Excel shows on opening a file it trusts, for the writer's "
    "form; compared on neither platform",
    "errors_written": "tests/test_errors_written.py, on both platforms",
    "whole_columns": "tests/test_whole_columns.py, on both platforms",
    "dyn_cancel": "tests/test_dynamic_arrays.py, on both platforms",
    "dyn_groupby": "tests/test_dynamic_arrays.py, on both platforms",
    "dyn_pivotby": "tests/test_dynamic_arrays.py, on both platforms",
    "row_heights": "tests/test_row_heights.py, on both platforms",
    "error_pairs": "tests/test_error_pairs.py, on both platforms",
    "sort_errors": "tests/test_sort_errors.py, on both platforms",
    "pivot_values": "tests/test_pivot.py: Excel for Mac builds no pivot table through AppleScript",
    "pivot_calc": "tests/test_pivot_calc.py, on both platforms",
    "pivot_citem": "tests/test_pivot_citem.py, on both platforms",
    "pivot_citem_build": "tests/test_pivot_citem_build.py, on both platforms",
    "pivot_citem_dates": "tests/test_pivot_citem_dates.py, on both platforms",
    "pivot_group_filters": "tests/test_pivot_group_filters.py, on both platforms",
    "pivot_group_slicers": "tests/test_pivot_group_slicers.py, on both platforms",
    "pivot_unlisted": "tests/test_pivot_unlisted.py, on both platforms",
    "pivot_group_breaks": "tests/test_pivot_group_breaks.py, on both platforms",
    "pivot_values_first": "tests/test_pivot_values_first.py, on both platforms",
    "pivot_group_kinds": "tests/test_pivot_group_kinds.py, on both platforms",
    "pivot_rest": "tests/test_pivot_rest.py, on both platforms",
    "pivot_new_items": "tests/test_pivot_new_items.py, on both platforms",
    "pivot_count_totals": "tests/test_pivot_count_totals.py, on both platforms",
    "pivot_shapes": "tests/test_pivot_shapes.py, on both platforms",
    "pivot_moved": "tests/test_pivot_moved.py, on both platforms",
    "pivot_gone": "tests/test_pivot_gone.py, on both platforms",
    "pivot_number_format": "tests/test_pivot_number_format.py, on both platforms",
    "pivot_slicer": "tests/test_pivot_slicer.py, on both platforms",
    "pivot_filter": "tests/test_pivot_filter.py, on both platforms",
    "pivot_keys": "tests/test_pivot_keys.py, on both platforms",
    "pivot_show_all": "tests/test_pivot_show_all.py, on both platforms",
    "pivot_filter_axes": "tests/test_pivot_filter_axes.py, on both platforms",
    "pivot_whole_day": "tests/test_pivot_whole_day.py, on both platforms",
    "pivot_grand_totals": "tests/test_pivot_grand_totals.py: Excel for Mac's own cases, the object "
    "model's (its ribbon has no key tips)",
    "pivot_discrete": "tests/test_pivot_discrete.py, on both platforms",
    "pivot_groups": "tests/test_pivot.py, on both platforms",
    "pivot_options": "tests/test_pivot.py, on both platforms",
    "pivot_blank": "tests/test_pivot.py, the refresh on both platforms (Excel for Mac builds no "
    "pivot table through AppleScript)",
    "euroconvert_typed": "tests/test_euroconvert.py: Excel for Mac has no Euro Currency Tools",
    "relative_names": "tests/test_relative_names.py, on both platforms",
    "reference_args": "tests/test_engine.py (refused_in_file), on both platforms",
    "crafted_files": "tests/test_crafted_files.py, on both platforms",
    "unknown_names": "tests/test_unknown_names.py, on both platforms",
    "iso_dates": "tests/test_iso_dates.py, on both platforms",
    "euroconvert_family": "tests/test_euroconvert.py: Excel for Mac has no Euro Currency Tools",
    "precision": "tests/test_precision.py: a record of what Excel stores, on both platforms",
    "cell_width": "tests/test_cell_width.py, on both platforms",
    "formulatext_names": "tests/test_formulatext_names.py, on both platforms",
    "sort_order": "tests/test_sort_order.py and tests/test_structure_sort.py, on both platforms",
    "unqualified": "tests/test_unqualified.py, on both platforms",
    "array_refs": "tests/test_array_refs.py, on both platforms",
    "spill_blocks": "tests/test_spill_blocks.py, on both platforms",
    "structure_edits": "tests/test_structure.py, on both platforms",
    "structure_objects": "tests/test_structure_objects.py, on both platforms",
    "structure_more": "tests/test_structure_more.py, on both platforms",
    "structure_places": "tests/test_structure_places.py, on both platforms",
    "structure_rows": "tests/test_structure_api.py, on both platforms",
    "structure_sheet": "tests/test_structure_api.py, on both platforms",
    "structure_copy": "tests/test_structure_copy.py, on both platforms",
    "structure_notes": "tests/test_structure_ranges.py, on both platforms",
    "structure_ranges": "tests/test_structure_ranges.py, on both platforms",
    "structure_extras": "tests/test_structure_ranges.py, on both platforms",
    "pivot_same_items": "tests/test_pivot_same_items.py, on both platforms",
    "german_cells": "tests/test_regional.py, on both platforms",
    "german_pivot": "tests/test_regional.py, on both platforms",
    "mexican_pivot": "tests/test_regional.py, on both platforms",
    "pivot_numbers": "tests/test_pivot_numbers.py, on both platforms",
    "german_labels": "tests/test_pivot_labels_region.py, on both platforms",
    "german_pivot_numbers": "tests/test_pivot_numbers.py, on both platforms",
    "english_24_hours": "tests/test_pivot_numbers.py",
    "german_kept_groups": "tests/test_pivot_numbers.py",
    "german_one_digit_hours": "tests/test_pivot_numbers.py",
    "mexican_hours": "tests/test_pivot_numbers.py",
    "spanish_hours": "tests/test_pivot_numbers.py",
    "spanish_pivot": "tests/test_regional.py, on both platforms",
    "structure_sort": "tests/test_structure_ranges.py, on both platforms",
    "structure_tables": "tests/test_structure_tables.py, on both platforms",
    "structure_table_commands": "tests/test_structure_tables.py, on both platforms",
    "structure_table_names": "tests/test_structure_table_names.py, on both platforms",
    "structure_names": "tests/test_structure_names.py, on both platforms",
    "structure_views": "tests/test_structure_ranges.py, on both platforms",
    "structure_paste": "tests/test_structure_paste.py, on both platforms",
    "structure_rules": "tests/test_structure_rules.py, on both platforms",
    "structure_shared": "tests/test_structure_shared.py, on both platforms",
    "structure_sparklines": "tests/test_structure_sparklines.py, on both platforms",
    "structure_spill": "tests/test_structure_spill.py, on both platforms",
    "structure_controls": "tests/test_structure_controls.py, on both platforms",
    "structured_refs": "tests/test_structured_refs.py, on both platforms",
    "note_fit": "tests/test_structure_ranges.py (a known deviation), Windows only",
    "cell_format": "tests/test_cell_format.py, on both platforms",
    "cell_currency": "tests/test_cell_format.py, on both platforms",
    "cf_duplicate_ranges": "tests/test_cf_display.py, on both platforms",
    "cf_duplicates": "tests/test_cf_display.py, on both platforms",
    "cf_rule_types": "tests/test_cf_display.py, on both platforms",
    "cf_cfvo": "tests/test_cf_display.py, on both platforms",
    "formula_bar": "tests/test_file_formula.py, on both platforms",
    "argument_counts": "tests/test_argument_counts.py, on both platforms",
    "typed_completion": "tests/test_file_formula.py: what the package refuses, Windows only",
    "formula_bar_ranges": "tests/test_file_formula.py, on both platforms",
    "filter_codes": "tests/test_filter_codes.py, on both platforms",
}
"""The Windows captures this file does not compare with the package, and why."""


@pytest.mark.parametrize(
    "suite", [p.stem for p in CAPTURES if p.stem not in COMPARED_ELSEWHERE], ids=str
)
def test_the_package_on_windows_gives_every_value_the_capture_holds(suite: str) -> None:
    """Each row of the Windows capture, computed on an engine for Excel for Windows, classified
    as ``tests/test_captures.py`` classifies the Mac's: Excel's value bit for bit or within the
    function's declared tolerance, a listed deviation (the Mac's, or ``WINDOWS_DEVIATIONS``) that
    must still differ where the Mac's must, an exempt row, or a function not computed."""
    from tests.test_captures import SUITES, outcomes

    assert suite in SUITES
    _counts, _reasons, failures = outcomes(suite, "windows")
    assert not failures, failures[:10]


def test_capturing_md_says_which_windows_captures_are_compared() -> None:
    """CAPTURING.md §5 says "not compared" of no Windows capture this file compares."""
    text = (WINDOWS.parents[2] / "CAPTURING.md").read_text(encoding="utf-8")
    section = text[text.index("## 5. ") :]
    section = section[: section.index("\n## ", 1)] if "\n## " in section[1:] else section
    rows = [line for line in section.split("\n") if line.startswith("| `tests/captures/windows/")]
    compared = {p.stem for p in CAPTURES} - set(COMPARED_ELSEWHERE)
    assert rows
    for row in rows:
        name = row.split("`")[1].removeprefix("tests/captures/windows/").removesuffix(".tsv")
        if name == "<suite>" or name in compared:
            assert "not compared" not in row.lower(), row[:120]
