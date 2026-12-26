from betteroffice_xlsx import delocalize_formula, localize_formula


def test_formulas_translate_both_ways():
    english = '=IF(A1>0.5,"SUM(1,5)",#N/A)'
    dutch = '=ALS(A1>0,5;"SUM(1,5)";#N/B)'
    assert localize_formula(english, "nl-NL") == dutch
    assert delocalize_formula(dutch, "nl-NL") == english


def test_unknown_languages_and_unfinished_formulas_are_unchanged():
    assert localize_formula("=SUM(A1,1)", "xx") == "=SUM(A1,1)"
    assert delocalize_formula("=SOM(A1;", "nl") == "=SOM(A1;"
